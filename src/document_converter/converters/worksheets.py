"""Worksheets as a reader sees them: read from the XML of the package, split into their tables, written as Markdown."""
from bisect import bisect_left
from collections import Counter, namedtuple
from functools import lru_cache
import html
from itertools import islice
import json
from pathlib import Path
import posixpath
import re
from urllib.parse import unquote
from zipfile import ZipFile

from lxml import etree

from ..core import progress
from ..core.models import ConversionResult, UnsupportedSource
from ..core.markdown_escaping import table_cell_text, escape_line_start, code_fence, single_line_text, safe_link_target, metadata_section, titled_bullet_lists, pipe_table, description_without_path
from .cell_format import BUILTIN_NUMBER_FORMATS, format_number, format_text
from .office_package import DAMAGED_MESSAGE
from .office_structure import drawing_objects, parse_xml, relationship_targets

MAX_ROWS, MAX_COLUMNS = 1048576, 16384
MAX_CELL_TAGS = 5_000_000  # with the empty ones, which only cost time
MAX_STEPS = 2_000_000  # cells looked at for merged ranges and links, of a whole workbook
MAX_HTML_ROWS = 200  # a longer table with merged cells is easier to read as a pipe table
UNKNOWN_CHART_RANGE = "[0]!$A$1"  # stands in the charts of old workbooks, whose numbers are not known
STORED_CHART_VALUES_PREFIX = "[0]!$B$"  # the beginning of what stands there for numbers that only the chart has
MAX_CHART_ROWS, MAX_CHART_COLUMNS = 1000, 100
_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_REL_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
_C, _V, _F, _IS, _ROW = (_MAIN + name for name in ("c", "v", "f", "is", "row"))
_REFERENCE = re.compile(r"\$?([A-Z]{1,3})\$?(\d{1,7})$")
_FORMULA_PARTS = re.compile(r'"[^"]*"|\'[^\']*\'|(?<![\w.$])(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![\w(.])')
_OUTSIDE = re.compile(r"""("[^"]*")|(?<![\w.\])\[])('?)\[(\d+)\]((?:[^'"!\[\]]|'')*)'?!""")  # [1]Sheet1! means a sheet of the first linked file
_RELATIVE_PARTS = re.compile(r'"[^"]*"|\'[^\']*\'|\x05(-?\d+)(\$?):(-?\d+)(\$?)\x05')
_NEW_FUNCTION = re.compile(r"\b_xl(?:fn|ws|udf|pm)\.")  # marks functions newer than the file format; Excel hides it
_ESCAPED = re.compile(r"_x([0-9A-Fa-f]{4})_")
_CONTROL = re.compile(r"[\0-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
_RAISED = {"superscript": ("\1", "\2"), "subscript": ("\3", "\4")}  # control characters cannot come from a file
_RAISED_TAGS = {"\1": "<sup>", "\2": "</sup>", "\3": "<sub>", "\4": "</sub>", "\5": "<s>", "\6": "</s>"}


def _struck(font):
    mark = None if font is None else font.find(_MAIN + "strike")
    return mark is not None and mark.get("val") not in {"0", "false"}


_DEFAULT_NAME = re.compile(r"(?:Sheet|Lembar|Tabelle|Feuil|Hoja|Planilha|Foglio|Blad|Ark|Arkusz|Лист) ?\d*")
_PAGE_FIELD = re.compile(r"&(?:[&LCRBIUESXYGPNDTFAZ]|\"[^\"]*\"|K[0-9A-Fa-f]{2}(?:[0-9A-Fa-f]{4}|[+-]\d{3})|\d{1,3})")
_PAGE_WORDS = re.compile(r"(?:(?i:page|halaman|hal|of|dari|seite|von|sheet|página|pagina|strona|strana|stránka|стр|страница|sivu|sida|side|sayfa|oldal|trang|из|第|页面?|頁|ページ|共|페이지)|de|di|av|af|\W|\d)*")
_NEW_ERRORS = {"8": "#SPILL!", "9": "#CONNECT!", "10": "#BLOCKED!", "11": "#UNKNOWN!", "12": "#FIELD!", "13": "#CALC!"}  # older versions see #VALUE!
_CHECKED = {"Checked": "☑ ", "Mixed": "☒ "}

Cell = namedtuple("Cell", "text numeric marked")  # marked: bold or filled, as header cells are


def column_letters(number):
    letters = ""
    while number:
        number, rest = divmod(number - 1, 26)
        letters = chr(65 + rest) + letters
    return letters


@lru_cache(None)  # there are 18278 at most
def _column_number(letters):
    number = 0
    for letter in letters:
        number = number * 26 + ord(letter) - 64
    return number


def _place(reference):
    """(row, column) of "B7", or None."""
    match = _REFERENCE.match(reference or "")
    if match is None:
        return None
    row, column = int(match[2]), _column_number(match[1])
    return (row, column) if 0 < row <= MAX_ROWS and column <= MAX_COLUMNS else None


def parse_cell_range(reference):
    """(first row, first column, last row, last column) of "B7:C9", or None."""
    first, _, last = (reference or "").partition(":")
    start, end = _place(first), _place(last or first)
    if start is None or end is None:
        return None
    return min(start[0], end[0]), min(start[1], end[1]), max(start[0], end[0]), max(start[1], end[1])


def _corner(row, column):
    """The name of a cell counted from 0, as drawings do."""
    return _name((_number(row) + 1, min(_number(column) + 1, MAX_COLUMNS)))


def _name(place):
    return f"{column_letters(place[1])}{place[0]}"


def _clean(text):
    """The text of a cell without the _x000D_ escapes and control characters of the file."""
    if "_x" in text:
        text = _ESCAPED.sub(lambda match: chr(int(match[1], 16)), text)
        text = text.encode("utf-16-le", "surrogatepass").decode("utf-16-le", "replace")
    return _CONTROL.sub("", text.replace("\r\n", "\n").replace("\r", "\n"))


def _tidy(text):
    """The text of a cell without outer spaces; a viewer shows runs of spaces as one."""
    text = text.strip()
    if "  " in text or "\n" in text or "\t" in text:
        text = re.sub(r" ?\n ?", "\n", re.sub(r"[ \t]+", " ", text))
    return text


def _relative(match, row, column):
    """A reference in a formula as seen from its cell: copies of a formula become equal."""
    if match[2] is None:  # a text or the name of a sheet
        return match[0]
    place, letters = int(match[4]), _column_number(match[2])
    return f"\5{place if match[3] else place - row}{'$' if match[3] else ''}:{letters if match[1] else letters - column}{'$' if match[1] else ''}\5"


def _absolute(match, row, column):
    if match[1] is None:
        return match[0]
    place, letters = int(match[1]) + (0 if match[2] else row), int(match[3]) + (0 if match[4] else column)
    if place < 1 or letters < 1:
        return "#REF!"
    return f"{match[4]}{column_letters(letters)}{match[2]}{place}"


def _formula_at(key, row, column):
    return _RELATIVE_PARTS.sub(lambda match: _absolute(match, row, column), key)


def _marked(text, before="\5", after="\6"):
    """Marks around every line: the lines of a cell may become paragraphs."""
    return "\n".join(before + line + after if line.strip() else line for line in text.split("\n"))


def _opening(node):
    """The length of the beginning of a text that has the font of the cell; None when all of it has."""
    if not len(node) or node[0].tag != _MAIN + "r":
        return None
    if node[0].find(_MAIN + "rPr") is not None:
        return 0
    return len(_clean(node[0].findtext(_MAIN + "t") or "")) if len(node) > 1 else None


def _rich(node):
    """The text of a string with its raised and lowered parts, without its phonetic guide."""
    output = []
    for child in node:
        if child.tag == _MAIN + "t":
            output.append(_clean(child.text or ""))
        elif child.tag == _MAIN + "r":
            text = _clean(child.findtext(_MAIN + "t") or "")
            place = child.find(f"{_MAIN}rPr/{_MAIN}vertAlign")
            before, after = _RAISED.get(place.get("val"), ("", "")) if place is not None and text.strip() else ("", "")
            if _struck(child.find(_MAIN + "rPr")):
                before, after = "\5" + before, after + "\6"
            output.append(_marked(text, before, after))
    return "".join(output)


def _reading(node):
    """The phonetic guide of a string, which Excel shows above the text of the cells that ask for it."""
    return "".join(_clean(run.findtext(_MAIN + "t") or "") for run in node.iterchildren(_MAIN + "rPh"))


def _number(text, default=0):
    return int(text) if text and text.isascii() and text.isdigit() and len(text) < 10 else default


class Sheet:
    """What is on one worksheet; rows and columns count from 1."""

    def __init__(self, title):
        self.title = title
        self.cells = {}  # row: {column: Cell}, only what is visible and not empty
        self.concealed = {}  # (row, column): Cell, the first ones in hidden rows and columns
        self.formulas = {}  # formula relative to its cell: [text of the first cell, cells, one is visible, its value stands in the table]
        self.hidden_rows, self.hidden_columns, self.skipped_rows, self.skipped_columns = set(), set(), 0, set()
        self.filtered = self.damaged = False
        self.masked = self.uncached = 0
        self.links, self.merged, self.sparklines, self.controls = [], [], [], {}
        self.choices, self.messages = {}, {}  # {what cells offer, what Excel says about their input: the cells}
        self.sources, self.scenarios = [], []  # cells of choices; values to try
        self.pictures = []  # (part, cell) of pictures inside cells
        self.page_texts, self.drawings, self.records = [], [], []
        self.embedded = {}  # shape: (program, shown as an icon, file, address of a linked file, preview, its cell)

    def hides(self, row, column):
        return row in self.hidden_rows or column in self.hidden_columns

    def skip(self, row, column):
        """Count the hidden row or column for the warning."""
        if row in self.hidden_rows:
            self.skipped_rows += row not in self.cells
            self.cells.setdefault(row, {})
        else:
            self.skipped_columns.add(column)


class Workbook:
    """The parts of a package that make up its sheets."""

    def __init__(self, archive, options):
        self.archive, self.options = archive, options
        self.names = {name.replace("\\", "/").lstrip("/").lower(): name for name in archive.namelist()}
        self.size = self.count = self.tags = self.steps = 0
        self.progress = 0, 1  # finished sheets, all sheets
        self.notes = []
        main = next((target for kind, _, target, _ in self.relations("") if kind == "officeDocument"), "xl/workbook.xml")
        root = self.part(main)
        if root is None:
            raise UnsupportedSource(DAMAGED_MESSAGE)
        if root.tag != _MAIN + "workbook":
            raise UnsupportedSource("This workbook uses a pre-release Excel format; "
                                    "save it in Excel as 'Excel Workbook (.xlsx)' and convert again.")
        self.date1904 = (properties := root.find(_MAIN + "workbookPr")) is not None and properties.get("date1904") in {"1", "true"}
        related = self.relations(main)
        targets = {name: (kind, target) for kind, name, target, external in related if not external}
        # Without the list of parts the sheets have their usual names, in their order; a warning says that it is damaged.
        self.sheets = [(sheet.get("name") or "", sheet.get("state") or "visible",
                        *targets.get(sheet.get(_REL_ID), ("", "" if related else f"xl/worksheets/sheet{number}.xml")))
                       for number, sheet in enumerate(root.findall(f"{_MAIN}sheets/{_MAIN}sheet"), 1)]
        self.defined = {name.get("name", ""): (name.text or "").strip() for name in root.findall(f"{_MAIN}definedNames/{_MAIN}definedName")
                        if name.get("hidden") not in {"1", "true"} or name.get("name", "").startswith("_xlchart.")}
        self.outside = {}  # number of a linked workbook in formulas: its file name
        for number, entry in enumerate(root.findall(f"{_MAIN}externalReferences/{_MAIN}externalReference"), 1):
            from .embedded_files import linked_file_name
            for _, _, target, external in self.relations(targets.get(entry.get(_REL_ID), ("", ""))[1]):
                if external:
                    self.outside.setdefault(str(number), linked_file_name(target))
        self.struck, self.placed, self.charts = set(), None, {}
        self.raised = {}  # index of a cell style whose font is raised or lowered: its marks
        self.formats = {}  # index in the file: (format code, looks like a header)
        self._styles(next((target for kind, _, target, _ in related if kind == "styles"), "xl/styles.xml"))
        self.strings, self.openings = [], {}  # number of a text: length of its beginning, if that has the font of the cell
        self.readings = {}  # number of a text: its phonetic guide
        self._strings(next((target for kind, _, target, _ in related if kind == "sharedStrings"), "" if related else "xl/sharedStrings.xml"))
        self.people = {}
        for kind, _, target, _ in related:
            if kind == "person":
                for person in self.children(target):
                    self.people[person.get("id")] = person.get("displayName") or ""
        self.shown = {}

    def part(self, name):
        """The root of a small part, or None when it is missing or broken."""
        name = self.names.get(name.lower())
        try:
            return None if name is None else parse_xml(self.archive.read(name))
        except Exception:  # zipfile, zlib and the parser fail in many ways on damaged packages
            self.notes.append("A part of this workbook is damaged; links, notes, pictures or number formats may be missing.")
            return None

    def children(self, name):
        root = self.part(name)
        return () if root is None else list(root)

    def relations(self, owner):
        """(kind, id, target, is external) of one part."""
        folder, name = posixpath.split(owner)
        output = []
        for entry in self.children(posixpath.join(folder, "_rels", name + ".rels")):
            target, external = entry.get("Target") or "", entry.get("TargetMode") == "External"
            if not external:
                target = target.replace("\\", "/")
                target = posixpath.normpath(target.lstrip("/") if target.startswith("/") else posixpath.join(folder, target))
            output.append(((entry.get("Type") or "").rsplit("/", 1)[-1], entry.get("Id"), target, external))
        return output

    def elements(self, name, tags):
        """The elements of a large part one by one; a broken part ends early and raises."""
        with self.archive.open(self.names[name.lower()]) as stream:
            nodes = etree.iterparse(stream, tag=tags, resolve_entities=False, no_network=True, load_dtd=False)
            for number, (_, node) in enumerate(nodes):
                if number == 0 and node.getroottree().docinfo.doctype:
                    raise ValueError("Office files declare no document type")
                if number % 50_000 == 49_999:  # a large sheet takes a while on a slow computer
                    progress.report(*self.progress)
                yield node

    def grow(self, text):
        self.size += len(text)
        if self.size > self.options.max_output_bytes:
            raise UnsupportedSource("This workbook holds more text than the app allows. Split it into smaller files.")

    def with_files(self, text):
        """A formula with the names of the linked workbooks in place of their numbers, as Excel shows it."""
        if not self.outside or "[" not in text:
            return text
        from .excel_formulas import sheet_prefix

        def named(match):
            book, sheet = self.outside.get(match[3]), (match[4] or "").replace("''", "'")
            return match[0] if book is None else sheet_prefix(sheet, book=book) if sheet else sheet_prefix(book)

        return _OUTSIDE.sub(named, text)

    def _styles(self, name):
        root = self.part(name)
        if root is None:
            return
        codes = dict(BUILTIN_NUMBER_FORMATS)
        for entry in root.iter(_MAIN + "numFmt"):
            codes[_number(entry.get("numFmtId"), -1)] = _clean(entry.get("formatCode") or "General")
        bold = [font.find(_MAIN + "b") is not None and font.find(_MAIN + "b").get("val") not in {"0", "false"}
                for font in root.findall(f"{_MAIN}fonts/{_MAIN}font")]
        filled = [fill.find(f"{_MAIN}patternFill[@patternType]") is not None
                  and fill.find(_MAIN + "patternFill").get("patternType") not in {"none", "gray125"}
                  for fill in root.findall(f"{_MAIN}fills/{_MAIN}fill")]
        raised = [_RAISED.get(place.get("val")) if (place := font.find(_MAIN + "vertAlign")) is not None else None
                  for font in root.findall(f"{_MAIN}fonts/{_MAIN}font")]
        struck = [_struck(font) for font in root.findall(f"{_MAIN}fonts/{_MAIN}font")]
        for index, entry in enumerate(root.findall(f"{_MAIN}cellXfs/{_MAIN}xf")):
            font, fill = _number(entry.get("fontId")), _number(entry.get("fillId"))
            if font < len(raised) and raised[font]:
                self.raised[str(index)] = raised[font]
            if font < len(struck) and struck[font]:
                self.struck.add(str(index))
            code = codes.get(_number(entry.get("numFmtId")), "General")
            self.formats[str(index)] = ("General" if code.lower() == "general" else code,
                                        font < len(bold) and bold[font] or fill < len(filled) and filled[fill])

    def _placed(self, kind, value, formula, raw):
        """The part and description of a picture that stands in the cell itself (Excel 365, WPS), or None.

        Without a part it is a data type, such as a stock, or a picture of the web: the file has an error there, Excel shows the text.
        """
        named = re.search(r'DISPIMG\("([^"]+)"', (formula.text or "") + raw) if formula is not None else None
        if named is None and (kind != "e" or value is None):
            return None
        if self.placed is None:
            self.placed = {}
            values, rich = self.part("xl/metadata.xml"), self.part("xl/richData/rdrichvalue.xml")
            pictures, shown = self.part("xl/richData/richValueRel.xml"), self.part("xl/cellimages.xml")
            if None not in (values, rich):
                targets = {} if pictures is None else relationship_targets(self.archive, self.names["xl/richdata/richvaluerel.xml"])
                files = [targets.get(node.get(_REL_ID)) for node in (() if pictures is None else pictures)]
                shapes = self.part("xl/richData/rdrichvaluestructure.xml")  # errors and pictures of the web have other numbers there
                keys = {str(number): [key.get("n") for key in shape] for number, shape in enumerate(() if shapes is None else shapes)}
                entries = [dict(zip(keys.get(node.get("s", "0"), ()), (value.text or "" for value in node.iterfind("{*}v"))))
                           for node in rich.iterfind(".//{*}rv")]
                blocks = [_number(node.get("i"), -1) for node in values.iterfind(f"{_MAIN}futureMetadata[@name='XLRICHVALUE']//{{*}}rvb")]
                for number, node in enumerate(values.iterfind(f"{_MAIN}valueMetadata/{_MAIN}bk/{_MAIN}rc"), 1):
                    place = _number(node.get("v"), -1)
                    entry = blocks[place] if 0 <= place < len(blocks) else -1
                    found = entries[entry] if 0 <= entry < len(entries) else {}
                    index = _number(found.get("_rvRel:LocalImageIdentifier"), -1)
                    if 0 <= index < len(files) and files[index]:
                        self.placed[str(number)] = files[index], found.get("Text", "")
                    elif "WebImageIdentifier" in found:
                        self.placed[str(number)] = None, f"[Picture not included: {found.get('Text') or 'no description'}]"
                    elif found.get("errorType") in _NEW_ERRORS:
                        self.placed[str(number)] = None, _NEW_ERRORS[found["errorType"]]
                    elif found.get("_DisplayString"):
                        self.placed[str(number)] = None, found["_DisplayString"]
            if shown is not None:
                targets = relationship_targets(self.archive, self.names["xl/cellimages.xml"])
                for picture in shown.iterfind(".//{*}pic"):
                    label, blip = picture.find(".//{*}cNvPr"), picture.find(".//{*}blip")
                    if label is not None and blip is not None and (part := targets.get(blip.get(_REL_ID.replace("}id", "}embed")))):
                        self.placed["ID " + label.get("name", "")] = part, label.get("descr") or ""
        return self.placed.get(f"ID {named[1]}" if named else value)

    def _strings(self, name):
        if name.lower() not in self.names:
            return
        try:
            for node in self.elements(name, (_MAIN + "si",)):
                if (size := _opening(node)) is not None:
                    self.openings[len(self.strings)] = size
                if reading := _reading(node):
                    self.readings[len(self.strings)] = reading
                self.strings.append(_rich(node))
                node.clear()
                while node.getprevious() is not None:
                    del node.getparent()[0]
        except Exception:
            self.notes.append("The texts of this workbook are damaged; some cells may be missing or empty.")

    def display(self, raw, number_format, typed):
        """What a number shows; files repeat few of them, so they are kept."""
        key = raw, number_format, typed
        if key not in self.shown:
            if len(self.shown) > 100_000:
                self.shown.clear()
            self.shown[key] = format_number(raw, number_format, typed, self.date1904)
        return self.shown[key]

    def read(self, title, name):
        sheet = Sheet(title)
        tags = [_C, _ROW, *(_MAIN + tag for tag in (
            "col", "mergeCell", "hyperlink", "dataValidation", "filterColumn", "headerFooter", "drawing", "control", "oleObject", "scenario")),
            "{http://schemas.microsoft.com/office/spreadsheetml/2009/9/main}sparkline",
            "{http://schemas.microsoft.com/office/spreadsheetml/2009/9/main}dataValidation"]
        shared, here, row, column = {}, None, 0, 0
        try:
            for node in self.elements(name, tags):
                if node.tag == _C:
                    parent = node.getparent()
                    if parent is not here:
                        here, column = parent, 0
                        row = _number(parent.get("r")) or row + 1
                        if not self.options.include_hidden and parent.get("hidden") in {"1", "true"}:
                            sheet.hidden_rows.add(row)
                    place = _place(node.get("r")) or (row, column + 1)
                    column = place[1]
                    self.tags += 1
                    if self.tags > MAX_CELL_TAGS:
                        raise UnsupportedSource("This workbook has too many cells. Split it, or delete unused rows and columns.")
                    if len(node):
                        if place[0] <= MAX_ROWS and column <= MAX_COLUMNS:
                            self._cell(sheet, node, *place, shared)
                        node.clear()
                elif node.tag == _ROW:
                    if not len(node):
                        row = _number(node.get("r")) or row + 1
                        if not self.options.include_hidden and node.get("hidden") in {"1", "true"}:
                            sheet.hidden_rows.add(row)
                    node.clear()
                    while node.getprevious() is not None:
                        del node.getparent()[0]
                else:
                    self._feature(sheet, node)
        except UnsupportedSource:
            raise
        except Exception:
            sheet.damaged = True
        return sheet

    def _cell(self, sheet, node, row, column, shared):
        kind = node.get("t") or "n"
        number_format, marked = self.formats.get(node.get("s", "0")) or self.formats.get("0") or ("General", False)
        raw = formula = opening = reading = None
        for child in node:
            if child.tag == _V:
                raw = child.text or "" if kind == "str" else (child.text or "").strip()
            elif child.tag == _F:
                formula = child
            elif child.tag == _IS:
                raw, kind, opening, reading = _rich(child), "inlineStr", _opening(child), _reading(child)
        if formula is None and not raw:
            return
        self.count += 1
        if self.count > self.options.max_sheet_cells:
            raise UnsupportedSource(f"This workbook has more than {self.options.max_sheet_cells:,} cells. "
                                    "Split it, or delete unused rows and columns.")
        hidden = sheet.hides(row, column)
        if formula is not None:
            key, group = self._formula(sheet, formula, row, column, shared)
            group[2] = group[2] or not hidden
        numeric = False
        if raw is None or raw == "" and kind != "str":
            shown = ""
        elif kind == "n":
            shown, numeric = self.display(raw, number_format, formula is None), True
        elif kind == "s":
            index = _number(raw, -1)
            shown = self.strings[index] if 0 <= index < len(self.strings) else ""
            opening, reading = self.openings.get(index), self.readings.get(index)
            if not shown and index not in range(len(self.strings)):
                sheet.damaged = True
        elif kind == "b":
            shown = "TRUE" if raw.strip() in {"1", "true"} else "FALSE"
        elif kind == "d":
            shown, numeric = raw.removesuffix("T00:00:00").replace("T", " "), True
        else:
            shown = raw if kind == "inlineStr" else _clean(raw)
        style = node.get("s")
        if opening:  # only the beginning has the font of the cell, such as the number of a footnote
            before, after = self.raised.get(style, ("", ""))
            if style in self.struck:
                before, after = "\5" + before, after + "\6"
            shown = _marked(shown[:opening], before, after) + shown[opening:]
        stored = shown
        try:
            picture = self._placed(kind, node.get("vm"), formula, raw or "")
        except Exception:  # a broken list of pictures costs the pictures only
            picture, sheet.damaged = None, True
        if picture and picture[0] is None:
            shown, picture = _clean(picture[1]), None
        elif picture and not hidden:
            shown = "[Picture]"
            sheet.pictures.append((*picture, _name((row, column))))
        if kind in {"s", "str", "inlineStr"}:
            shown = format_text(shown, number_format)
            if reading and shown and node.get("ph") in {"1", "true"}:  # that of a row only says that one of its cells has it
                shown = f"{shown}({reading})"
        if formula is not None and not raw and kind != "str" and not picture:  # programs that never calculate leave the result out
            if not hidden:
                sheet.uncached += 1
            shown = "[cache unavailable]" if self.options.spreadsheet_view == "cached" else _formula_at(key, row, column)
        if formula is not None and (raw or kind == "str" or self.options.spreadsheet_view == "cached"):
            group[3] = group[2]
        if self.options.metadata_mode == "embedded":
            value = _formula_at(key, row, column) if formula is not None else re.sub("[\1-\6]", "", stored)
            if kind == "n" and formula is None:
                value = float(raw) if re.search("[.eE]", raw) else _number(raw, raw)
            record = {"cell": _name((row, column)), "type": "f" if formula is not None else kind, "value": value,
                      "number_format": number_format, "xml_value": raw, "xml_type": kind,
                      "xml_formula": formula.text if formula is not None else None}
            if formula is not None:
                record["cached_value"] = raw or None
            sheet.records.append(record)
        if style in self.struck and opening is None:
            shown = _marked(shown)
        if hidden:
            if shown.strip():
                sheet.skip(row, column)
                if len(sheet.concealed) < 10_000:
                    sheet.concealed[row, column] = Cell(_tidy(shown), numeric, marked)
            return
        if not shown.strip():
            if stored.strip() or kind == "n" and raw and float(raw or 0):
                sheet.masked += 1
            return
        self.grow(shown)
        sheet.cells.setdefault(row, {})[column] = Cell(_tidy(shown), numeric, marked)

    def _formula(self, sheet, node, row, column, shared):
        """The formula of a cell as seen from there, and its group: cells with a copy of one formula come together."""
        text, kind = _clean(node.text or ""), node.get("t")
        if kind == "shared" and not text:
            key = shared.get(node.get("si"), "=")
        else:
            text = "=" + self.with_files(_NEW_FUNCTION.sub("", text)).strip().lstrip("=")
            if kind == "dataTable":
                first, second = node.get("r1") or "", node.get("r2") or ""
                if node.get("dt2D") not in {"1", "true"}:
                    first, second = (first, "") if node.get("dtr") in {"1", "true"} else ("", first)
                text = f"=TABLE({first},{second})"
            if kind in {"array", "dataTable"}:
                text = "{" + text + "}"
            key = _FORMULA_PARTS.sub(lambda match: _relative(match, row, column), text)
            if kind == "shared":
                shared[node.get("si")] = key
            self.grow(text)
        if key not in sheet.formulas:
            sheet.formulas[key] = [_formula_at(key, row, column), [], False, False]
        sheet.formulas[key][1].append((row, column))
        return key, sheet.formulas[key]

    def _feature(self, sheet, node):
        """Everything of a sheet that is no cell."""
        name = node.tag.rsplit("}", 1)[1]
        if name == "col":
            if node.get("hidden") in {"1", "true"} and not self.options.include_hidden:
                first = _number(node.get("min"), 1)
                sheet.hidden_columns.update(range(first, min(_number(node.get("max"), first), MAX_COLUMNS) + 1))
        elif name == "mergeCell":
            if (area := parse_cell_range(node.get("ref"))) is not None and area[:2] != area[2:]:
                sheet.merged.append(area)
        elif name == "hyperlink":
            sheet.links.append((parse_cell_range(node.get("ref")), node.get(_REL_ID), node.get("location") or "", _clean(node.get("tooltip") or "").strip()))
        elif name == "filterColumn":
            sheet.filtered = True
        elif name == "headerFooter":
            for child in node:
                text = _PAGE_FIELD.sub(lambda match: "&" if match[0] == "&&" else " " if match[0][1] in "LCRPNDTFAZ" else "", child.text or "")
                if not _PAGE_WORDS.fullmatch(text):
                    label = "Header" if child.tag.endswith("Header") else "Footer"
                    sheet.page_texts.append(f"{label}: {_inline(text)}")
        elif name == "drawing":
            sheet.drawings.append(node.get(_REL_ID))
        elif name == "control":
            sheet.controls[node.get("shapeId")] = node.get(_REL_ID)
        elif name == "oleObject":  # a second one with the same shape is the copy for older versions
            properties, start = node.find(_MAIN + "objectPr"), node.find(f"{_MAIN}objectPr/{_MAIN}anchor/{_MAIN}from")
            sheet.embedded.setdefault(node.get("shapeId"), (
                node.get("progId") or "", node.get("dvAspect") == "DVASPECT_ICON", node.get(_REL_ID), node.get("link") or "",
                None if properties is None else properties.get(_REL_ID),
                None if start is None else _corner(start.findtext("{*}row"), start.findtext("{*}col"))))
        elif name == "sparkline":
            texts = [child.text or "" for child in node]
            sheet.sparklines.append((texts[-1], texts[0]) if len(texts) > 1 else ("", "".join(texts)))
        elif name == "scenario":
            user, remark = (_inline(node.get(key) or "") for key in ("user", "comment"))
            values = ", ".join(_inline(f"{cell.get('r')} = {cell.get('val') or ''}") for cell in node.iterchildren(_MAIN + "inputCells"))
            sheet.scenarios.append(f"{_inline(node.get('name') or '')}{f' ({user})' if user else ''}: " + "; ".join(filter(None, (values, remark))))
        elif name == "dataValidation":
            texts = {child.tag.rsplit("}", 1)[-1]: "".join(child.itertext()).strip() for child in node}
            source = self.with_files(_clean(texts.get("formula1", ""))) if node.get("type") == "list" else ""
            places = (node.get("sqref") or texts.get("sqref", "")).split()
            for flag, keys, label in (("showInputMessage", ("promptTitle", "prompt"), ""), ("showErrorMessage", ("errorTitle", "error"), "on a wrong value: ")):
                message = ": ".join(filter(None, (_inline(node.get(key) or "") for key in keys)))
                if message and places and node.get(flag) in {"1", "true"}:
                    sheet.messages.setdefault(label + message, []).extend(places)
            if source and places and not source.endswith("#REF!"):  # the cells of the choices were deleted
                sheet.sources += [source] * (not source.startswith('"'))
                offered = _inline(", ".join(part.strip() for part in source.strip('"').split(","))) if source.startswith('"') else code_span("=" + source)
                sheet.choices.setdefault(offered, []).extend(places)


def code_span(text):
    """Text such as a formula, exactly as it is."""
    text = " ".join(text.split())
    fence = "`" * (1 + max((len(run) for run in re.findall("`+", text)), default=0))
    space = " " if text.startswith("`") or text.endswith("`") else ""
    return fence + space + text + space + fence


def _ranges(cells):
    """Cells as short ranges: E4:F7, H9."""
    columns = {}
    for row, column in sorted(set(cells), key=lambda cell: (cell[1], cell[0])):
        runs = columns.setdefault(column, [])
        if runs and runs[-1][1] == row - 1:
            runs[-1][1] = row
        else:
            runs.append([row, row])
    boxes, before = [], {}
    for column in sorted(columns):
        now = {}
        for first, last in columns[column]:
            box = before.get((first, last))
            if box is not None and box[3] == column - 1:
                box[3] = column
            else:
                box = [first, column, last, column]
                boxes.append(box)
            now[first, last] = box
        before = now
    return ", ".join(_name(box[:2]) + ("" if box[:2] == box[2:] else ":" + _name(box[2:])) for box in sorted(boxes))


def _validated(found):
    """{text: areas} as "B2:B9, D4: text"; some programs repeat the rule for every single cell."""
    output = []
    for text, areas in found.items():
        cells = [_place(area) for area in areas]
        if len(cells) > 1 and all(cells):
            output.append(f"{_ranges(cells)}: {text}")
        else:
            output.append(f"{_inline(', '.join(dict.fromkeys(areas)))}: {text}")
    return output


def _ready(text, link=None):
    """The Markdown of a cell; its link goes around the whole text."""
    text = _raised(re.sub("\\\\(?=[\1-\6])", r"\\\\", table_cell_text(text)))  # the tag must not stand behind a single backslash
    return _link(text, link) if link else text


def _raised(text):
    return re.sub("[\1-\6]", lambda match: _RAISED_TAGS[match[0]], text) if re.search("[\2\4\6]", text) else text


def _link(text, address):
    label = re.sub(r"(?<!\\)[\[\]]", r"\\\g<0>", text)
    return f"[{label}](<{safe_link_target(address)}>)"


def _inline(text):
    return single_line_text(_clean(text))


class _Layout:
    """Split the cells of a sheet into texts and tables, and write them.

    A region is a list of lines: (row, {column: Cell}).
    """

    def __init__(self, sheet, links, spans, options):
        self.links, self.spans, self.options = links, spans, options
        self.hidden_rows, self.hidden_columns = sorted(sheet.hidden_rows), sorted(sheet.hidden_columns)
        self.bridged = sorted({row for (first, _), (last, _) in spans.items() for row in range(first, last + 1)})
        self.sparse, self.empty = False, 0
        self.output, self.tables, self.titled = [], 0, False
        region = [(row, line) for row, line in sorted(sheet.cells.items()) if line]
        self.at_corner = bool(region) and region[0][0] == 1 and 1 in {column for _, line in region for column in line}
        self.place(region)

    def _between(self, first, last, *known):
        """How many rows or columns between two others are empty and visible."""
        return last - first - 1 - sum(bisect_left(numbers, last) - bisect_left(numbers, first + 1) for numbers in known)

    def bands(self, region):
        """Cut a region at empty rows: [(empty rows before it, region)]."""
        output = []
        for index, line in enumerate(region):
            gap = self._between(region[index - 1][0], line[0], self.hidden_rows) if index else 1
            if gap and index and self.bridged:
                gap = max(0, self._between(region[index - 1][0], line[0], self.hidden_rows, self.bridged))
            if gap:
                output.append((gap, []))
            output[-1][1].append(line)
        return output

    @staticmethod
    def is_text(region):
        return all(len(line) == 1 for _, line in region)

    @staticmethod
    def has_header(region):
        """Whether the first full line names the columns: texts above numbers, or set off by its look."""
        lines = [line for _, line in region if len(line) > 1]
        if len(lines) < 2 or any(cell.numeric for cell in lines[0].values()):
            return False
        if any(cell.numeric for line in lines[1:6] for column, cell in line.items() if column in lines[0]):
            return True
        return all(cell.marked for cell in lines[0].values()) and not all(cell.marked for cell in lines[1].values())

    def continues(self, above, gap, region):
        """Whether the table in ``above`` (first and last column) goes on below an empty row."""
        if gap > 2 or above is None or self.is_text(region) or self.has_header(region):
            return False
        first, last = self.extent(region)
        return above[0] <= first and last <= above[1] + (above[1] - above[0] > 3)  # remarks may stand beside a wide table

    @staticmethod
    def extent(region):
        return min(min(line) for _, line in region), max(max(line) for _, line in region)

    def place(self, region, depth=0):
        """Write the parts of a region from top to bottom, tables side by side from left to right."""
        bands, groups, above = self.bands(region), [], None
        for index, (gap, band) in enumerate(bands):
            following = bands[index + 1] if index + 1 < len(bands) else None
            if self.continues(above, gap, band) or (
                    above and self.is_text(band) and len(band) < 3 and gap < 3 and min(band[0][1]) == above[0]
                    and following and self.continues(above, *following)):
                groups[-1] += band
            else:
                groups.append(band)
                above = None if self.is_text(band) else self.extent(band)
        for group in groups:
            parts = self.side_by_side(group) if depth < 8 else [group]
            for part in parts:
                if len(parts) > 1:
                    self.place(part, depth + 1)
                else:
                    self.write(part)

    def side_by_side(self, region):
        """Cut at an empty column when both sides are tables of their own."""
        start = next((index for index, (_, line) in enumerate(region) if len(line) > 1), len(region))
        lines = region[start:]
        if len(lines) < 2:
            return [region]
        columns = sorted({column for _, line in lines for column in line})
        gaps = [pair for pair in zip(columns, columns[1:]) if self._between(*pair, self.hidden_columns)]
        for before, _ in gaps[:20]:
            halves = [[(row, part) for row, line in lines if (part := {column: cell for column, cell in line.items()
                                                                       if (column <= before) == left})] for left in (True, False)]
            wide = [[line for _, line in half if len(line) > 1] for half in halves]
            if min(map(len, wide)) < 2 and not all(halves[0][-1][0] < row or row < halves[0][0][0] for row, _ in halves[1]):
                continue
            left, right = (half[0][1] for half in halves)
            column = min(min(line) for _, line in halves[1])
            labels = [line[column] for _, line in halves[1][1:] if column in line]
            if sum(cell.numeric for cell in labels) * 2 > len(labels) and left[min(left)].text != right[min(right)].text:
                continue  # numbers without names of their own belong to the names on the left
            names = [{cell.text for cell in (lines_[0] if lines_ else half[0][1]).values()} for lines_, half in zip(wide, halves)]
            titled = all(len(half[0][1]) == 1 and len(half) > 1 and len(half[1][1]) > 1 for half in halves) and halves[0][0][0] == halves[1][0][0]
            if names[0] & names[1] or titled or abs(halves[0][0][0] - halves[1][0][0]) > 1:
                return [region[:start] + halves[0], halves[1]]
        return [region]

    def write(self, region):
        """One table with the texts right above and below it."""
        columns = sorted({column for _, line in region for column in line})
        if self.is_text(region):
            texts = [cell.text for _, line in region for cell in line.values()]
            a_list = len(columns) == 1 < len(region) and all(len(text) <= 60 and "\n" not in text for text in texts) and (
                len(texts) > 4 or any(cell.numeric for _, line in region for cell in line.values()))
            if not a_list:
                self.texts(region)
                return
        region = self.one_header(region, columns[0])
        start, end = 0, len(region)
        if len(columns) > 1:
            while start < end - 1 and len(region[start][1]) == 1:
                following = region[start + 1][1]
                if (start == 0 and len(columns) == 2 and any(cell.numeric for cell in following.values())
                        and len(next(iter(region[start][1].values())).text) <= 30 and not self._span(region[start])):
                    break  # "Name" above "Ani | 12" is a header with a blank cell
                start += 1
            while end > start + 1 and len(region[end - 1][1]) == 1:
                (_, line) = region[end - 1]
                if len(next(iter(line.values())).text) <= 80 and not self._span(region[end - 1]):
                    break
                end -= 1
        self.texts(region[:start])
        lines = region[start:end]
        columns = sorted({column for _, line in lines for column in line})
        area, filled = len(lines) * len(columns), sum(len(line) for _, line in lines)
        self.empty += area - filled  # these take room too
        if area > self.options.max_cells and area > 10 * filled or self.empty > self.options.max_sheet_cells:
            self.sparse = True
            lines = [(row, {1: Cell(_name((row, column)), False, False), 2: cell}) for row, line in lines for column, cell in sorted(line.items())]
            self.output.append(pipe_table([["Cell", "Value"]] + [[_ready(line[1].text), _ready(line[2].text)] for _, line in lines], escape=None))
        else:
            if not self.titled and (self.tables or not self.at_corner):
                self.output.append(f"Table starts at cell {_name((lines[0][0], columns[0]))}.\n")
            self.output.append(self.grid(lines, columns))
        self.tables, self.titled = self.tables + 1, False
        self.texts(region[end:])

    def one_header(self, region, first):
        """Join column names that are written over several rows, with the first column named in the last of them."""
        named = next((index for index, (_, line) in enumerate(region[:7]) if first in line), 0)
        head = [line for _, line in region[:named + 1]]
        if (named == 0 or named + 1 == len(region) or any(cell.numeric for line in head for cell in line.values())
                or not any(cell.numeric for cell in region[named + 1][1].values()) or max(map(len, head[:-1])) < 2
                or not set().union(*head) <= set(head[-1])
                or any((row, column) in self.spans or (row, column) in self.links for row, line in region[:named + 1] for column in line)):
            return region
        joined = {column: cell._replace(text="\n".join(line[column].text for line in head if column in line))
                  for column, cell in head[-1].items()}
        return [(region[named][0], joined)] + region[named + 1:]

    def _span(self, line):
        """Whether the only cell of a line is merged with those beside it."""
        column = next(iter(line[1]))
        return self.spans.get((line[0], column), (0, column))[1] > column

    def texts(self, region):
        self.titled = self.titled or bool(region)
        for row, line in region:
            for column, cell in line.items():
                link = self.links.get((row, column))
                parts = [part for part in cell.text.split("\n") if part.strip()]
                self.output += [escape_line_start(_ready(part.strip(), link).replace("\\|", "|")) + "\n" for part in parts]

    def grid(self, lines, columns):
        """A pipe table, or an HTML table when merged cells matter for reading it."""
        rows = [row for row, _ in lines]
        spans = {}
        for index, (row, line) in enumerate(lines):
            for column in line:
                last = self.spans.get((row, column))
                if last is not None:
                    height = bisect_left(rows, last[0] + 1) - index
                    width = bisect_left(columns, last[1] + 1) - bisect_left(columns, column)
                    if height > 1 or 1 < width < len(columns):
                        spans[row, column] = height, width
        heads = self.heads(lines, spans)
        if any(width > 1 for _, width in spans.values()) and len(lines) <= MAX_HTML_ROWS:  # below a tall cell, empty ones read well
            return self.html(lines, columns, spans, heads)
        output = []
        for index, (row, line) in enumerate(lines):
            if index % 5000 == 4999:
                progress.still_working()
            texts = [_ready(line[column].text, self.links.get((row, column))) if column in line else "" for column in columns]
            if index < heads:  # say for every column what a merged header stands over
                for place, column in enumerate(columns):
                    width = spans.get((row, column), (1, 1))[1]
                    texts[place + 1:place + width] = [texts[place]] * (width - 1)
            output.append(texts)
        return pipe_table(output, escape=None)

    @staticmethod
    def heads(lines, spans):
        """How many lines at the top name the columns."""
        count, index = 1, 0
        while index < min(count, 6):
            row, line = lines[index]
            for column in line:
                height, width = spans.get((row, column), (1, 1))
                end = index + height
                if width > 1 and end < len(lines) and not any(cell.numeric for cell in lines[end][1].values()):
                    end += 1  # the names below a merged header
                count = max(count, end)
            index += 1
        return count if count < len(lines) else 1

    def html(self, lines, columns, spans, heads):
        taken, output = set(), []
        for index, (row, line) in enumerate(lines):
            cells = []
            for place, column in enumerate(columns):
                if (index, place) in taken:
                    continue
                height, width = spans.get((row, column), (1, 1))
                taken.update((index + down, place + right) for down in range(height) for right in range(width))
                size = (f' colspan="{width}"' if width > 1 else "") + (f' rowspan="{height}"' if height > 1 else "")
                text = ""
                if column in line:
                    text = _raised(html.escape(line[column].text, quote=False).replace("\n", "<br/>"))
                    link = self.links.get((row, column))
                    text = f'<a href="{html.escape(link)}">{text}</a>' if link else text
                name = "th" if index < heads else "td"
                cells.append(f"<{name}{size}>{text}</{name}>")
            output.append(f"<tr>{''.join(cells)}</tr>\n")
        return "<table>" + "".join(output) + "</table>\n"


def _uncover(sheet):
    """A merged cell shows its text as long as a part of it is visible: move it out of the hidden rows and columns."""
    for index, (top, left, bottom, right) in enumerate(sheet.merged):
        cell = sheet.concealed.get((top, left))
        if cell is None:
            continue
        row = next((row for row in range(top, min(bottom, top + 1000) + 1) if row not in sheet.hidden_rows), None)
        column = next((column for column in range(left, right + 1) if column not in sheet.hidden_columns), None)
        if row and column and column not in sheet.cells.get(row, ()):
            sheet.cells[row] = dict(sorted({**sheet.cells.get(row, {}), column: cell}.items()))
            sheet.merged[index] = row, column, bottom, right


def _spans(book, sheet):
    """{first cell: last cell} of the merged ranges that show a text; texts below others stay visible."""
    spans, covered = {}, set()
    if not sheet.cells:
        return spans
    bottom, right = max(sheet.cells), max((max(line) for line in sheet.cells.values() if line), default=0)
    for top, left, last_row, last_column in sheet.merged:
        last_row, last_column = min(last_row, bottom), min(last_column, right)
        if left not in sheet.cells.get(top, ()) or last_row < top or last_column < left:
            continue
        book.steps += (last_row - top + 1) * (last_column - left + 1)
        if book.steps > MAX_STEPS:
            break
        area = {(row, column) for row in range(top, last_row + 1) for column in range(left, last_column + 1)}
        if len(area) > 1 and not area & covered and sum(column in sheet.cells.get(row, ()) for row, column in area) == 1:
            covered |= area
            spans[top, left] = last_row, last_column
    return spans


def _links(book, sheet, targets):
    """{cell: address} for links a viewer may open, and notes for the others."""
    links, notes, tips, size = {}, [], {}, sum(map(len, sheet.cells.values()))
    for area, relation, location, tip in sheet.links:
        if area is None:
            continue
        target = _clean(targets.get(relation, ""))
        address = target + ("#" + location if target and location else "")
        top, left, bottom, right = area
        if (top, left) == (bottom, right):
            places = [(top, left)] if left in sheet.cells.get(top, ()) else []
        else:
            book.steps += size
            if book.steps > MAX_STEPS:
                break
            places = [(row, column) for row, line in sheet.cells.items() if top <= row <= bottom
                      for column in line if left <= column <= right]
        if sheet.hides(top, left) and not places:
            continue
        if places and address and safe_link_target(address):
            links.update(dict.fromkeys(places, address))
        elif address or location:
            notes.append(_link_note(_name((top, left)), address or location))
        tip = _without_folders(tip)
        if tip and tip not in (_without_folders(address), location):
            tips.setdefault(tip, []).extend(places or [(top, left)])
    for text, cells, seen, _ in sheet.formulas.values():
        match = re.match(r'=HYPERLINK\("([^"]+)"\s*[,)]', text) if seen else None
        if match and safe_link_target(match[1]):
            links.update((cell, match[1]) for cell in cells if cell[1] in sheet.cells.get(cell[0], ()))
    return links, notes + [f"{_ranges(cells)} (screen tip): {_inline(tip)}" for tip, cells in tips.items()]


def _without_folders(address):
    """An address; of a file on a computer only its name, as the folders and the server name their owner."""
    plain = unquote(address).rstrip("\\/")
    name = description_without_path(plain)
    return address if name == plain else name


def _link_note(place, address):
    text = _inline(_without_folders(address))
    return (f"{place}: " if place else "") + (_link(text, address) if safe_link_target(address) else text)


def _comments(book, related, sheet):
    """Notes and discussions as "A4 (Rina): text"."""
    output, discussed = [], set()
    for kind, _, target, _ in related:
        if kind == "threadedComment":
            for node in book.children(target):
                place = _place(node.get("ref"))
                text = " ".join(child.text or "" for child in node if child.tag.endswith("}text"))
                if place and text.strip():
                    discussed.add(place)
                    output.append((place, book.people.get(node.get("personId"), ""), text))
    for kind, _, target, _ in related:
        root = book.part(target) if kind == "comments" else None
        if root is None:
            continue
        authors = [author.text or "" for author in root.iter(_MAIN + "author")]
        for node in root.iter(_MAIN + "comment"):
            place, index = _place(node.get("ref")), _number(node.get("authorId"))
            text = "".join(part.text or "" for part in node.iter(_MAIN + "t")).strip()
            author = authors[index] if index < len(authors) else ""
            if place and text and place not in discussed:
                output.append((place, "" if author == "None" else author, text.removeprefix(author + ":") if author else text))
    output.sort(key=lambda entry: entry[0])
    for place, *_ in output:
        if sheet.hides(*place):
            sheet.skip(*place)
    return [f"{_name(place)}{f' ({_inline(author)})' if author.strip() else ''}: {_inline(text)}"
            for place, author, text in output if not sheet.hides(*place) and text.strip()]


def _chart(book, part, location, names, visible):
    """The line that names a chart, and its numbers when no visible sheet shows them."""
    if part not in book.charts:  # a small file can show one chart in thousands of places
        book.charts[part] = _chart_content(book, part, visible)
    labels, ranges, rows = book.charts[part]
    text = _chart_line(location, "; ".join(filter(None, (names, labels))), ranges) + rows
    book.grow(text)
    return text


def _chart_content(book, part, visible):
    """(labels from other cells, ranges, table of its numbers) of a chart."""
    from .docx_structure import chart_rows
    from .office_structure import modern_chart_rows
    labels, ranges, rows = "", [], ""
    try:
        root = etree.fromstring(book.archive.read(book.names[part.lower()]), etree.XMLParser(resolve_entities=False, no_network=True))
        ranges = list(dict.fromkeys(book.with_files(_clean((book.defined.get(node.text) if (node.text or "").startswith("_xlchart.") else node.text) or ""))
                                    for node in root.iter("{*}f") if node.getparent().tag.endswith("}datalabelsRange")
                                    or node.getparent().getparent().tag.rsplit("}", 1)[-1] in {"val", "yVal", "cat", "xVal", "bubbleSize", "data"}))
        if UNKNOWN_CHART_RANGE in ranges:
            for node in list(root.iter("{*}ser")):
                if not (node.findtext("{*}val//{*}f") or "").startswith(STORED_CHART_VALUES_PREFIX):
                    node.getparent().remove(node)
            shown = not any(cells.startswith(STORED_CHART_VALUES_PREFIX) for cells in ranges)
            ranges = [cells for cells in ranges if cells != UNKNOWN_CHART_RANGE and not cells.startswith(STORED_CHART_VALUES_PREFIX)]
        else:  # numbers that were typed into the chart have no range
            shown = bool(ranges) and all(reference.rpartition("!")[0].strip("'").replace("''", "'") in visible for reference in ranges) and not any(
                root.find(f".//{{*}}{place}/{{*}}{kind}/{{*}}pt") is not None for place in ("val", "yVal", "cat", "xVal") for kind in ("numLit", "strLit"))
        if not shown:
            lines = chart_rows(root)[1] or modern_chart_rows(root)
            if len(lines) > MAX_CHART_ROWS or lines and len(lines[0]) > MAX_CHART_COLUMNS:
                book.notes.append(f"Only the first {MAX_CHART_ROWS:,} rows and {MAX_CHART_COLUMNS} columns of the numbers of a chart are in the result.")
                lines = [line[:MAX_CHART_COLUMNS] for line in lines[:MAX_CHART_ROWS]]
            told = "\n".join(str(value) for line in lines for value in line)
            texts = dict.fromkeys(label.text or "" for label in islice(root.iterfind(".//{*}dlblRangeCache/{*}pt/{*}v"), MAX_CHART_ROWS))
            labels = "; ".join(text for text in texts if text not in told)  # the others stand beside their numbers
            if lines:
                rows = "\n" + pipe_table([[str(value) for value in line] for line in lines])
    except Exception:  # a broken chart costs its numbers only
        pass
    return labels, ranges, rows


def _chart_line(location, names, ranges):
    text = ("Chart" + (f" anchored at {location}" if location else "")) + (f": {_inline(names)}" if names else "")
    text += f" (data: {', '.join(map(code_span, ranges[:20]))})" if ranges else ""
    return text + "\n"


def _outlines(data):
    """The shapes of a VML drawing, which older versions of Excel read."""
    data = re.sub(rb"<br\s*>(?!\s*</br)", b"<br/>\n", data or b"<none/>")  # Excel does not close it
    root = etree.fromstring(data, etree.XMLParser(recover=True, resolve_entities=False, no_network=True))
    return [] if root is None else list(root.iter("{urn:schemas-microsoft-com:vml}shape"))


def _shape_number(shape):
    return (shape.get("{urn:schemas-microsoft-com:office:office}spid") or shape.get("id") or "").rpartition("s")[2]


def _choice(sheet, source, chosen, items=()):
    """What a drop-down or a list box on the sheet offers, and what is chosen."""
    offered, area = ", ".join(items) or source, parse_cell_range(source)
    if not offered:
        return ""
    if 0 < chosen <= len(items):
        text = items[chosen - 1]
    else:
        place = (area[0] + chosen - 1, area[1]) if area and chosen <= area[2] - area[0] + 1 else (0, 0)
        cell = sheet.cells.get(place[0], {}).get(place[1]) or sheet.concealed.get(place)
        text = cell.text if cell else f"number {chosen}"
    return f"Choices: {offered}" + (f" (chosen: {text})" if chosen else "")


def _old_controls(book, sheet, related):
    """Form controls that only the drawing for old versions has, as Excel 2007 and XlsxWriter write them: [(cell, text)]."""
    output = []
    for kind, _, target, external in related:
        name = book.names.get(target.lower()) if kind == "vmlDrawing" and not external else None
        if name is None:
            continue
        try:
            data = book.archive.read(name)
            if data.count(b"ObjectType=") == data.count(b'ObjectType="Note"'):  # most have nothing but the frames of comments
                continue
            for shape in _outlines(data):
                control = shape.find("{urn:schemas-microsoft-com:office:excel}ClientData")
                kind = None if control is None else control.get("ObjectType")
                if kind not in {"Button", "Checkbox", "Dialog", "Drop", "Edit", "GBox", "Label", "List", "Radio"} or _shape_number(shape) in sheet.controls:
                    continue
                state = _CHECKED.get({"1": "Checked", "2": "Mixed"}.get(control.findtext("{*}Checked")), "☐ ") if kind in {"Checkbox", "Radio"} else ""
                if kind in {"Drop", "List"}:
                    state = _choice(sheet, book.with_files(control.findtext("{*}FmlaRange") or ""), _number(control.findtext("{*}Sel")))
                text = " ".join("".join(line.itertext()) for box in shape.iter("{urn:schemas-microsoft-com:vml}textbox") for line in box)
                place = re.findall(r"\d+", control.findtext("{*}Anchor") or "")
                if (state + text).strip():
                    output.append(((_number(place[2]), _number(place[0])) if len(place) > 2 else (0, 0), state + text))
        except Exception:
            sheet.damaged = True
    return [(_corner(*map(str, place)), text) for place, text in sorted(output)]


def _objects(book, sheet, related, images, visible):
    """Text boxes, charts and pictures of a sheet: (texts, sections, links of shapes)."""
    from ..embedded_media.converter import MIME_TYPES
    from .html_converter import REMOTE_PICTURE_WARNING, url_scheme
    parts = {name: target for _, name, target, external in related if not external}
    states = {}
    for shape, relation in sheet.controls.items():
        root = book.part(parts.get(relation, ""))
        if root is not None and root.get("objectType") in {"CheckBox", "Radio"}:
            states[shape] = _CHECKED.get(root.get("checked"), "☐ ")
        elif root is not None and root.get("objectType") in {"Drop", "List"}:
            states[shape] = _choice(sheet, book.with_files(root.get("fmlaRange") or ""), _number(root.get("sel")),
                                    [item.get("val") or "" for item in root.iterfind("{*}itemLst/{*}item")])
    boxes, sections, links, equations = [], [], [], {}
    for relation in dict.fromkeys(sheet.drawings):
        name = book.names.get(parts.get(relation, "").lower())
        try:
            found = drawing_objects(book.archive, name, states, equations, book.grow) if name else []
        except UnsupportedSource:
            raise
        except Exception:
            sheet.damaged = True
            continue
        for part, location, text, data in found:
            location = "" if location.startswith("absolute") else location
            if data == "damaged" and part is None:
                sheet.damaged = True
            elif data == "link" and part is None:
                links.append(_link_note(location, _clean(text)))
            elif part is None:
                text = _inline(text)
                for token in re.findall("HDMMATH[0-9A-F]{32}", text):
                    text = text.replace(token, equations.get(token, ""))
                boxes.append((f"{location}: " if location else "") + text)
            elif data is None:
                sections.append(_chart(book, part, location, _clean(text), visible))
            elif isinstance(data, str):
                name = description_without_path(" ".join(_clean(text or "").split()))
                shown = _link(_inline(f"Picture: {name}" if name else "Picture"), data) if url_scheme(data) in {"http", "https"} else None
                if shown:
                    book.notes.append(REMOTE_PICTURE_WARNING)
                sections.append(f"Image{' anchored at ' + location if location else ''}: "
                                + (shown or _inline(f"[Picture not included: {name or 'no description'}]")) + "\n")
            else:
                mime = MIME_TYPES.get(Path(part).suffix.lower(), "application/octet-stream")
                label = " — ".join(filter(None, (sheet.title, location))) + (f": {description_without_path(text)}" if text else "")
                sections.append(f"Image{' anchored at ' + location if location else ''}:\n\n" + images.add(data, mime, label) + "\n")
    boxes += [f"{location}: {_inline(text)}" for location, text in _old_controls(book, sheet, related)]
    media = {}
    for part, text, location in sheet.pictures:
        try:
            if part not in media:  # one picture may stand in thousands of cells
                media[part] = book.archive.read(book.names[part.lower()])
            data = media[part]
        except Exception:
            sheet.damaged = True
            continue
        mime = MIME_TYPES.get(Path(part).suffix.lower(), "application/octet-stream")
        sections.append(f"Image in {location}:\n\n" + images.add(data, mime, f"{sheet.title} — {location}" + (f": {description_without_path(text)}" if text else "")) + "\n")
    return boxes, sections, links


def _embedded(book, sheet, related, images, objects):
    """The files inside a sheet, converted where they stand, or their preview pictures."""
    from ..embedded_media.converter import MIME_TYPES
    from .embedded_files import linked_file_name
    if not sheet.embedded:
        return []
    parts = {name: target for _, name, target, external in related if not external}
    linked = {name: target for _, name, target, external in related if external}

    def read(part):
        try:
            return book.archive.read(book.names[part.lower()]) if part and part.lower() in book.names else b""
        except Exception:
            sheet.damaged = True
            return b""

    outlines = {}  # shape: its cell and its picture, as old Excel versions wrote them
    for drawing in parts.values():
        if drawing.endswith(".vml"):
            pictures = {name: target for _, name, target, external in book.relations(drawing) if not external}
            for shape in _outlines(read(drawing)):
                image = shape.find("{urn:schemas-microsoft-com:vml}imagedata")
                key = "" if image is None else image.get("{urn:schemas-microsoft-com:office:office}relid", "")
                place = re.findall(r"\d+", shape.findtext(".//{urn:schemas-microsoft-com:office:excel}Anchor") or "")
                outlines[(shape.get("id") or "").rpartition("s")[2]] = (
                    _corner(place[2], place[0]) if len(place) > 2 else "", pictures.get(key, ""))
    sections = []
    for shape, (program, icon, key, link, picture, location) in sheet.embedded.items():
        old_location, old_picture = outlines.get(shape, ("", ""))
        location, picture, link = location or old_location, parts.get(picture, old_picture), linked.get(key) or link
        where, preview = f" anchored at {location}" if location else "", read(picture)
        found = None if link else objects.add(read(parts.get(key)), program, icon)
        if found and found[1]:
            sections.append(f"*{found[0][:-1]}{where}:*\n\n{found[1]}\n")
        elif found or link:
            link = book.outside.get(link[1:].partition("]")[0], link)  # "[1]!Item" is a number in the list of linked files
            sections.append(f"[{_inline(found[0][1:-1] if found else f'Linked file: {linked_file_name(link)}')}]{where}\n")
        else:
            sections.append(f"Object{where}: {_inline(program or 'unknown')}\n")
        if preview and (found is None or "Chart" in program or not (found[2] or icon)):
            suffix = Path(picture).suffix.lower()
            sections.append(images.add(preview, MIME_TYPES.get(suffix, "image/x-" + suffix[1:]), f"{sheet.title} — {location or 'object'}") + "\n")
        elif preview:
            objects.replace_picture(preview)
    return sections


def _described(book, related):
    """The descriptions of tables and the titles of slicers: (texts, texts)."""
    tables, slicers = [], []
    for kind, _, target, _ in related:
        if kind == "table" and (root := book.part(target)) is not None:
            for node in root.iter("{http://schemas.microsoft.com/office/spreadsheetml/2009/9/main}table"):
                text = ": ".join(filter(None, (_inline(node.get(key) or "") for key in ("altText", "altTextSummary"))))
                tables += [f"{_inline(root.get('ref') or '')}: {text}"] if text else []
        elif kind == "slicer":
            slicers += filter(None, (_inline(node.get("caption") or "") for node in book.children(target)))
    return tables, slicers


def _sheet_markdown(book, sheet, related, images, visible, warnings, embedded):
    targets = {name: target for _, name, target, external in related if external}
    _uncover(sheet)
    links, link_notes = _links(book, sheet, targets)
    layout = _Layout(sheet, links, _spans(book, sheet), book.options)
    boxes, objects, clicks = _objects(book, sheet, related, images, visible)
    objects += _embedded(book, sheet, related, images, embedded)
    formulas = [f"{_ranges(cells)}: {code_span(text)}" for text, cells, _, listed in sheet.formulas.values() if listed]
    sparklines = [f"{_inline(place)}: {code_span(data)}" for place, data in sheet.sparklines]
    tables, slicers = _described(book, related)
    sections = layout.output
    notes = titled_bullet_lists((("Formulas", formulas), ("Links", link_notes + clicks), ("Comments", _comments(book, related, sheet)),
                        ("Choices", _validated(sheet.choices)), ("Input messages", _validated(sheet.messages)), ("Scenarios", sheet.scenarios), ("Table descriptions", tables),
                        ("Slicers", slicers), ("Sparklines", sparklines), ("Text boxes", boxes),
                        ("Header and footer", list(dict.fromkeys(sheet.page_texts)))))
    if notes:
        sections.append(notes + "\n")
    sections += objects
    if layout.sparse:
        warnings.append(f"Worksheet {sheet.title} is sparse over a large range; its cells are listed instead of a grid.")
    if sheet.skipped_rows or sheet.skipped_columns:
        counts = [f"{count} {name}{'s' if count > 1 else ''}" for count, name in (
            (sheet.skipped_rows, "row"), (len(sheet.skipped_columns), "column")) if count]
        warnings.append(f"Hidden rows or columns skipped in worksheet: {sheet.title} ({', '.join(counts)}"
                        + ("; a filter is on)" if sheet.filtered else ")"))
    if sheet.masked:
        warnings.append(f"{sheet.masked} cell(s) show nothing because of their number format; their values were left out: {sheet.title}")
    return sections


def _names_used(book, formulas):
    """Names and tables that the formulas mention, with what they stand for."""
    words = Counter(word for text in formulas for word in re.findall(r"[^\W\d][\w.]*", re.sub(r'"[^"]*"', "", text)))
    return [f"{_inline(name)}: {code_span('=' + book.with_files(target))}" for name, target in book.defined.items() if name in words and target]


def workbook_to_markdown(source, options):
    """Convert an .xlsx file."""
    from ..embedded_media.placement import ImageCollector
    from .embedded_files import EmbeddedFiles
    embedded = EmbeddedFiles(options)
    images, warnings, sections, damaged, hidden, formulas = ImageCollector(), [], [], [], [], []
    with ZipFile(source) as archive:
        book = Workbook(archive, options)
        missing = set(options.sheets) - {title for title, *_ in book.sheets}
        if missing:
            raise ValueError("Requested worksheet is missing: " + ", ".join(sorted(missing)))
        wanted = []
        for title, state, kind, part in book.sheets:
            if options.sheets and title not in options.sheets:
                continue
            if state == "visible" or options.include_hidden or title in options.sheets:
                wanted.append((title, kind, part))
            else:
                hidden.append(title)
        visible = {title for title, *_ in wanted}
        uncached, read, found = 0, set(), False
        for number, (title, kind, part) in enumerate(wanted):
            title = _clean(title).strip() or f"Sheet {number + 1}"
            related = book.relations(part)
            heading = "## " + single_line_text(title) + "\n"
            if part.lower() not in book.names or part in read:
                damaged.append(title)
                continue
            read.add(part)
            sheet = book.read(title, part)
            if kind == "chartsheet":
                boxes, objects, clicks = _objects(book, sheet, related, images, visible)
                content = [re.sub("^Chart(?: anchored at A1)?", "Chart sheet", text) for text in objects] or ["Chart sheet\n"]
                notes = titled_bullet_lists((("Links", clicks), ("Text boxes", boxes), ("Header and footer", list(dict.fromkeys(sheet.page_texts)))))
                content += [notes + "\n"] if notes else []
            else:
                content = _sheet_markdown(book, sheet, related, images, visible, warnings, embedded)
            found = found or bool(content)
            formulas += [text for text, _, seen, _ in sheet.formulas.values() if seen] + sheet.sources
            uncached += sheet.uncached
            if sheet.damaged:
                damaged.append(title)
            if content or not _DEFAULT_NAME.fullmatch(title):
                sections += [heading, *content]
            if options.metadata_mode == "embedded":
                sections.append(metadata_section(f"Cell metadata — {title}", code_fence(json.dumps({
                    "sheet": title, "merged_ranges": [f"{_name(area[:2])}:{_name(area[2:])}" for area in sheet.merged],
                    "cells": sheet.records}, ensure_ascii=False, indent=2), "json"), "spreadsheet-cells"))
            book.progress = number + 1, len(wanted)
            progress.report(*book.progress)
        names = titled_bullet_lists((("Names in formulas", _names_used(book, formulas)),))
    if names:
        sections.append(names + "\n")
    if hidden:
        warnings.insert(0, "Hidden worksheet skipped: " + ", ".join(hidden))
    if not found and (damaged or any("damaged" in note for note in book.notes)):
        raise UnsupportedSource(DAMAGED_MESSAGE)  # an empty result would look like an empty workbook
    if damaged:
        warnings.append("Parts of this workbook are damaged and were left out; check the worksheets: " + ", ".join(damaged))
    if uncached:
        warnings.append(f"{uncached} formula(s) have no stored result, so the formula is shown. Open and save the workbook in Excel to get the values.")
    if not sections:
        warnings.append("The source file has no text.")
    if embedded.files:
        sections.append(embedded.file_list())
    return ConversionResult(source, "xlsx", embedded.place("\n".join(sections)), tuple(dict.fromkeys(book.notes + warnings + embedded.warnings)),
                            inline_images=tuple(images.images), replaced_images=frozenset(embedded.replaced))
