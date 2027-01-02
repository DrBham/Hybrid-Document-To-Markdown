"""Convert .xlsx workbooks to Markdown.

``Workbook`` reads the XML parts of the package into ``Sheet`` objects, ``_SheetLayout`` finds the texts and tables on
a sheet, and the functions behind it write the rest: links, comments, charts, pictures and embedded files.
``workbook_to_markdown`` is the entry point. Old workbooks come here as the .xlsx file that legacy_excel writes.
"""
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
from ..core.markdown_escaping import (
    table_cell_text, escape_line_start, code_fence, single_line_text, safe_link_target, metadata_section,
    titled_bullet_lists, pipe_table, description_without_path)
from .cell_format import BUILTIN_NUMBER_FORMATS, format_number, format_text
from .office_package import DAMAGED_MESSAGE
from .office_structure import drawing_objects, parse_xml, relationship_targets

MAX_ROWS, MAX_COLUMNS = 1048576, 16384
MAX_CELL_TAGS = 5_000_000  # with the empty ones, which only cost time
MAX_CELL_CHECKS = 2_000_000  # cells looked at for merged ranges and links, of a whole workbook
MAX_HIDDEN_CELLS = 10_000  # kept of a sheet
MAX_HTML_ROWS = 200  # a longer table with merged cells is easier to read as a pipe table
# The charts of old workbooks, which legacy_excel writes, have two ranges that no real workbook has.
UNKNOWN_CHART_RANGE = "[0]!$A$1"  # the numbers are not known
STORED_CHART_VALUES_PREFIX = "[0]!$B$"  # the beginning of a range for numbers that only the chart has
MAX_CHART_ROWS, MAX_CHART_COLUMNS = 1000, 100
_MAIN_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_RELATION_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
_CELL_TAG, _VALUE_TAG, _FORMULA_TAG, _INLINE_TEXT_TAG, _ROW_TAG = (
    _MAIN_NS + name for name in ("c", "v", "f", "is", "row"))
_CELL_REFERENCE_PATTERN = re.compile(r"\$?([A-Z]{1,3})\$?(\d{1,7})$")
_FORMULA_REFERENCE_PATTERN = re.compile(r'"[^"]*"|\'[^\']*\'|(?<![\w.$])(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![\w(.])')
# [1]Sheet1! means a sheet of the first linked file. Groups: quoted text; quote; number of the file; sheet.
_LINKED_FILE_PATTERN = re.compile(r"""("[^"]*")|(?<![\w.\])\[])('?)\[(\d+)\]((?:[^'"!\[\]]|'')*)'?!""")
_RELATIVE_REFERENCE_PATTERN = re.compile(r'"[^"]*"|\'[^\']*\'|\x05(-?\d+)(\$?):(-?\d+)(\$?)\x05')
# Marks functions newer than the file format; Excel hides it.
_NEWER_FUNCTION_PREFIX_PATTERN = re.compile(r"\b_xl(?:fn|ws|udf|pm)\.")
_ESCAPED_CHARACTER_PATTERN = re.compile(r"_x([0-9A-Fa-f]{4})_")
_CONTROL_CHARACTER_PATTERN = re.compile(r"[\0-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
# Marks around raised, lowered and struck out parts while a text is processed. They are control characters, as these
# are removed from the texts of the file.
_SCRIPT_MARKS = {"superscript": ("\1", "\2"), "subscript": ("\3", "\4")}
_STRIKE_START, _STRIKE_END = "\5", "\6"
_TAG_BY_MARK = {"\1": "<sup>", "\2": "</sup>", "\3": "<sub>", "\4": "</sub>", "\5": "<s>", "\6": "</s>"}


def _is_struck_out(font):
    strike = None if font is None else font.find(_MAIN_NS + "strike")
    return strike is not None and strike.get("val") not in {"0", "false"}


# What a new sheet is called in the languages of Excel: such a name tells a reader nothing when the sheet is empty.
_DEFAULT_SHEET_NAME_PATTERN = re.compile(
    r"(?:Sheet|Lembar|Tabelle|Feuil|Hoja|Planilha|Foglio|Blad|Ark|Arkusz|Лист) ?\d*")
# The codes in the header and footer of a page: && (an ampersand), sections, looks, fields such as the page number,
# font, colour, size.
_PAGE_CODE_PATTERN = re.compile(
    r"&(?:[&LCRBIUESXYGPNDTFAZ]|\"[^\"]*\"|K[0-9A-Fa-f]{2}(?:[0-9A-Fa-f]{4}|[+-]\d{3})|\d{1,3})")
# A header or footer of nothing but page numbers, such as "Page 1 of 9", is left out.
_PAGE_NUMBER_WORDS_PATTERN = re.compile(
    r"(?:(?i:page|halaman|hal|of|dari|seite|von|sheet|página|pagina|strona|strana|stránka|стр|страница|sivu|sida|side"
    r"|sayfa|oldal|trang|из|第|页面?|頁|ページ|共|페이지)|de|di|av|af|\W|\d)*")
# Errors by their number in the rich values; older versions of Excel see #VALUE! in the cell.
_NEWER_ERRORS = {"8": "#SPILL!", "9": "#CONNECT!", "10": "#BLOCKED!", "11": "#UNKNOWN!", "12": "#FIELD!",
                 "13": "#CALC!"}
_MARK_BY_CHECK_STATE, _UNCHECKED_MARK = {"Checked": "☑ ", "Mixed": "☒ "}, "☐ "

Cell = namedtuple("Cell", "text is_numeric is_emphasized")  # is_emphasized: bold or filled, as header cells are


def column_letters(number):
    """The name of a column: "A" for 1, "AA" for 27."""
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


def _parse_cell_reference(reference):
    """(row, column) of "B7", or None."""
    match = _CELL_REFERENCE_PATTERN.match(reference or "")
    if match is None:
        return None
    row, column = int(match[2]), _column_number(match[1])
    return (row, column) if 0 < row <= MAX_ROWS and column <= MAX_COLUMNS else None


def parse_cell_range(reference):
    """(first row, first column, last row, last column) of "B7:C9", or None."""
    first, _, last = (reference or "").partition(":")
    start, end = _parse_cell_reference(first), _parse_cell_reference(last or first)
    if start is None or end is None:
        return None
    return min(start[0], end[0]), min(start[1], end[1]), max(start[0], end[0]), max(start[1], end[1])


def _name_drawing_cell(row, column):
    """The name of a cell whose row and column are texts that count from 0, as in drawings."""
    return _cell_name((_parse_count(row) + 1, min(_parse_count(column) + 1, MAX_COLUMNS)))


def _cell_name(place):
    """The name of the cell at (row, column), such as "B7" for (7, 2)."""
    return f"{column_letters(place[1])}{place[0]}"


def _clean_text(text):
    """The text of a cell without the _x000D_ escapes and control characters of the file."""
    if "_x" in text:
        text = _ESCAPED_CHARACTER_PATTERN.sub(lambda match: chr(int(match[1], 16)), text)
        text = text.encode("utf-16-le", "surrogatepass").decode("utf-16-le", "replace")
    return _CONTROL_CHARACTER_PATTERN.sub("", text.replace("\r\n", "\n").replace("\r", "\n"))


def _collapse_spaces(text):
    """The text of a cell without outer spaces; a viewer shows runs of spaces as one."""
    text = text.strip()
    if "  " in text or "\n" in text or "\t" in text:
        text = re.sub(r" ?\n ?", "\n", re.sub(r"[ \t]+", " ", text))
    return text


def _make_relative(match, row, column):
    """A reference in a formula as the distance from its cell, so that copies of a formula become equal."""
    column_dollar, letters, row_dollar, digits = match.groups()
    if letters is None:  # a text or the name of a sheet
        return match[0]
    row_number, column_number = int(digits), _column_number(letters)
    row_part = f"{row_number}$" if row_dollar else f"{row_number - row}"
    column_part = f"{column_number}$" if column_dollar else f"{column_number - column}"
    return f"\5{row_part}:{column_part}\5"


def _make_absolute(match, row, column):
    """The reference that a distance from ``_make_relative`` means in another cell."""
    row_number, row_dollar, column_number, column_dollar = match.groups()
    if row_number is None:
        return match[0]
    row_number = int(row_number) + (0 if row_dollar else row)
    column_number = int(column_number) + (0 if column_dollar else column)
    if row_number < 1 or column_number < 1:
        return "#REF!"
    return f"{column_dollar}{column_letters(column_number)}{row_dollar}{row_number}"


def _formula_at(relative_formula, row, column):
    """The text of a relative formula in one cell."""
    return _RELATIVE_REFERENCE_PATTERN.sub(lambda match: _make_absolute(match, row, column), relative_formula)


def _mark_lines(text, before=_STRIKE_START, after=_STRIKE_END):
    """A text with marks around each of its lines, as the lines of a cell may become paragraphs."""
    return "\n".join(before + line + after if line.strip() else line for line in text.split("\n"))


def _measure_cell_font_part(node):
    """How many characters at the beginning of a text have the font of the cell; None when all of them have."""
    if not len(node) or node[0].tag != _MAIN_NS + "r":
        return None
    if node[0].find(_MAIN_NS + "rPr") is not None:
        return 0
    return len(_clean_text(node[0].findtext(_MAIN_NS + "t") or "")) if len(node) > 1 else None


def _read_rich_text(node):
    """A text with marks around its raised, lowered and struck out parts, without its phonetic guide."""
    output = []
    for child in node:
        if child.tag == _MAIN_NS + "t":
            output.append(_clean_text(child.text or ""))
        elif child.tag == _MAIN_NS + "r":
            text = _clean_text(child.findtext(_MAIN_NS + "t") or "")
            script = child.find(f"{_MAIN_NS}rPr/{_MAIN_NS}vertAlign")
            before = after = ""
            if script is not None and text.strip():
                before, after = _SCRIPT_MARKS.get(script.get("val"), ("", ""))
            if _is_struck_out(child.find(_MAIN_NS + "rPr")):
                before, after = _STRIKE_START + before, after + _STRIKE_END
            output.append(_mark_lines(text, before, after))
    return "".join(output)


def _read_phonetic_guide(node):
    """The phonetic guide of a string, which Excel shows above the text of the cells that ask for it."""
    return "".join(_clean_text(run.findtext(_MAIN_NS + "t") or "") for run in node.iterchildren(_MAIN_NS + "rPh"))


def _parse_count(text, default=0):
    """A whole number of the file that is not negative; ``default`` for anything else."""
    return int(text) if text and text.isascii() and text.isdigit() and len(text) < 10 else default


class FormulaGroup:
    """The cells that have a copy of the same formula."""

    __slots__ = "text", "cells", "is_visible", "is_listed"

    def __init__(self, text):
        self.text = text  # in the first cell
        self.cells = []
        self.is_visible = False  # whether one of the cells is
        self.is_listed = False  # below the table, which shows the results


class Sheet:
    """What is on one worksheet; rows and columns count from 1."""

    def __init__(self, title):
        self.title = title
        self.cells = {}  # row: {column: Cell}, only what is visible and not empty
        self.hidden_cells = {}  # (row, column): Cell, the first ones in hidden rows and columns
        self.formulas = {}  # formula relative to its cell: FormulaGroup
        self.hidden_rows, self.hidden_columns = set(), set()
        self.skipped_rows, self.skipped_columns = 0, set()  # the hidden ones that have a content
        self.is_filtered = self.damaged = False
        self.blanked_count = 0  # cells whose number format shows nothing
        self.uncalculated_count = 0  # formulas without a stored result
        self.links = []  # (range, relation id, place in the workbook, screen tip)
        self.merged = []  # ranges
        self.sparklines = []  # (cell, range of the numbers)
        self.controls = {}  # shape id: relation id of a check box, option button or list
        self.cells_by_choice = {}  # what cells offer: their ranges
        self.cells_by_message = {}  # what Excel says about the input: the ranges
        self.choice_ranges, self.scenarios = [], []  # formulas that choices come from; lines about values to try
        self.cell_pictures = []  # (part, description, cell) of pictures inside cells
        self.page_texts = []  # lines with the header and footer of the printed page
        self.drawings = []  # relation ids
        self.cell_records = []  # the metadata of each cell, when the user wants it
        # shape id: (program, is shown as an icon, relation id of the file, address of a linked file, relation id of the
        # preview, cell)
        self.embedded_objects = {}

    def is_hidden(self, row, column):
        return row in self.hidden_rows or column in self.hidden_columns

    def count_hidden(self, row, column):
        """Count the hidden row or column of a cell for the warning."""
        if row in self.hidden_rows:
            self.skipped_rows += row not in self.cells
            self.cells.setdefault(row, {})
        else:
            self.skipped_columns.add(column)


class Workbook:
    """The parts of a package that make up its sheets."""

    def __init__(self, archive, options):
        self.archive, self.options = archive, options
        # Part names have no upper and lower case; programs write them in both ways.
        self.part_names = {name.replace("\\", "/").lstrip("/").lower(): name for name in archive.namelist()}
        self.text_size = self.cell_count = self.cell_tag_count = self.cell_checks = 0  # so far, for the limits
        self.progress = 0, 1  # finished sheets, all sheets
        self.notes = []
        workbook_part = next((target for kind, _, target, _ in self.read_relations("") if kind == "officeDocument"),
                             "xl/workbook.xml")
        root = self.read_part(workbook_part)
        if root is None:
            raise UnsupportedSource(DAMAGED_MESSAGE)
        if root.tag != _MAIN_NS + "workbook":
            raise UnsupportedSource("This workbook uses a pre-release Excel format; "
                                    "save it in Excel as 'Excel Workbook (.xlsx)' and convert again.")
        properties = root.find(_MAIN_NS + "workbookPr")
        self.date1904 = properties is not None and properties.get("date1904") in {"1", "true"}
        relations = self.read_relations(workbook_part)
        targets = {name: (kind, target) for kind, name, target, external in relations if not external}
        # Without the list of parts the sheets have their usual names, in their order; a warning says that the
        # workbook is damaged.
        self.sheets = [(sheet.get("name") or "", sheet.get("state") or "visible",
                        *targets.get(sheet.get(_RELATION_ID),
                                     ("", "" if relations else f"xl/worksheets/sheet{number}.xml")))
                       for number, sheet in enumerate(root.findall(f"{_MAIN_NS}sheets/{_MAIN_NS}sheet"), 1)]
        self.defined_names = {
            name.get("name", ""): (name.text or "").strip()
            for name in root.findall(f"{_MAIN_NS}definedNames/{_MAIN_NS}definedName")
            if name.get("hidden") not in {"1", "true"} or name.get("name", "").startswith("_xlchart.")}
        self.linked_files = self._read_linked_files(root, targets)  # number in formulas, as text: file name
        self.chart_cache = {}  # part: the result of _read_chart
        self.cell_pictures = None  # by number or name, see _find_cell_picture; read when the first cell needs them
        # By the number of a cell style, as text:
        self.style_formats = {}  # (number format, is emphasized)
        self.script_marks = {}  # the marks for a raised or lowered font
        self.struck_styles = set()  # those with a struck out font
        part_by_kind = {}
        for kind, _, target, _ in relations:
            part_by_kind.setdefault(kind, target)
        self._read_styles(part_by_kind.get("styles", "xl/styles.xml"))
        self.shared_texts = []
        # By the index of a shared text:
        self.cell_font_lengths = {}  # how much of its beginning has the font of the cell, if not all
        self.phonetic_guides = {}
        self._read_shared_texts(part_by_kind.get("sharedStrings", "" if relations else "xl/sharedStrings.xml"))
        self.people = {}  # id of a person who takes part in discussions: name
        for kind, _, target, _ in relations:
            if kind == "person":
                for person in self.read_children(target):
                    self.people[person.get("id")] = person.get("displayName") or ""
        self.shown_numbers = {}  # the cache of show_number

    def _read_linked_files(self, root, targets):
        from .embedded_files import linked_file_name
        linked_files = {}
        entries = root.findall(f"{_MAIN_NS}externalReferences/{_MAIN_NS}externalReference")
        for number, entry in enumerate(entries, 1):
            _, part = targets.get(entry.get(_RELATION_ID), ("", ""))
            for _, _, target, external in self.read_relations(part):
                if external:
                    linked_files.setdefault(str(number), linked_file_name(target))
        return linked_files

    def read_part(self, name):
        """The root of a small part, or None when it is missing or broken."""
        name = self.part_names.get(name.lower())
        try:
            return None if name is None else parse_xml(self.archive.read(name))
        except Exception:  # zipfile, zlib and the parser fail in many ways on damaged packages
            self.notes.append("A part of this workbook is damaged; "
                              "links, notes, pictures or number formats may be missing.")
            return None

    def read_children(self, name):
        root = self.read_part(name)
        return () if root is None else list(root)

    def read_relations(self, owner):
        """(kind, id, target, is external) of every relation of one part."""
        folder, name = posixpath.split(owner)
        output = []
        for entry in self.read_children(posixpath.join(folder, "_rels", name + ".rels")):
            target, external = entry.get("Target") or "", entry.get("TargetMode") == "External"
            if not external:
                target = target.replace("\\", "/")
                path = target.lstrip("/") if target.startswith("/") else posixpath.join(folder, target)
                target = posixpath.normpath(path)
            output.append(((entry.get("Type") or "").rsplit("/", 1)[-1], entry.get("Id"), target, external))
        return output

    def iterate_elements(self, name, tags):
        """The elements of a large part one by one; a broken part ends early and raises."""
        with self.archive.open(self.part_names[name.lower()]) as stream:
            nodes = etree.iterparse(stream, tag=tags, resolve_entities=False, no_network=True, load_dtd=False)
            for index, (_, node) in enumerate(nodes):
                if index == 0 and node.getroottree().docinfo.doctype:
                    raise ValueError("Office files declare no document type")
                if index % 50_000 == 49_999:  # a large sheet takes a while on a slow computer
                    progress.report(*self.progress)
                yield node

    def count_text(self, text):
        """Add a text to the size of the result; raises when it becomes too large."""
        self.text_size += len(text)
        if self.text_size > self.options.max_output_bytes:
            raise UnsupportedSource("This workbook holds more text than the app allows. Split it into smaller files.")

    def name_linked_files(self, text):
        """A formula with the names of the linked workbooks in place of their numbers, as Excel shows it."""
        if not self.linked_files or "[" not in text:
            return text
        from .excel_formulas import sheet_prefix

        def name_file(match):
            file_name, sheet = self.linked_files.get(match[3]), (match[4] or "").replace("''", "'")
            if file_name is None:
                return match[0]
            return sheet_prefix(sheet, book=file_name) if sheet else sheet_prefix(file_name)

        return _LINKED_FILE_PATTERN.sub(name_file, text)

    def _read_styles(self, name):
        """What matters of each cell style: its number format, and whether its font or its background stands out."""
        root = self.read_part(name)
        if root is None:
            return
        code_by_id = dict(BUILTIN_NUMBER_FORMATS)
        for entry in root.iter(_MAIN_NS + "numFmt"):
            code_by_id[_parse_count(entry.get("numFmtId"), -1)] = _clean_text(entry.get("formatCode") or "General")
        fonts = root.findall(f"{_MAIN_NS}fonts/{_MAIN_NS}font")
        is_bold = [font.find(_MAIN_NS + "b") is not None and font.find(_MAIN_NS + "b").get("val") not in {"0", "false"}
                   for font in fonts]
        is_struck = [_is_struck_out(font) for font in fonts]
        scripts = [font.find(_MAIN_NS + "vertAlign") for font in fonts]
        script_marks = [None if script is None else _SCRIPT_MARKS.get(script.get("val")) for script in scripts]
        is_filled = [fill.find(f"{_MAIN_NS}patternFill[@patternType]") is not None
                     and fill.find(_MAIN_NS + "patternFill").get("patternType") not in {"none", "gray125"}
                     for fill in root.findall(f"{_MAIN_NS}fills/{_MAIN_NS}fill")]
        for index, entry in enumerate(root.findall(f"{_MAIN_NS}cellXfs/{_MAIN_NS}xf")):
            style, font, fill = str(index), _parse_count(entry.get("fontId")), _parse_count(entry.get("fillId"))
            if font < len(fonts):
                if script_marks[font]:
                    self.script_marks[style] = script_marks[font]
                if is_struck[font]:
                    self.struck_styles.add(style)
            code = code_by_id.get(_parse_count(entry.get("numFmtId")), "General")
            is_emphasized = font < len(fonts) and is_bold[font] or fill < len(is_filled) and is_filled[fill]
            self.style_formats[style] = "General" if code.lower() == "general" else code, is_emphasized

    def _find_cell_picture(self, kind, metadata_number, formula, raw):
        """(part, description) of a picture that stands in the cell itself (Excel 365, WPS), or None.

        Without a part the cell has a data type, such as a stock, or a picture of the web: the file has an error there,
        and Excel shows the description.
        """
        wps_name = re.search(r'DISPIMG\("([^"]+)"', (formula.text or "") + raw) if formula is not None else None
        if wps_name is None and (kind != "e" or metadata_number is None):
            return None
        if self.cell_pictures is None:
            self.cell_pictures = {}
            metadata, rich_values = self.read_part("xl/metadata.xml"), self.read_part("xl/richData/rdrichvalue.xml")
            picture_relations = self.read_part("xl/richData/richValueRel.xml")
            wps_pictures = self.read_part("xl/cellimages.xml")
            if metadata is not None and rich_values is not None:
                self._read_rich_values(metadata, rich_values, picture_relations)
            if wps_pictures is not None:
                targets = relationship_targets(self.archive, self.part_names["xl/cellimages.xml"])
                for picture in wps_pictures.iterfind(".//{*}pic"):
                    label, blip = picture.find(".//{*}cNvPr"), picture.find(".//{*}blip")
                    if label is None or blip is None:
                        continue
                    if part := targets.get(blip.get(_RELATION_ID.replace("}id", "}embed"))):
                        self.cell_pictures["ID " + label.get("name", "")] = part, label.get("descr") or ""
        return self.cell_pictures.get(f"ID {wps_name[1]}" if wps_name else metadata_number)

    def _read_rich_values(self, metadata, rich_values, picture_relations):
        """The pictures and data types of Excel 365.

        A cell has the number of an entry in the metadata, this entry the index of a rich value, and that value the
        index of a picture, an error or the text of a data type.
        """
        picture_parts = []
        if picture_relations is not None:
            targets = relationship_targets(self.archive, self.part_names["xl/richdata/richvaluerel.xml"])
            picture_parts = [targets.get(node.get(_RELATION_ID)) for node in picture_relations]
        # The names of the fields differ: errors and pictures of the web have other ones.
        structures = self.read_part("xl/richData/rdrichvaluestructure.xml")
        field_names = {str(index): [field.get("n") for field in structure]
                       for index, structure in enumerate(() if structures is None else structures)}
        values = [dict(zip(field_names.get(node.get("s", "0"), ()),
                           (value.text or "" for value in node.iterfind("{*}v"))))
                  for node in rich_values.iterfind(".//{*}rv")]
        value_indexes = [_parse_count(node.get("i"), -1) for node in metadata.iterfind(
            f"{_MAIN_NS}futureMetadata[@name='XLRICHVALUE']//{{*}}rvb")]
        entries = metadata.iterfind(f"{_MAIN_NS}valueMetadata/{_MAIN_NS}bk/{_MAIN_NS}rc")
        for number, entry in enumerate(entries, 1):
            entry_index = _parse_count(entry.get("v"), -1)
            value_index = value_indexes[entry_index] if 0 <= entry_index < len(value_indexes) else -1
            value = values[value_index] if 0 <= value_index < len(values) else {}
            picture_index = _parse_count(value.get("_rvRel:LocalImageIdentifier"), -1)
            if 0 <= picture_index < len(picture_parts) and picture_parts[picture_index]:
                self.cell_pictures[str(number)] = picture_parts[picture_index], value.get("Text", "")
            elif "WebImageIdentifier" in value:
                description = value.get("Text") or "no description"
                self.cell_pictures[str(number)] = None, f"[Picture not included: {description}]"
            elif value.get("errorType") in _NEWER_ERRORS:
                self.cell_pictures[str(number)] = None, _NEWER_ERRORS[value["errorType"]]
            elif value.get("_DisplayString"):
                self.cell_pictures[str(number)] = None, value["_DisplayString"]

    def _read_shared_texts(self, name):
        """The texts that cells refer to by their index."""
        if name.lower() not in self.part_names:
            return
        try:
            for node in self.iterate_elements(name, (_MAIN_NS + "si",)):
                if (cell_font_length := _measure_cell_font_part(node)) is not None:
                    self.cell_font_lengths[len(self.shared_texts)] = cell_font_length
                if phonetic_guide := _read_phonetic_guide(node):
                    self.phonetic_guides[len(self.shared_texts)] = phonetic_guide
                self.shared_texts.append(_read_rich_text(node))
                node.clear()
                while node.getprevious() is not None:  # the texts before it are done: free their memory
                    del node.getparent()[0]
        except Exception:
            self.notes.append("The texts of this workbook are damaged; some cells may be missing or empty.")

    def show_number(self, raw, number_format, typed):
        """What a number shows; files repeat few of them, so they are kept."""
        key = raw, number_format, typed
        if key not in self.shown_numbers:
            if len(self.shown_numbers) > 100_000:
                self.shown_numbers.clear()
            self.shown_numbers[key] = format_number(raw, number_format, typed, self.date1904)
        return self.shown_numbers[key]

    def read_sheet(self, title, name):
        """Read one worksheet or chart sheet from its part; a broken part gives what stands before the damage."""
        sheet = Sheet(title)
        tags = [_CELL_TAG, _ROW_TAG, *(_MAIN_NS + tag for tag in (
            "col", "mergeCell", "hyperlink", "dataValidation", "filterColumn", "headerFooter", "drawing", "control",
            "oleObject", "scenario")),
            "{http://schemas.microsoft.com/office/spreadsheetml/2009/9/main}sparkline",
            "{http://schemas.microsoft.com/office/spreadsheetml/2009/9/main}dataValidation"]
        shared_formulas, row_node, row, column = {}, None, 0, 0
        include_hidden = self.options.include_hidden
        try:
            for node in self.iterate_elements(name, tags):
                if node.tag == _CELL_TAG:
                    parent = node.getparent()
                    if parent is not row_node:  # the first cell of a row
                        row_node, column = parent, 0
                        row = _parse_count(parent.get("r")) or row + 1
                        if not include_hidden and parent.get("hidden") in {"1", "true"}:
                            sheet.hidden_rows.add(row)
                    place = _parse_cell_reference(node.get("r")) or (row, column + 1)
                    column = place[1]
                    self.cell_tag_count += 1
                    if self.cell_tag_count > MAX_CELL_TAGS:
                        raise UnsupportedSource("This workbook has too many cells. "
                                                "Split it, or delete unused rows and columns.")
                    if len(node):
                        if place[0] <= MAX_ROWS and column <= MAX_COLUMNS:
                            self._read_cell(sheet, node, *place, shared_formulas)
                        node.clear()
                elif node.tag == _ROW_TAG:
                    if not len(node):
                        row = _parse_count(node.get("r")) or row + 1
                        if not include_hidden and node.get("hidden") in {"1", "true"}:
                            sheet.hidden_rows.add(row)
                    node.clear()
                    while node.getprevious() is not None:  # the rows before it are done: free their memory
                        del node.getparent()[0]
                else:
                    self._read_feature(sheet, node)
        except UnsupportedSource:
            raise
        except Exception:
            sheet.damaged = True
        return sheet

    def _read_cell(self, sheet, node, row, column, shared_formulas):
        """Add a cell to the sheet as a reader sees it.

        This runs up to a million times: it is one long function, as each further call would cost time.
        """
        # n: number, s: shared text, inlineStr: own text, str: text result of a formula, b: truth value, d: date,
        # e: error
        kind, style = node.get("t") or "n", node.get("s")
        number_format, is_emphasized = (self.style_formats.get(style or "0") or self.style_formats.get("0")
                                        or ("General", False))
        raw = formula = cell_font_length = phonetic_guide = None
        for child in node:
            if child.tag == _VALUE_TAG:
                raw = child.text or "" if kind == "str" else (child.text or "").strip()
            elif child.tag == _FORMULA_TAG:
                formula = child
            elif child.tag == _INLINE_TEXT_TAG:
                raw, kind = _read_rich_text(child), "inlineStr"
                cell_font_length, phonetic_guide = _measure_cell_font_part(child), _read_phonetic_guide(child)
        if formula is None and not raw:
            return
        self.cell_count += 1
        if self.cell_count > self.options.max_sheet_cells:
            raise UnsupportedSource(f"This workbook has more than {self.options.max_sheet_cells:,} cells. "
                                    "Split it, or delete unused rows and columns.")
        is_hidden = sheet.is_hidden(row, column)
        if formula is not None:
            relative_formula, group = self._read_formula(sheet, formula, row, column, shared_formulas)
            group.is_visible = group.is_visible or not is_hidden

        # The value in its number format
        is_numeric = False
        if raw is None or raw == "" and kind != "str":
            shown = ""
        elif kind == "n":
            shown, is_numeric = self.show_number(raw, number_format, formula is None), True
        elif kind == "s":
            index = _parse_count(raw, -1)
            shown = self.shared_texts[index] if 0 <= index < len(self.shared_texts) else ""
            cell_font_length, phonetic_guide = self.cell_font_lengths.get(index), self.phonetic_guides.get(index)
            if not shown and index not in range(len(self.shared_texts)):
                sheet.damaged = True
        elif kind == "b":
            shown = "TRUE" if raw.strip() in {"1", "true"} else "FALSE"
        elif kind == "d":
            shown, is_numeric = raw.removesuffix("T00:00:00").replace("T", " "), True
        else:
            shown = raw if kind == "inlineStr" else _clean_text(raw)
        if cell_font_length:  # only the beginning has the font of the cell, such as the number of a footnote
            before, after = self.script_marks.get(style, ("", ""))
            if style in self.struck_styles:
                before, after = _STRIKE_START + before, after + _STRIKE_END
            shown = _mark_lines(shown[:cell_font_length], before, after) + shown[cell_font_length:]
        value_text = shown  # before the picture, the phonetic guide or the formula takes its place

        try:
            picture = self._find_cell_picture(kind, node.get("vm"), formula, raw or "")
        except Exception:  # a broken list of pictures costs the pictures only
            picture, sheet.damaged = None, True
        if picture and picture[0] is None:
            shown, picture = _clean_text(picture[1]), None
        elif picture and not is_hidden:
            shown = "[Picture]"
            sheet.cell_pictures.append((*picture, _cell_name((row, column))))
        if kind in {"s", "str", "inlineStr"}:
            shown = format_text(shown, number_format)
            # The same attribute of a row only says that one of its cells shows its guide.
            if phonetic_guide and shown and node.get("ph") in {"1", "true"}:
                shown = f"{shown}({phonetic_guide})"

        # A formula without its result, as programs that never calculate leave it out, or listed below the table
        if formula is not None:
            shows_only_results = self.options.spreadsheet_view == "cached"
            if not raw and kind != "str" and not picture:
                if not is_hidden:
                    sheet.uncalculated_count += 1
                shown = "[cache unavailable]" if shows_only_results else _formula_at(relative_formula, row, column)
            if raw or kind == "str" or shows_only_results:
                group.is_listed = group.is_visible

        if self.options.metadata_mode == "embedded":
            formula_text = None if formula is None else _formula_at(relative_formula, row, column)
            sheet.cell_records.append(_describe_cell(
                _cell_name((row, column)), kind, raw, value_text, number_format, formula, formula_text))
        if style in self.struck_styles and cell_font_length is None:
            shown = _mark_lines(shown)
        if is_hidden:
            if shown.strip():
                sheet.count_hidden(row, column)
                if len(sheet.hidden_cells) < MAX_HIDDEN_CELLS:
                    sheet.hidden_cells[row, column] = Cell(_collapse_spaces(shown), is_numeric, is_emphasized)
            return
        if not shown.strip():
            if value_text.strip() or kind == "n" and raw and float(raw or 0):
                sheet.blanked_count += 1
            return
        self.count_text(shown)
        sheet.cells.setdefault(row, {})[column] = Cell(_collapse_spaces(shown), is_numeric, is_emphasized)

    def _read_formula(self, sheet, node, row, column, shared_formulas):
        """The formula of a cell as seen from there, and the group of all cells with a copy of it."""
        text, kind = _clean_text(node.text or ""), node.get("t")
        if kind == "shared" and not text:
            relative_formula = shared_formulas.get(node.get("si"), "=")
        else:
            text = "=" + self.name_linked_files(_NEWER_FUNCTION_PREFIX_PATTERN.sub("", text)).strip().lstrip("=")
            if kind == "dataTable":  # a what-if table: the cells that take the values of its first row and column
                row_input, column_input = node.get("r1") or "", node.get("r2") or ""
                has_two_inputs = node.get("dt2D") in {"1", "true"}
                if not has_two_inputs:
                    is_row_input = node.get("dtr") in {"1", "true"}
                    row_input, column_input = (row_input, "") if is_row_input else ("", row_input)
                text = f"=TABLE({row_input},{column_input})"
            if kind in {"array", "dataTable"}:
                text = "{" + text + "}"
            relative_formula = _FORMULA_REFERENCE_PATTERN.sub(lambda match: _make_relative(match, row, column), text)
            if kind == "shared":
                shared_formulas[node.get("si")] = relative_formula
            self.count_text(text)
        if relative_formula not in sheet.formulas:
            sheet.formulas[relative_formula] = FormulaGroup(_formula_at(relative_formula, row, column))
        group = sheet.formulas[relative_formula]
        group.cells.append((row, column))
        return relative_formula, group

    def _read_feature(self, sheet, node):
        """Everything of a sheet that is no cell."""
        name = node.tag.rsplit("}", 1)[1]
        if name == "col":
            if node.get("hidden") in {"1", "true"} and not self.options.include_hidden:
                first = _parse_count(node.get("min"), 1)
                last = min(_parse_count(node.get("max"), first), MAX_COLUMNS)
                sheet.hidden_columns.update(range(first, last + 1))
        elif name == "mergeCell":
            if (area := parse_cell_range(node.get("ref"))) is not None and area[:2] != area[2:]:
                sheet.merged.append(area)
        elif name == "hyperlink":
            tip = _clean_text(node.get("tooltip") or "").strip()
            area = parse_cell_range(node.get("ref"))
            sheet.links.append((area, node.get(_RELATION_ID), node.get("location") or "", tip))
        elif name == "filterColumn":
            sheet.is_filtered = True
        elif name == "headerFooter":
            for child in node:
                text = _PAGE_CODE_PATTERN.sub(_replace_page_code, child.text or "")
                if not _PAGE_NUMBER_WORDS_PATTERN.fullmatch(text):
                    label = "Header" if child.tag.endswith("Header") else "Footer"
                    sheet.page_texts.append(f"{label}: {_clean_line(text)}")
        elif name == "drawing":
            sheet.drawings.append(node.get(_RELATION_ID))
        elif name == "control":
            sheet.controls[node.get("shapeId")] = node.get(_RELATION_ID)
        elif name == "oleObject":  # a second one with the same shape is the copy for older versions
            sheet.embedded_objects.setdefault(node.get("shapeId"), _read_embedded_object(node))
        elif name == "sparkline":
            texts = [child.text or "" for child in node]
            sheet.sparklines.append((texts[-1], texts[0]) if len(texts) > 1 else ("", "".join(texts)))
        elif name == "scenario":
            title, user, comment = (_clean_line(node.get(key) or "") for key in ("name", "user", "comment"))
            values = ", ".join(_clean_line(f"{cell.get('r')} = {cell.get('val') or ''}")
                               for cell in node.iterchildren(_MAIN_NS + "inputCells"))
            details = "; ".join(filter(None, (values, comment)))
            sheet.scenarios.append(f"{title}{f' ({user})' if user else ''}: {details}")
        elif name == "dataValidation":
            self._read_validation(sheet, node)

    def _read_validation(self, sheet, node):
        """The choices that cells offer, and the messages that Excel shows beside them or after a wrong value."""
        texts = {child.tag.rsplit("}", 1)[-1]: "".join(child.itertext()).strip() for child in node}
        areas = (node.get("sqref") or texts.get("sqref", "")).split()
        for flag, keys, label in (("showInputMessage", ("promptTitle", "prompt"), ""),
                                  ("showErrorMessage", ("errorTitle", "error"), "on a wrong value: ")):
            message = ": ".join(filter(None, (_clean_line(node.get(key) or "") for key in keys)))
            if message and areas and node.get(flag) in {"1", "true"}:
                sheet.cells_by_message.setdefault(label + message, []).extend(areas)
        if node.get("type") != "list":
            return
        source = self.name_linked_files(_clean_text(texts.get("formula1", "")))
        if not source or not areas or source.endswith("#REF!"):  # the cells of the choices were deleted
            return
        if source.startswith('"'):
            choices = _clean_line(", ".join(part.strip() for part in source.strip('"').split(",")))
        else:
            sheet.choice_ranges.append(source)
            choices = code_span("=" + source)
        sheet.cells_by_choice.setdefault(choices, []).extend(areas)


def _describe_cell(name, kind, raw, text, number_format, formula, formula_text):
    """The metadata of a cell; ``formula`` is its element in the file or None."""
    if formula is not None:
        value = formula_text
    elif kind == "n":
        value = float(raw) if re.search("[.eE]", raw) else _parse_count(raw, raw)
    else:
        value = re.sub("[\1-\6]", "", text)
    record = {"cell": name, "type": "f" if formula is not None else kind, "value": value,
              "number_format": number_format, "xml_value": raw, "xml_type": kind,
              "xml_formula": formula.text if formula is not None else None}
    if formula is not None:
        record["cached_value"] = raw or None
    return record


def _replace_page_code(match):
    """What a code in the header or footer of a page leaves of itself: && an ampersand, a field or section a space."""
    if match[0] == "&&":
        return "&"
    return " " if match[0][1] in "LCRPNDTFAZ" else ""


def _read_embedded_object(node):
    """The entry of ``Sheet.embedded_objects`` for an oleObject element."""
    properties = node.find(_MAIN_NS + "objectPr")
    start = node.find(f"{_MAIN_NS}objectPr/{_MAIN_NS}anchor/{_MAIN_NS}from")
    return (node.get("progId") or "", node.get("dvAspect") == "DVASPECT_ICON", node.get(_RELATION_ID),
            node.get("link") or "", None if properties is None else properties.get(_RELATION_ID),
            None if start is None else _name_drawing_cell(start.findtext("{*}row"), start.findtext("{*}col")))


def code_span(text):
    """Text such as a formula, exactly as it is."""
    text = " ".join(text.split())
    fence = "`" * (1 + max((len(run) for run in re.findall("`+", text)), default=0))
    space = " " if text.startswith("`") or text.endswith("`") else ""
    return fence + space + text + space + fence


def _format_cells(cells):
    """Cells as short ranges: E4:F7, H9."""
    runs_by_column = {}  # column: [first row, last row] of cells below each other
    for row, column in sorted(set(cells), key=lambda cell: (cell[1], cell[0])):
        runs = runs_by_column.setdefault(column, [])
        if runs and runs[-1][1] == row - 1:
            runs[-1][1] = row
        else:
            runs.append([row, row])
    areas, areas_before = [], {}  # an area grows to the right while the next column has the same rows
    for column in sorted(runs_by_column):
        areas_here = {}
        for first, last in runs_by_column[column]:
            area = areas_before.get((first, last))
            if area is not None and area[3] == column - 1:
                area[3] = column
            else:
                area = [first, column, last, column]
                areas.append(area)
            areas_here[first, last] = area
        areas_before = areas_here
    return ", ".join(_cell_name(area[:2]) + ("" if area[:2] == area[2:] else ":" + _cell_name(area[2:]))
                     for area in sorted(areas))


def _format_rules(areas_by_text):
    """{text: ranges} as "B2:B9, D4: text"; some programs repeat the rule for every single cell."""
    output = []
    for text, areas in areas_by_text.items():
        cells = [_parse_cell_reference(area) for area in areas]
        if len(cells) > 1 and all(cells):
            output.append(f"{_format_cells(cells)}: {text}")
        else:
            output.append(f"{_clean_line(', '.join(dict.fromkeys(areas)))}: {text}")
    return output


def _format_cell(text, address=None):
    """The Markdown of a cell; its link goes around the whole text."""
    escaped = table_cell_text(text)
    text = _replace_marks(re.sub("\\\\(?=[\1-\6])", r"\\\\", escaped))  # no tag may stand behind a single backslash
    return _build_link(text, address) if address else text


def _replace_marks(text):
    """A text with HTML tags in place of the marks for raised, lowered and struck out parts."""
    return re.sub("[\1-\6]", lambda match: _TAG_BY_MARK[match[0]], text) if re.search("[\2\4\6]", text) else text


def _build_link(text, address):
    label = re.sub(r"(?<!\\)[\[\]]", r"\\\g<0>", text)
    return f"[{label}](<{safe_link_target(address)}>)"


def _clean_line(text):
    """A text of the file as one line of Markdown."""
    return single_line_text(_clean_text(text))


class _SheetLayout:
    """Splits the cells of a sheet into texts and tables, and writes them as Markdown into ``output``.

    A region is a list of lines: (row, {column: Cell}), only with rows that have a cell.
    """

    def __init__(self, sheet, links, merged_spans, options):
        self.links, self.merged_spans, self.options = links, merged_spans, options
        self.hidden_rows, self.hidden_columns = sorted(sheet.hidden_rows), sorted(sheet.hidden_columns)
        self.merged_rows = sorted({row for (first, _), (last, _) in merged_spans.items()
                                   for row in range(first, last + 1)})
        self.is_sparse, self.empty_cell_count = False, 0
        self.output, self.table_count = [], 0
        self.has_text_above = False  # whether a text stands right above the next table, as its title
        region = [(row, line) for row, line in sorted(sheet.cells.items()) if line]
        self.starts_at_corner = (bool(region) and region[0][0] == 1
                                 and 1 in {column for _, line in region for column in line})
        self.write_region(region)

    def _count_gap(self, first, last, *skipped):
        """How many rows or columns between two others are empty; those in the sorted lists ``skipped`` do not count."""
        return last - first - 1 - sum(bisect_left(numbers, last) - bisect_left(numbers, first + 1)
                                      for numbers in skipped)

    def split_at_empty_rows(self, region):
        """The parts of a region between its empty rows: [(number of empty rows before it, region)]."""
        output = []
        for index, line in enumerate(region):
            gap = 1
            if index:
                row_before, row = region[index - 1][0], line[0]
                gap = self._count_gap(row_before, row, self.hidden_rows)
                if gap and self.merged_rows:
                    gap = max(0, self._count_gap(row_before, row, self.hidden_rows, self.merged_rows))
            if gap:
                output.append((gap, []))
            output[-1][1].append(line)
        return output

    @staticmethod
    def is_text(region):
        """Whether no line has more than one cell."""
        return all(len(line) == 1 for _, line in region)

    @staticmethod
    def has_header(region):
        """Whether the first full line names the columns: texts above numbers, or set off by its look."""
        lines = [line for _, line in region if len(line) > 1]
        if len(lines) < 2 or any(cell.is_numeric for cell in lines[0].values()):
            return False
        if any(cell.is_numeric for line in lines[1:6] for column, cell in line.items() if column in lines[0]):
            return True
        return all(cell.is_emphasized for cell in lines[0].values()) and not all(
            cell.is_emphasized for cell in lines[1].values())

    def continues_table(self, table_columns, gap, region):
        """Whether the table in ``table_columns`` (first and last one) goes on in a region below empty rows."""
        if gap > 2 or table_columns is None or self.is_text(region) or self.has_header(region):
            return False
        table_first, table_last = table_columns
        first, last = self.find_columns(region)
        is_wide_table = table_last - table_first > 3
        return table_first <= first and last <= table_last + is_wide_table  # a remark may stand beside a wide table

    @staticmethod
    def find_columns(region):
        """The first and the last column of a region."""
        return min(min(line) for _, line in region), max(max(line) for _, line in region)

    def write_region(self, region, depth=0):
        """Write the parts of a region from top to bottom, tables side by side from left to right."""
        bands, groups, table_columns = self.split_at_empty_rows(region), [], None
        for index, (gap, band) in enumerate(bands):
            next_band = bands[index + 1] if index + 1 < len(bands) else None
            is_heading_in_table = (
                table_columns and self.is_text(band) and len(band) < 3 and gap < 3
                and min(band[0][1]) == table_columns[0]
                and next_band and self.continues_table(table_columns, *next_band))
            if self.continues_table(table_columns, gap, band) or is_heading_in_table:
                groups[-1] += band
            else:
                groups.append(band)
                table_columns = None if self.is_text(band) else self.find_columns(band)
        for group in groups:
            parts = self.split_side_by_side(group) if depth < 8 else [group]
            for part in parts:
                if len(parts) > 1:
                    self.write_region(part, depth + 1)
                else:
                    self.write_table(part)

    def split_side_by_side(self, region):
        """Cut a region at an empty column when both sides are tables of their own."""
        start = next((index for index, (_, line) in enumerate(region) if len(line) > 1), len(region))
        lines = region[start:]
        if len(lines) < 2:
            return [region]
        columns = sorted({column for _, line in lines for column in line})
        gaps = [pair for pair in zip(columns, columns[1:]) if self._count_gap(*pair, self.hidden_columns)]
        for last_left_column, _ in gaps[:20]:
            left, right = ([(row, part) for row, line in lines
                            if (part := {column: cell for column, cell in line.items()
                                         if (column <= last_left_column) == is_left})]
                           for is_left in (True, False))
            left_table, right_table = ([line for _, line in half if len(line) > 1] for half in (left, right))
            (left_start, first_left_line), (right_start, first_right_line) = left[0], right[0]
            share_no_row = all(left[-1][0] < row or row < left_start for row, _ in right)
            if min(len(left_table), len(right_table)) < 2 and not share_no_row:
                continue
            label_column = min(min(line) for _, line in right)
            labels = [line[label_column] for _, line in right[1:] if label_column in line]
            left_corner, right_corner = (line[min(line)].text for line in (first_left_line, first_right_line))
            if sum(cell.is_numeric for cell in labels) * 2 > len(labels) and left_corner != right_corner:
                continue  # numbers without names of their own belong to the names on the left
            left_names, right_names = ({cell.text for cell in header.values()} for header in (
                left_table[0] if left_table else first_left_line, right_table[0] if right_table else first_right_line))
            have_titles = left_start == right_start and all(
                len(half[0][1]) == 1 and len(half) > 1 and len(half[1][1]) > 1 for half in (left, right))
            if left_names & right_names or have_titles or abs(left_start - right_start) > 1:
                return [region[:start] + left, right]
        return [region]

    def write_table(self, region):
        """One table with the texts right above and below it."""
        columns = sorted({column for _, line in region for column in line})
        if self.is_text(region) and not self._is_list(region, columns):
            self.write_texts(region)
            return
        region = self.join_header_lines(region, columns[0])
        start, end = self._find_table_lines(region, len(columns)) if len(columns) > 1 else (0, len(region))
        self.write_texts(region[:start])
        lines = region[start:end]
        columns = sorted({column for _, line in lines for column in line})
        area, filled_count = len(lines) * len(columns), sum(len(line) for _, line in lines)
        self.empty_cell_count += area - filled_count  # these take room too
        is_too_sparse = area > self.options.max_cells and area > 10 * filled_count
        if is_too_sparse or self.empty_cell_count > self.options.max_sheet_cells:
            self.is_sparse = True
            rows = [[_cell_name((row, column)), _format_cell(cell.text)]
                    for row, line in lines for column, cell in sorted(line.items())]
            self.output.append(pipe_table([["Cell", "Value"]] + rows, escape=None))
        else:
            if not self.has_text_above and (self.table_count or not self.starts_at_corner):
                self.output.append(f"Table starts at cell {_cell_name((lines[0][0], columns[0]))}.\n")
            self.output.append(self.build_grid(lines, columns))
        self.table_count, self.has_text_above = self.table_count + 1, False
        self.write_texts(region[end:])

    @staticmethod
    def _is_list(region, columns):
        """Whether lines of one cell each are a table with one column: short texts, and many of them or with numbers."""
        cells = [cell for _, line in region for cell in line.values()]
        return (len(columns) == 1 < len(region)
                and all(len(cell.text) <= 60 and "\n" not in cell.text for cell in cells)
                and (len(cells) > 4 or any(cell.is_numeric for cell in cells)))

    def _find_table_lines(self, region, column_count):
        """(first line of the table, end of the table): lines with one cell above and below it are texts."""
        start, end = 0, len(region)
        while start < end - 1 and len(region[start][1]) == 1:
            next_line = region[start + 1][1]
            (cell,) = region[start][1].values()
            is_header_with_blank = (start == 0 and column_count == 2 and len(cell.text) <= 30
                                    and any(other.is_numeric for other in next_line.values())
                                    and not self._is_merged_across(region[start]))
            if is_header_with_blank:  # "Name" above "Ani | 12"
                break
            start += 1
        while end > start + 1 and len(region[end - 1][1]) == 1:
            (cell,) = region[end - 1][1].values()
            if len(cell.text) <= 80 and not self._is_merged_across(region[end - 1]):
                break
            end -= 1
        return start, end

    def join_header_lines(self, region, first_column):
        """Join column names that are written over several rows, with the first column named in the last of them."""
        last_index = next((index for index, (_, line) in enumerate(region[:7]) if first_column in line), 0)
        header = [line for _, line in region[:last_index + 1]]
        if last_index == 0 or last_index + 1 == len(region):
            return region
        if any(cell.is_numeric for line in header for cell in line.values()):
            return region
        if not any(cell.is_numeric for cell in region[last_index + 1][1].values()):
            return region
        if max(map(len, header[:-1])) < 2 or not set().union(*header) <= set(header[-1]):
            return region
        if any((row, column) in self.merged_spans or (row, column) in self.links
               for row, line in region[:last_index + 1] for column in line):
            return region
        joined = {column: cell._replace(text="\n".join(line[column].text for line in header if column in line))
                  for column, cell in header[-1].items()}
        return [(region[last_index][0], joined)] + region[last_index + 1:]

    def _is_merged_across(self, line):
        """Whether the only cell of a line is merged with those beside it."""
        row, cells = line
        column = next(iter(cells))
        _, last_column = self.merged_spans.get((row, column), (0, column))
        return last_column > column

    def write_texts(self, region):
        """Each line of each cell as a paragraph."""
        self.has_text_above = self.has_text_above or bool(region)
        for row, line in region:
            for column, cell in line.items():
                address = self.links.get((row, column))
                for text in cell.text.split("\n"):
                    if text.strip():
                        # Only a table needs "|" escaped.
                        markdown = _format_cell(text.strip(), address).replace("\\|", "|")
                        self.output.append(escape_line_start(markdown) + "\n")

    def build_grid(self, lines, columns):
        """A pipe table, or an HTML table when merged cells matter for reading it."""
        rows = [row for row, _ in lines]
        sizes = {}  # (row, column) of a merged cell: (lines, columns) of the table that it covers
        for index, (row, line) in enumerate(lines):
            for column in line:
                last_cell = self.merged_spans.get((row, column))
                if last_cell is not None:
                    last_row, last_column = last_cell
                    height = bisect_left(rows, last_row + 1) - index
                    width = bisect_left(columns, last_column + 1) - bisect_left(columns, column)
                    if height > 1 or 1 < width < len(columns):
                        sizes[row, column] = height, width
        header_count = self.count_header_lines(lines, sizes)
        # A pipe table does for cells that are only tall: the empty ones below them read well.
        if any(width > 1 for _, width in sizes.values()) and len(lines) <= MAX_HTML_ROWS:
            return self.build_html_table(lines, columns, sizes, header_count)
        output = []
        for index, (row, line) in enumerate(lines):
            if index % 5000 == 4999:
                progress.still_working()
            texts = [_format_cell(line[column].text, self.links.get((row, column))) if column in line else ""
                     for column in columns]
            if index < header_count:  # say for every column what a merged header stands over
                for column_index, column in enumerate(columns):
                    _, width = sizes.get((row, column), (1, 1))
                    texts[column_index + 1:column_index + width] = [texts[column_index]] * (width - 1)
            output.append(texts)
        return pipe_table(output, escape=None)

    @staticmethod
    def count_header_lines(lines, sizes):
        """How many lines at the top name the columns."""
        count, index = 1, 0
        while index < min(count, 6):
            row, line = lines[index]
            for column in line:
                height, width = sizes.get((row, column), (1, 1))
                end = index + height
                if width > 1 and end < len(lines) and not any(cell.is_numeric for cell in lines[end][1].values()):
                    end += 1  # the names below a merged header
                count = max(count, end)
            index += 1
        return count if count < len(lines) else 1

    def build_html_table(self, lines, columns, sizes, header_count):
        """An HTML table; a cell that a merged one covers is left out."""
        covered, output = set(), []
        for index, (row, line) in enumerate(lines):
            cells = []
            tag = "th" if index < header_count else "td"
            for column_index, column in enumerate(columns):
                if (index, column_index) in covered:
                    continue
                height, width = sizes.get((row, column), (1, 1))
                covered.update((index + down, column_index + right) for down in range(height) for right in range(width))
                attributes = f' colspan="{width}"' if width > 1 else ""
                attributes += f' rowspan="{height}"' if height > 1 else ""
                text = ""
                if column in line:
                    text = _replace_marks(html.escape(line[column].text, quote=False).replace("\n", "<br/>"))
                    address = self.links.get((row, column))
                    text = f'<a href="{html.escape(address)}">{text}</a>' if address else text
                cells.append(f"<{tag}{attributes}>{text}</{tag}>")
            output.append(f"<tr>{''.join(cells)}</tr>\n")
        return "<table>" + "".join(output) + "</table>\n"


def _uncover_merged_cells(sheet):
    """A merged cell shows its text while a part of it is visible: move it out of the hidden rows and columns."""
    for index, (top, left, bottom, right) in enumerate(sheet.merged):
        cell = sheet.hidden_cells.get((top, left))
        if cell is None:
            continue
        rows, columns = range(top, min(bottom, top + 1000) + 1), range(left, right + 1)
        row = next((row for row in rows if row not in sheet.hidden_rows), None)
        column = next((column for column in columns if column not in sheet.hidden_columns), None)
        if row and column and column not in sheet.cells.get(row, ()):
            sheet.cells[row] = dict(sorted({**sheet.cells.get(row, {}), column: cell}.items()))
            sheet.merged[index] = row, column, bottom, right


def _find_merged_spans(book, sheet):
    """{first cell: last cell} of the merged ranges that show a text; texts below others stay visible."""
    spans, covered = {}, set()
    if not sheet.cells:
        return spans
    last_filled_row = max(sheet.cells)
    last_filled_column = max((max(line) for line in sheet.cells.values() if line), default=0)
    for top, left, bottom, right in sheet.merged:
        bottom, right = min(bottom, last_filled_row), min(right, last_filled_column)
        if left not in sheet.cells.get(top, ()) or bottom < top or right < left:
            continue
        book.cell_checks += (bottom - top + 1) * (right - left + 1)
        if book.cell_checks > MAX_CELL_CHECKS:
            break
        area = {(row, column) for row in range(top, bottom + 1) for column in range(left, right + 1)}
        if len(area) < 2 or area & covered:
            continue
        filled_count = sum(column in sheet.cells.get(row, ()) for row, column in area)
        if filled_count == 1:
            covered |= area
            spans[top, left] = bottom, right
    return spans


def _collect_links(book, sheet, targets):
    """({cell: address} for links a viewer may open, lines about the other links and about screen tips)."""
    links, notes, cells_by_tip = {}, [], {}
    cell_count = sum(map(len, sheet.cells.values()))
    for area, relation, location, tip in sheet.links:
        if area is None:
            continue
        target = _clean_text(targets.get(relation, ""))
        address = target + ("#" + location if target and location else "")
        top, left, bottom, right = area
        if (top, left) == (bottom, right):
            cells = [(top, left)] if left in sheet.cells.get(top, ()) else []
        else:
            book.cell_checks += cell_count
            if book.cell_checks > MAX_CELL_CHECKS:
                break
            cells = [(row, column) for row, line in sheet.cells.items() if top <= row <= bottom
                     for column in line if left <= column <= right]
        if sheet.is_hidden(top, left) and not cells:
            continue
        if cells and address and safe_link_target(address):
            links.update(dict.fromkeys(cells, address))
        elif address or location:
            notes.append(_format_link_note(_cell_name((top, left)), address or location))
        tip = _remove_folders(tip)
        if tip and tip not in (_remove_folders(address), location):
            cells_by_tip.setdefault(tip, []).extend(cells or [(top, left)])
    for group in sheet.formulas.values():
        match = re.match(r'=HYPERLINK\("([^"]+)"\s*[,)]', group.text) if group.is_visible else None
        if match and safe_link_target(match[1]):
            links.update(((row, column), match[1]) for row, column in group.cells if column in sheet.cells.get(row, ()))
    notes += [f"{_format_cells(cells)} (screen tip): {_clean_line(tip)}" for tip, cells in cells_by_tip.items()]
    return links, notes


def _remove_folders(address):
    """An address; of a file on a computer only its name, as the folders and the server name their owner."""
    readable = unquote(address).rstrip("\\/")
    name = description_without_path(readable)
    return address if name == readable else name


def _format_link_note(place, address):
    text = _clean_line(_remove_folders(address))
    return (f"{place}: " if place else "") + (_build_link(text, address) if safe_link_target(address) else text)


def _collect_comments(book, relations, sheet):
    """Notes and discussions as "A4 (Rina): text"."""
    comments, discussed_cells = [], set()  # comments: (cell, author, text)
    for kind, _, target, _ in relations:
        if kind == "threadedComment":
            for node in book.read_children(target):
                place = _parse_cell_reference(node.get("ref"))
                text = " ".join(child.text or "" for child in node if child.tag.endswith("}text"))
                if place and text.strip():
                    discussed_cells.add(place)
                    comments.append((place, book.people.get(node.get("personId"), ""), text))
    for kind, _, target, _ in relations:
        root = book.read_part(target) if kind == "comments" else None
        if root is None:
            continue
        authors = [author.text or "" for author in root.iter(_MAIN_NS + "author")]
        for node in root.iter(_MAIN_NS + "comment"):
            place, author_index = _parse_cell_reference(node.get("ref")), _parse_count(node.get("authorId"))
            text = "".join(part.text or "" for part in node.iter(_MAIN_NS + "t")).strip()
            author = authors[author_index] if author_index < len(authors) else ""
            if place and text and place not in discussed_cells:  # a discussion has a copy of itself here
                text = text.removeprefix(author + ":") if author else text
                comments.append((place, "" if author == "None" else author, text))
    comments.sort(key=lambda comment: comment[0])
    for place, _, _ in comments:
        if sheet.is_hidden(*place):
            sheet.count_hidden(*place)
    return [f"{_cell_name(place)}{f' ({_clean_line(author)})' if author.strip() else ''}: {_clean_line(text)}"
            for place, author, text in comments if not sheet.is_hidden(*place) and text.strip()]


def _build_chart_section(book, part, location, texts, visible_sheets):
    """The line that names a chart, and its numbers when no visible sheet shows them."""
    if part not in book.chart_cache:  # a small file can show one chart in thousands of places
        book.chart_cache[part] = _read_chart(book, part, visible_sheets)
    labels, ranges, table = book.chart_cache[part]
    section = _format_chart_line(location, "; ".join(filter(None, (texts, labels))), ranges) + table
    book.count_text(section)
    return section


def _read_chart(book, part, visible_sheets):
    """(labels from other cells, ranges, table of its numbers if no visible sheet shows them) of a chart."""
    from .office_charts import chart_rows, modern_chart_rows
    labels, ranges, table = "", [], ""
    try:
        root = etree.fromstring(book.archive.read(book.part_names[part.lower()]),
                                etree.XMLParser(resolve_entities=False, no_network=True))
        ranges = _find_chart_ranges(book, root)
        if UNKNOWN_CHART_RANGE in ranges:  # a chart of an old workbook: keep only series with known numbers
            for series in list(root.iter("{*}ser")):
                if not (series.findtext("{*}val//{*}f") or "").startswith(STORED_CHART_VALUES_PREFIX):
                    series.getparent().remove(series)
            has_stored_values = any(cells.startswith(STORED_CHART_VALUES_PREFIX) for cells in ranges)
            is_shown_in_sheet = not has_stored_values
            ranges = [cells for cells in ranges
                      if cells != UNKNOWN_CHART_RANGE and not cells.startswith(STORED_CHART_VALUES_PREFIX)]
        else:
            is_shown_in_sheet = bool(ranges) and all(
                cells.rpartition("!")[0].strip("'").replace("''", "'") in visible_sheets for cells in ranges
            ) and not _has_typed_numbers(root)
        if not is_shown_in_sheet:
            rows = chart_rows(root)[1] or modern_chart_rows(root)
            if len(rows) > MAX_CHART_ROWS or rows and len(rows[0]) > MAX_CHART_COLUMNS:
                book.notes.append(f"Only the first {MAX_CHART_ROWS:,} rows and {MAX_CHART_COLUMNS} columns of the "
                                  "numbers of a chart are in the result.")
                rows = [row[:MAX_CHART_COLUMNS] for row in rows[:MAX_CHART_ROWS]]
            table_text = "\n".join(str(value) for row in rows for value in row)
            label_nodes = islice(root.iterfind(".//{*}dlblRangeCache/{*}pt/{*}v"), MAX_CHART_ROWS)
            label_texts = dict.fromkeys(label.text or "" for label in label_nodes)
            labels = "; ".join(text for text in label_texts if text not in table_text)  # the others stand in the table
            if rows:
                table = "\n" + pipe_table([[str(value) for value in row] for row in rows])
    except Exception:  # a broken chart costs its numbers only
        pass
    return labels, ranges, table


def _find_chart_ranges(book, root):
    """The ranges that a chart takes its values, categories and labels from, each once."""
    ranges = []
    for node in root.iter("{*}f"):
        parent = node.getparent()
        is_label_range = parent.tag.endswith("}datalabelsRange")
        if is_label_range or parent.getparent().tag.rsplit("}", 1)[-1] in {
                "val", "yVal", "cat", "xVal", "bubbleSize", "data"}:
            text = node.text or ""
            if text.startswith("_xlchart."):  # a hidden name that stands for the range
                text = book.defined_names.get(text) or ""
            ranges.append(book.name_linked_files(_clean_text(text)))
    return list(dict.fromkeys(ranges))


def _has_typed_numbers(root):
    """Whether numbers or texts were typed into the chart itself; these have no range."""
    return any(root.find(f".//{{*}}{part}/{{*}}{kind}/{{*}}pt") is not None
               for part in ("val", "yVal", "cat", "xVal") for kind in ("numLit", "strLit"))


def _format_chart_line(location, texts, ranges):
    line = ("Chart" + (f" anchored at {location}" if location else "")) + (f": {_clean_line(texts)}" if texts else "")
    line += f" (data: {', '.join(map(code_span, ranges[:20]))})" if ranges else ""
    return line + "\n"


def _read_vml_shapes(data):
    """The shapes of a VML drawing, which older versions of Excel read."""
    data = re.sub(rb"<br\s*>(?!\s*</br)", b"<br/>\n", data or b"<none/>")  # Excel does not close it
    root = etree.fromstring(data, etree.XMLParser(recover=True, resolve_entities=False, no_network=True))
    return [] if root is None else list(root.iter("{urn:schemas-microsoft-com:vml}shape"))


def _vml_shape_number(shape):
    """The number of a shape, by which the sheet refers to it: 1025 for the id _x0000_s1025."""
    return (shape.get("{urn:schemas-microsoft-com:office:office}spid") or shape.get("id") or "").rpartition("s")[2]


def _describe_choice(sheet, source, chosen, items=()):
    """What a drop-down or a list box on the sheet offers, and what is chosen: the number of a line, or 0.

    The choices are ``items`` or stand in the cells of the range ``source``.
    """
    offered = ", ".join(items) or source
    if not offered:
        return ""
    if 0 < chosen <= len(items):
        text = items[chosen - 1]
    else:
        row = column = 0
        if area := parse_cell_range(source):
            first_row, first_column, last_row, _ = area
            if chosen <= last_row - first_row + 1:
                row, column = first_row + chosen - 1, first_column
        cell = sheet.cells.get(row, {}).get(column) or sheet.hidden_cells.get((row, column))
        text = cell.text if cell else f"number {chosen}"
    return f"Choices: {offered}" + (f" (chosen: {text})" if chosen else "")


def _read_vml_controls(book, sheet, relations):
    """[(cell, text)] of form controls that only the drawing for old versions has.

    Excel 2007 and XlsxWriter write them like this.
    """
    controls = []
    for kind, _, target, external in relations:
        name = book.part_names.get(target.lower()) if kind == "vmlDrawing" and not external else None
        if name is None:
            continue
        try:
            data = book.archive.read(name)
            has_only_comments = data.count(b"ObjectType=") == data.count(b'ObjectType="Note"')
            if has_only_comments:  # as most of these drawings
                continue
            for shape in _read_vml_shapes(data):
                control = shape.find("{urn:schemas-microsoft-com:office:excel}ClientData")
                control_kind = None if control is None else control.get("ObjectType")
                if control_kind not in {"Button", "Checkbox", "Dialog", "Drop", "Edit", "GBox", "Label", "List",
                                        "Radio"}:
                    continue
                if _vml_shape_number(shape) in sheet.controls:
                    continue
                state = ""
                if control_kind in {"Checkbox", "Radio"}:
                    check_state = {"1": "Checked", "2": "Mixed"}.get(control.findtext("{*}Checked"))
                    state = _MARK_BY_CHECK_STATE.get(check_state, _UNCHECKED_MARK)
                elif control_kind in {"Drop", "List"}:
                    source = book.name_linked_files(control.findtext("{*}FmlaRange") or "")
                    state = _describe_choice(sheet, source, _parse_count(control.findtext("{*}Sel")))
                text = " ".join("".join(line.itertext())
                                for box in shape.iter("{urn:schemas-microsoft-com:vml}textbox") for line in box)
                if (state + text).strip():
                    # The anchor: first column, offset there, first row, offset there, the same of the last cell.
                    anchor = re.findall(r"\d+", control.findtext("{*}Anchor") or "")
                    place = (_parse_count(anchor[2]), _parse_count(anchor[0])) if len(anchor) > 2 else (0, 0)
                    controls.append((place, state + text))
        except Exception:
            sheet.damaged = True
    return [(_name_drawing_cell(str(row), str(column)), text) for (row, column), text in sorted(controls)]


def _collect_objects(book, sheet, relations, images, visible_sheets):
    """Text boxes, charts and pictures of a sheet: (lines with texts, sections, lines with the links of shapes)."""
    part_by_id = {name: target for _, name, target, external in relations if not external}
    control_states = _read_control_states(book, sheet, part_by_id)
    texts, sections, links, equations = [], [], [], {}
    for relation in dict.fromkeys(sheet.drawings):
        name = book.part_names.get(part_by_id.get(relation, "").lower())
        try:
            found = drawing_objects(book.archive, name, control_states, equations, book.count_text) if name else []
        except UnsupportedSource:
            raise
        except Exception:
            sheet.damaged = True
            continue
        for part, location, text, data in found:  # see drawing_objects for what these four mean
            location = "" if location.startswith("absolute") else location
            if data == "damaged" and part is None:
                sheet.damaged = True
            elif data == "link" and part is None:
                links.append(_format_link_note(location, _clean_text(text)))
            elif part is None:
                text = _clean_line(text)
                for token in re.findall("HDMMATH[0-9A-F]{32}", text):
                    text = text.replace(token, equations.get(token, ""))
                texts.append((f"{location}: " if location else "") + text)
            elif data is None:
                sections.append(_build_chart_section(book, part, location, _clean_text(text), visible_sheets))
            elif isinstance(data, str):
                sections.append(_describe_missing_picture(book, location, text, data))
            else:
                label = " — ".join(filter(None, (sheet.title, location)))
                heading = f"Image{' anchored at ' + location if location else ''}"
                sections.append(_build_picture_section(images, part, data, heading, label, text))
    texts += [f"{location}: {_clean_line(text)}" for location, text in _read_vml_controls(book, sheet, relations)]
    sections += _collect_cell_pictures(book, sheet, images)
    return texts, sections, links


def _read_control_states(book, sheet, part_by_id):
    """{shape id: the mark of a check box or option button, or what a list offers}."""
    states = {}
    for shape, relation in sheet.controls.items():
        root = book.read_part(part_by_id.get(relation, ""))
        if root is None:
            continue
        if root.get("objectType") in {"CheckBox", "Radio"}:
            states[shape] = _MARK_BY_CHECK_STATE.get(root.get("checked"), _UNCHECKED_MARK)
        elif root.get("objectType") in {"Drop", "List"}:
            items = [item.get("val") or "" for item in root.iterfind("{*}itemLst/{*}item")]
            source = book.name_linked_files(root.get("fmlaRange") or "")
            states[shape] = _describe_choice(sheet, source, _parse_count(root.get("sel")), items)
    return states


def _describe_missing_picture(book, location, text, address):
    """The line for a picture that is not in the file: a link if it is on the web, else its description."""
    from .html_converter import REMOTE_PICTURE_WARNING, url_scheme
    description = description_without_path(" ".join(_clean_text(text or "").split()))
    if url_scheme(address) in {"http", "https"}:
        shown = _build_link(_clean_line(f"Picture: {description}" if description else "Picture"), address)
        book.notes.append(REMOTE_PICTURE_WARNING)
    else:
        shown = _clean_line(f"[Picture not included: {description or 'no description'}]")
    return f"Image{' anchored at ' + location if location else ''}: {shown}\n"


def _build_picture_section(images, part, data, heading, label, description):
    """A picture of the package below its heading."""
    from ..embedded_media.converter import MIME_TYPES
    mime_type = MIME_TYPES.get(Path(part).suffix.lower(), "application/octet-stream")
    if description:
        label += f": {description_without_path(description)}"
    return f"{heading}:\n\n" + images.add(data, mime_type, label) + "\n"


def _collect_cell_pictures(book, sheet, images):
    sections, data_by_part = [], {}
    for part, description, location in sheet.cell_pictures:
        try:
            if part not in data_by_part:  # one picture may stand in thousands of cells
                data_by_part[part] = book.archive.read(book.part_names[part.lower()])
        except Exception:
            sheet.damaged = True
            continue
        sections.append(_build_picture_section(
            images, part, data_by_part[part], f"Image in {location}", f"{sheet.title} — {location}", description))
    return sections


def _convert_embedded_objects(book, sheet, relations, images, embedded_files):
    """The files inside a sheet, converted where they stand, or their preview pictures."""
    from ..embedded_media.converter import MIME_TYPES
    from .embedded_files import linked_file_name
    if not sheet.embedded_objects:
        return []
    part_by_id = {name: target for _, name, target, external in relations if not external}
    linked_file_by_id = {name: target for _, name, target, external in relations if external}

    def read(part):
        try:
            return book.archive.read(book.part_names[part.lower()]) if part and part.lower() in book.part_names else b""
        except Exception:
            sheet.damaged = True
            return b""

    vml_shapes = {}  # shape id: (cell, part of the preview), as old Excel versions wrote them
    for drawing in part_by_id.values():
        if drawing.endswith(".vml"):
            picture_by_id = {name: target for _, name, target, external in book.read_relations(drawing) if not external}
            for shape in _read_vml_shapes(read(drawing)):
                image = shape.find("{urn:schemas-microsoft-com:vml}imagedata")
                relation = "" if image is None else image.get("{urn:schemas-microsoft-com:office:office}relid", "")
                anchor = re.findall(r"\d+", shape.findtext(".//{urn:schemas-microsoft-com:office:excel}Anchor") or "")
                cell = _name_drawing_cell(anchor[2], anchor[0]) if len(anchor) > 2 else ""
                vml_shapes[(shape.get("id") or "").rpartition("s")[2]] = cell, picture_by_id.get(relation, "")
    sections = []
    for shape, (program, is_icon, relation, link, preview_id, location) in sheet.embedded_objects.items():
        vml_location, vml_preview = vml_shapes.get(shape, ("", ""))
        location = location or vml_location
        preview_part = part_by_id.get(preview_id, vml_preview)
        link = linked_file_by_id.get(relation) or link
        where = f" anchored at {location}" if location else ""
        preview = read(preview_part)
        found = None if link else embedded_files.add(read(part_by_id.get(relation)), program, is_icon)
        label, token, was_converted = found or ("", "", False)
        if token:  # the content of the file will take its place
            sections.append(f"*{label[:-1]}{where}:*\n\n{token}\n")
        elif found or link:
            # "[1]!Item" has a number in the list of linked files
            link = book.linked_files.get(link[1:].partition("]")[0], link)
            title = label[1:-1] if found else f"Linked file: {linked_file_name(link)}"
            sections.append(f"[{_clean_line(title)}]{where}\n")
        else:
            sections.append(f"Object{where}: {_clean_line(program or 'unknown')}\n")
        if preview and (found is None or "Chart" in program or not (was_converted or is_icon)):
            suffix = Path(preview_part).suffix.lower()
            mime_type = MIME_TYPES.get(suffix, "image/x-" + suffix[1:])
            sections.append(images.add(preview, mime_type, f"{sheet.title} — {location or 'object'}") + "\n")
        elif preview:
            embedded_files.replace_picture(preview)
    return sections


def _collect_descriptions(book, relations):
    """(descriptions of tables, titles of slicers)."""
    tables, slicers = [], []
    for kind, _, target, _ in relations:
        if kind == "table" and (root := book.read_part(target)) is not None:
            for node in root.iter("{http://schemas.microsoft.com/office/spreadsheetml/2009/9/main}table"):
                texts = (_clean_line(node.get(key) or "") for key in ("altText", "altTextSummary"))
                if description := ": ".join(filter(None, texts)):
                    tables.append(f"{_clean_line(root.get('ref') or '')}: {description}")
        elif kind == "slicer":
            slicers += filter(None, (_clean_line(node.get("caption") or "") for node in book.read_children(target)))
    return tables, slicers


def _convert_worksheet(book, sheet, relations, images, visible_sheets, warnings, embedded_files):
    """The Markdown sections of a worksheet, without its heading."""
    targets = {name: target for _, name, target, external in relations if external}
    _uncover_merged_cells(sheet)
    links, link_notes = _collect_links(book, sheet, targets)
    layout = _SheetLayout(sheet, links, _find_merged_spans(book, sheet), book.options)
    box_texts, objects, shape_links = _collect_objects(book, sheet, relations, images, visible_sheets)
    objects += _convert_embedded_objects(book, sheet, relations, images, embedded_files)
    formulas = [f"{_format_cells(group.cells)}: {code_span(group.text)}"
                for group in sheet.formulas.values() if group.is_listed]
    sparklines = [f"{_clean_line(place)}: {code_span(data)}" for place, data in sheet.sparklines]
    table_descriptions, slicers = _collect_descriptions(book, relations)
    sections = layout.output
    notes = titled_bullet_lists((
        ("Formulas", formulas), ("Links", link_notes + shape_links),
        ("Comments", _collect_comments(book, relations, sheet)), ("Choices", _format_rules(sheet.cells_by_choice)),
        ("Input messages", _format_rules(sheet.cells_by_message)), ("Scenarios", sheet.scenarios),
        ("Table descriptions", table_descriptions), ("Slicers", slicers), ("Sparklines", sparklines),
        ("Text boxes", box_texts), ("Header and footer", list(dict.fromkeys(sheet.page_texts)))))
    if notes:
        sections.append(notes + "\n")
    sections += objects
    if layout.is_sparse:
        warnings.append(f"Worksheet {sheet.title} is sparse over a large range; "
                        "its cells are listed instead of a grid.")
    if sheet.skipped_rows or sheet.skipped_columns:
        counts = [f"{count} {name}{'s' if count > 1 else ''}" for count, name in (
            (sheet.skipped_rows, "row"), (len(sheet.skipped_columns), "column")) if count]
        warnings.append(f"Hidden rows or columns skipped in worksheet: {sheet.title} ({', '.join(counts)}"
                        + ("; a filter is on)" if sheet.is_filtered else ")"))
    if sheet.blanked_count:
        warnings.append(f"{sheet.blanked_count} cell(s) show nothing because of their number format; "
                        f"their values were left out: {sheet.title}")
    return sections


def _convert_chart_sheet(book, sheet, relations, images, visible_sheets):
    """The Markdown sections of a sheet that is one chart, without its heading."""
    box_texts, objects, shape_links = _collect_objects(book, sheet, relations, images, visible_sheets)
    sections = [re.sub("^Chart(?: anchored at A1)?", "Chart sheet", text) for text in objects] or ["Chart sheet\n"]
    notes = titled_bullet_lists((("Links", shape_links), ("Text boxes", box_texts),
                                 ("Header and footer", list(dict.fromkeys(sheet.page_texts)))))
    if notes:
        sections.append(notes + "\n")
    return sections


def _list_used_names(book, formulas):
    """Names and tables that the formulas mention, with what they stand for."""
    words = Counter(word for text in formulas for word in re.findall(r"[^\W\d][\w.]*", re.sub(r'"[^"]*"', "", text)))
    return [f"{_clean_line(name)}: {code_span('=' + book.name_linked_files(target))}"
            for name, target in book.defined_names.items() if name in words and target]


def _build_cell_metadata(title, sheet):
    """The details of every cell as a JSON block."""
    merged_ranges = [f"{_cell_name(area[:2])}:{_cell_name(area[2:])}" for area in sheet.merged]
    details = {"sheet": title, "merged_ranges": merged_ranges, "cells": sheet.cell_records}
    return metadata_section(f"Cell metadata — {title}",
                            code_fence(json.dumps(details, ensure_ascii=False, indent=2), "json"), "spreadsheet-cells")


def _choose_sheets(book, options):
    """([(title, kind, part)] of the sheets to convert, titles of the hidden ones that are skipped)."""
    missing = set(options.sheets) - {title for title, *_ in book.sheets}
    if missing:
        raise ValueError("Requested worksheet is missing: " + ", ".join(sorted(missing)))
    wanted, hidden = [], []
    for title, state, kind, part in book.sheets:
        if options.sheets and title not in options.sheets:
            continue
        if state == "visible" or options.include_hidden or title in options.sheets:
            wanted.append((title, kind, part))
        else:
            hidden.append(title)
    return wanted, hidden


def workbook_to_markdown(source, options):
    """Convert an .xlsx file."""
    from ..embedded_media.placement import ImageCollector
    from .embedded_files import EmbeddedFiles
    embedded_files, images = EmbeddedFiles(options), ImageCollector()
    warnings, sections, damaged, formulas = [], [], [], []
    with ZipFile(source) as archive:
        book = Workbook(archive, options)
        wanted, hidden = _choose_sheets(book, options)
        visible_sheets = {title for title, *_ in wanted}
        uncalculated_count, read_parts, has_content = 0, set(), False
        for index, (title, kind, part) in enumerate(wanted):
            title = _clean_text(title).strip() or f"Sheet {index + 1}"
            relations = book.read_relations(part)
            if part.lower() not in book.part_names or part in read_parts:
                damaged.append(title)
                continue
            read_parts.add(part)
            sheet = book.read_sheet(title, part)
            if kind == "chartsheet":
                content = _convert_chart_sheet(book, sheet, relations, images, visible_sheets)
            else:
                content = _convert_worksheet(book, sheet, relations, images, visible_sheets, warnings, embedded_files)
            has_content = has_content or bool(content)
            formulas += [group.text for group in sheet.formulas.values() if group.is_visible] + sheet.choice_ranges
            uncalculated_count += sheet.uncalculated_count
            if sheet.damaged:
                damaged.append(title)
            if content or not _DEFAULT_SHEET_NAME_PATTERN.fullmatch(title):
                sections += ["## " + single_line_text(title) + "\n", *content]
            if options.metadata_mode == "embedded":
                sections.append(_build_cell_metadata(title, sheet))
            book.progress = index + 1, len(wanted)
            progress.report(*book.progress)
        used_names = titled_bullet_lists((("Names in formulas", _list_used_names(book, formulas)),))
    if used_names:
        sections.append(used_names + "\n")
    if not has_content and (damaged or any("damaged" in note for note in book.notes)):
        raise UnsupportedSource(DAMAGED_MESSAGE)  # an empty result would look like an empty workbook
    if hidden:
        warnings.insert(0, "Hidden worksheet skipped: " + ", ".join(hidden))
    if damaged:
        warnings.append("Parts of this workbook are damaged and were left out; check the worksheets: "
                        + ", ".join(damaged))
    if uncalculated_count:
        warnings.append(f"{uncalculated_count} formula(s) have no stored result, so the formula is shown. "
                        "Open and save the workbook in Excel to get the values.")
    if not sections:
        warnings.append("The source file has no text.")
    if embedded_files.files:
        sections.append(embedded_files.file_list())
    return ConversionResult(source, "xlsx", embedded_files.place("\n".join(sections)),
                            tuple(dict.fromkeys(book.notes + warnings + embedded_files.warnings)),
                            inline_images=tuple(images.images), replaced_images=frozenset(embedded_files.replaced))
