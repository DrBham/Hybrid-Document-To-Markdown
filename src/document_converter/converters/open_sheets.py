"""Rewrite OpenDocument spreadsheets (.ods) as a plain .xlsx, which the .xlsx path then reads."""
from datetime import datetime, timedelta
from io import BytesIO
from math import isfinite
import posixpath
import re
from urllib.parse import unquote
from zipfile import ZipFile

from lxml import etree

from ..core import progress
from ..core.models import UnsupportedSource
from .excel_formulas import Unreadable, sheet_prefix
from .legacy_excel import _CONTROL, HIDDEN, LOWERED, MAX_COLUMNS, MAX_ROWS, RAISED, STRUCK, Book, Sheet, _write, rich_text
from .office_package import DAMAGED
from .open_text import _short, Package, Styles, kind, mended, parse, q, whole, words

MAX_NESTING = 200  # elements inside each other in a cell
MAX_HIDDEN_ROWS = 10_000  # empty ones after the data say no more than one of them
_LOOK = re.compile("([\x10-\x1b])")
_STYLES = {"office:font-face-decls", "office:styles", "office:automatic-styles"}
_PAGE_FIELDS = ("text:sheet-name", "text:page-number", "text:page-count", "text:date", "text:time", "text:file-name")
_TOKEN = re.compile(r'"(?:[^"]|"")*"|(?P<sheet>\$?(?:\'(?:[^\']|\'\')*\'|\w+)\.)?\$\$(?P<named>[\w.]+)|\[((?:\'(?:[^\']|\'\')*\'|[^\]\'])*)\]|(\{)|(\})|([A-Za-z_][\w.]*)(?=\s*\()|([;~!|])|[^"\'$\[{};~!|A-Za-z_]+|[\w.]+|.', re.S)
_CELL = re.compile(r"(?:(\$?'(?:[^']|'')*'|\$?[^.'\[\]]+)?\.)(\$?[A-Z]{1,3}\$?\d{1,7}|\$?[A-Z]{1,3}|\$?\d{1,7}|#REF!)", re.I)
_BOOK = re.compile(r"'((?:[^']|'')*)'#")
_DURATION = re.compile(r"(-?)P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+(?:[.,]\d+)?)S)?)?")
# OpenFormula names of functions that Excel calls something else.
_RENAMED = {"ERRORTYPE": "ERROR.TYPE", "LEGACY.CHIDIST": "CHIDIST", "LEGACY.CHIINV": "CHIINV", "LEGACY.CHITEST": "CHITEST",
            "LEGACY.FDIST": "FDIST", "LEGACY.FINV": "FINV", "LEGACY.NORMSDIST": "NORMSDIST", "LEGACY.NORMSINV": "NORMSINV",
            "LEGACY.TDIST": "TDIST", "FORMULA": "FORMULATEXT"}
_UNKNOWN = ("COM.SUN.STAR.", "ORG.OPENOFFICE.", "ORG.LIBREOFFICE.", "MULTIPLE.OPERATIONS")


def excel_formula(text):
    """A formula in Excel's syntax, without its "="; Unreadable when it has no exact form there."""
    space, _, rest = text.partition(":") if re.match(r"\w+:=", text) else ("", "", text)
    rest = rest.removeprefix("=").strip()
    if len(rest) > 8192 or not rest:
        raise Unreadable
    if space == "msoxl":
        return rest
    if space not in {"of", "oooc", ""}:
        raise Unreadable
    output, depth = [], 0
    for match in _TOKEN.finditer(rest):
        token, place, opened, closed, name, sign = match[0], match[3], match[4], match[5], match[6], match[7]
        if match["named"]:
            token = _reference(match["sheet"] + "A1")[:-2] + match["named"] if match["sheet"] else match["named"]
        elif place is not None:
            token = _reference(place)
        elif opened or closed:
            depth += 1 if opened else -1
        elif name:
            upper = name.upper()
            if upper.startswith(_UNKNOWN):
                raise Unreadable
            token = _RENAMED.get(upper, name.removeprefix("COM.MICROSOFT."))
        elif sign == ";":
            token = ","
        elif sign == "|":
            token = ";" if depth else "|"
        elif sign == "~":
            token = ","
        elif sign == "!" and space:
            token = " "
        elif not token.startswith('"') and ("'" in token or "$$" in token):  # a name of another file
            raise Unreadable
        output.append(token)
    return "".join(output)


def _reference(text):
    """"$'Sheet 1'.A1:.B2" as Excel writes it."""
    book = _BOOK.match(text)
    text = text[book.end():] if book else text
    first = _CELL.match(text)
    if first is None:
        if text in {"#REF!", ".#REF!"}:
            return "#REF!"
        raise Unreadable
    sheets, cells, rest = [first[1]], [first[2]], text[first.end():]
    if rest:
        second = _CELL.fullmatch(rest, 1) if rest[0] == ":" else None
        if second is None:
            raise Unreadable
        sheets.append(second[1])
        cells.append(second[2])
    if "#REF!" in cells:
        return "#REF!"
    names = [name.lstrip("$") for name in sheets if name]
    names = [name[1:-1].replace("''", "'") if name.startswith("'") else name for name in names]
    if any("#" in name or name == "" for name in names):  # another file, or a sheet that was deleted
        raise Unreadable
    if book and not names:
        raise Unreadable
    book = posixpath.basename(unquote(book[1].replace("''", "'"))) if book else ""
    return (sheet_prefix(names[0], names[-1], book) if names else "") + ":".join(cells)


def number_format(node, styles, depth=0):
    """A data style as an Excel number format; None when Excel has no such format."""
    sort, output = kind(node), ""
    long = {part: part.get(q("number:style")) == "long" for part in node}
    for part in node:
        name, text = kind(part), part.text or ""
        if name == "number:number":
            output += _digits(part)
        elif name == "number:scientific-number":
            output += _digits(part) + "E+" + "0" * max(1, min(whole(part, "number:min-exponent-digits"), 10))
        elif name == "number:fraction":
            below = whole(part, "number:denominator-value", 0)
            above = "?" * max(1, min(whole(part, "number:min-numerator-digits"), 5))
            output += ("# " if part.get(q("number:min-integer-digits")) is not None else "") + above + "/" + (
                str(below) if below else "?" * max(1, min(whole(part, "number:min-denominator-digits"), 5)))
        elif name in {"number:text", "number:currency-symbol"}:
            output += "%" if text == "%" and sort == "number:percentage-style" else _literal(text)
        elif name == "number:text-content":
            output += "@"
        elif name == "number:month":
            output += ("mmmm" if long[part] else "mmm") if part.get(q("number:textual")) == "true" else "mm" if long[part] else "m"
        elif name in {"number:year", "number:day", "number:day-of-week"}:
            output += {"number:year": ("yy", "yyyy"), "number:day": ("d", "dd"), "number:day-of-week": ("ddd", "dddd")}[name][long[part]]
        elif name in {"number:hours", "number:minutes", "number:seconds"}:
            code = name[7] * (2 if long[part] else 1)
            if sort == "number:time-style" and node.get(q("number:truncate-on-overflow")) == "false" and "[" not in output:
                code = f"[{code}]"
            places = min(whole(part, "number:decimal-places", 0), 9)
            output += code + ("." + "0" * places if places else "")
        elif name == "number:am-pm":
            output += "AM/PM"
        elif name in {"number:boolean", "number:era", "number:quarter", "number:week-of-year"}:
            return None
    if node.get(q("number:language")) == "id" and re.search("mmm|ddd", output):
        output = "[$-421]" + output  # the names of months and days in Indonesian
    look = node.find(q("style:text-properties"))
    if output and look is not None and re.fullmatch("#[0-9a-fA-F]{6}", look.get(q("fo:color"), "")):
        output = f"[{look.get(q('fo:color'))}]{output}"  # it may be all that marks a negative number
    sections = {}
    for choice in node.iterchildren(q("style:map")) if depth == 0 else ():
        other = styles.get(choice.get(q("style:apply-style-name")))
        condition = re.sub(r"\s|value\(\)", "", choice.get(q("style:condition"), ""))
        sections[condition] = None if other is None else number_format(other, styles, 1)
    if None in sections.values():
        return output or None
    if set(sections) in ({">=0"}, {">0"}):  # the style itself is for negative numbers
        return f"{next(iter(sections.values()))};{output}"
    if set(sections) == {">0", "<0"}:
        return f"{sections['>0']};{sections['<0']};{output}"
    if sections:
        return "".join(f"[{condition}]{text};" for condition, text in list(sections.items())[:2]) + output
    return output or None


def _literal(text):
    return text if text in {"-", "/", ":", " ", "(", ")", "", ", "} else "".join(
        f'"{part}"' if part != '"' else '\\"' for part in re.split('(")', text) if part)


def _digits(node):
    whole_digits = min(whole(node, "number:min-integer-digits", 0), 30)
    text = "0" * whole_digits or "#"
    if node.get(q("number:grouping")) == "true":
        text = text.rjust(4, "#")
        text = text[:-3] + "," + text[-3:]
    places = min(whole(node, "number:decimal-places", 0), 30)
    least = min(whole(node, "number:min-decimal-places", places), places)
    if node.get(q("number:decimal-replacement")) == "":
        least = 0
    factor = node.get(q("number:display-factor"), "1")
    scale = "," * (len(factor.partition(".")[0]) // 3) if re.fullmatch(r"1(?:000)*(?:\.0*)?", factor) else ""
    if q("number:decimal-places") not in node.attrib and kind(node) == "number:number":
        return "General" if text in {"0", "#"} and not scale else text + scale
    return text + ("." + "0" * least + "#" * (places - least) if places else "") + scale


class _OpenBook(Book):
    """The sheets of an OpenDocument spreadsheet, read row by row."""

    def __init__(self, archive, options, broken=False):
        super().__init__(options)
        self.package = package = Package(archive)
        page = package.xml("styles.xml")
        self.common = [style for part in (() if page is None else page) if kind(part) in {"office:font-face-decls", "office:styles"}
                       for style in part]
        self.own, self.styles, self.formats, self.looks, self.data_styles, self.saved = [], None, {}, {}, {}, {}
        masters = None if page is None else page.find(q("office:master-styles"))
        self.pages = {node.get(q("style:name")): node for node in (() if masters is None else masters.iterchildren(q("style:master-page")))}
        self.sheet, self.nested, self.merged, self.found, self.charts = None, 0, 0, False, []
        if broken:
            self.events(BytesIO(mended(package.read("content.xml") or b"")), recover=True)
        else:
            with archive.open("content.xml") as stream:
                self.events(stream)
        sheets = {sheet.name: sheet for sheet in self.sheets}
        for names in self.charts:
            names[:] = filter(None, (name if isinstance(name, str) else self.label(sheets, name[0]) for name in names))

    @staticmethod
    def label(sheets, address):
        """The name of a series, which Excel leaves in its cell."""
        from xlsxwriter.utility import xl_cell_to_rowcol
        match = re.fullmatch(r"\$?('(?:[^']|'')*'|[^']*)\.(\$?[A-Z]{1,3}\$?\d{1,7})", address)
        sheet = sheets.get(match[1].strip("'").replace("''", "'")) if match else None
        value = sheet.cells.get(xl_cell_to_rowcol(match[2]), ("",))[0] if sheet else None
        return "" if value is None else str(value)

    def events(self, stream, recover=False):
        reader = etree.iterparse(stream, events=("start", "end"), resolve_entities=False, no_network=True, load_dtd=False,
                                 remove_comments=True, recover=recover)
        for event, node in reader:
            name = _short(node.tag) if isinstance(node.tag, str) else ""
            if event == "start":
                if name == "table:table":
                    self.nested += 1
                    if self.nested == 1:
                        self.begin_sheet(node)
                elif name == "office:spreadsheet":
                    self.found = True
                continue
            if name in _STYLES:
                self.own += list(node)
            elif name == "table:table":
                self.nested -= 1
                if self.nested == 0:
                    progress.report(len(self.sheets), len(self.sheets) + 1)
                    node.clear()
                    self.sheet = None
            elif self.sheet is None or self.nested != 1:
                continue
            elif name == "table:table-column":
                self.add_column(node)
            elif name == "table:table-row":
                self.add_row(node)
                node.clear()
                while node.getprevious() is not None:
                    del node.getparent()[0]
            elif name == "table:shapes" and self.reading:
                for shape in node:
                    self.shape(shape, 0, 0)

    # Sheets ----------------------------------------------------------------------------------------------------------

    def begin_sheet(self, node):
        if self.styles is None:
            self.styles = Styles(self.common, self.own)
            self.data_styles = {style.get(q("style:name")): style for style in (*self.common, *self.own)
                                if kind(style).startswith("number:")}
        name = node.get(q("table:name")) or f"Sheet{len(self.sheets) + 1}"
        self.sheet = Sheet(name)
        if self.styles.value("table", node.get(q("table:style-name")), "table:display") == "false":
            self.sheet.state = HIDDEN
        style = next((style for style in self.own if style.get(q("style:name")) == node.get(q("table:style-name"))
                      and style.get(q("style:family")) == "table"), None)
        master = self.pages.get("Default" if style is None else style.get(q("style:master-page-name"), "Default"))
        if master is not None:
            self.sheet.header, self.sheet.footer = (self.page_text(master, part) for part in ("style:header", "style:footer"))
        self.linked = name.startswith("'file:")  # the copy of a sheet in another file, which the app never shows
        if not self.linked:
            self.sheets.append(self.sheet)
        self.reading = not self.linked and self.wanted(self.sheet)
        self.row = self.column = 0
        self.columns = []  # (first, last, default style)

    def page_text(self, master, part):
        """The header or footer of a page without the fields that differ from page to page."""
        lines = []
        for area in master:
            if kind(area) in {part, part + "-first", part + "-left"} and area.get(q("style:display")) != "false":
                for field in area.iter(*map(q, _PAGE_FIELDS)):
                    field.text = " "
                lines += (" ".join(self.text(line).split()) for line in area.iter(q("text:p")))
        text = "\n".join(dict.fromkeys(filter(None, lines)))
        return (text[:2000] + " […]" * (len(text) > 2000)).replace("&", "&&")  # every sheet repeats it

    def add_column(self, node):
        repeat = max(1, whole(node, "table:number-columns-repeated"))
        last = self.column + repeat - 1
        self.columns.append((self.column, last, node.get(q("table:default-cell-style-name"))))
        if node.get(q("table:visibility"), "visible") != "visible" and self.column < MAX_COLUMNS:
            self.sheet.hidden_columns.append((self.column, last))
        self.column = last + 1

    def add_row(self, node):
        first, repeat = self.row, max(1, whole(node, "table:number-rows-repeated"))
        self.row += repeat
        if not self.reading:
            return
        cells, column = [], 0
        for cell in node:
            name = kind(cell)
            if name not in {"table:table-cell", "table:covered-table-cell"}:
                continue
            count = max(1, whole(cell, "table:number-columns-repeated"))
            if name == "table:table-cell" and (len(cell) or cell.get(q("office:value-type")) or cell.get(q("table:formula"))
                                               or cell.get(q("calcext:value-type"))):
                cells.append((column, count, cell))
            column += count
        if node.get(q("table:visibility"), "visible") != "visible":
            self.sheet.hidden_rows.update(range(min(first, MAX_ROWS), min(first + (repeat if cells else min(repeat, MAX_HIDDEN_ROWS)), MAX_ROWS)))
        for column, count, cell in cells:
            self.add_cell(cell, first, repeat, column, count, node.get(q("table:default-cell-style-name")))

    def add_cell(self, cell, first, repeat, column, count, row_style):
        links = [node for node in cell.iter(q("text:a")) if node.get(q("xlink:href"))] if any(len(part) for part in cell) else []
        if len({node.get(q("xlink:href")) for node in links}) > 1:  # Excel has one link in a cell: these stand in the text
            for node in links:
                if (address := node.get(q("xlink:href")).strip()) not in "".join(node.itertext()):
                    node.tail = f" ({address.removeprefix('../')}){node.tail or ''}"
            links = []
        style = cell.get(q("table:style-name")) or row_style or next(
            (style for start, last, style in self.columns if start <= column <= last), None)
        look, rich = self.look(style), None
        value, own_format = self.value(cell, look)
        if isinstance(value, str) and _LOOK.search(value):
            pieces = _LOOK.split(value)
            value, rich = "".join(pieces[::2]), rich_text(list(zip(pieces[::2], [look, *(ord(mark) - 16 for mark in pieces[1::2])])))
        text = self.format(style) or own_format
        if own_format != "General" and isinstance(value, float) and not re.search("[ymdhs]", re.sub(r'"[^"]*"|\\.', "", text)):
            text = own_format  # a date in a cell without a date format
        formula, array = None, False
        if cell.get(q("table:formula")):
            try:
                formula = _CONTROL.sub("", excel_formula(cell.get(q("table:formula"))))
                array = cell.get(q("table:number-matrix-columns-spanned")) is not None
            except Unreadable:
                self.unread = True
        if value not in (None, "") or formula:
            count = max(1, min(count, MAX_COLUMNS + 1 - column))  # one cell outside is enough to call the sheet damaged
            if repeat * count > self.options.max_sheet_cells:
                repeat = max(1, min(repeat, self.options.max_sheet_cells // count + 1))  # add() refuses the workbook soon enough
            for row in range(first, first + repeat):
                for place in range(column, column + count):
                    self.add(self.sheet, row, place, value, text, look)
                    if rich and row < MAX_ROWS and place < MAX_COLUMNS:
                        self.sheet.rich[row, place] = rich
                    if formula and row < MAX_ROWS and place < MAX_COLUMNS:
                        self.sheet.formulas[row, place] = formula
                        if array:
                            self.sheet.arrays.add((row, place))
        down, across = whole(cell, "table:number-rows-spanned"), whole(cell, "table:number-columns-spanned")
        if down * across > 1 and first + down <= MAX_ROWS and column + across <= MAX_COLUMNS:
            self.merged += down * across
            if self.merged <= self.options.max_cells:  # a reader of the workbook visits every cell of a merged range
                self.sheet.merged.append((first, column, first + down - 1, column + across - 1))
        if len(cell) and first < MAX_ROWS and column < MAX_COLUMNS:
            self.extras(cell, first, column, links)

    def format(self, name):
        if name not in self.formats:
            data = next((style.get(q("style:data-style-name")) for _, style in self.styles.chain("table-cell", name)
                         if style.get(q("style:data-style-name"))), None)
            style = self.data_styles.get(data)
            self.formats[name] = None if style is None else number_format(style, self.data_styles)
        return self.formats[name]

    def look(self, name):
        """What the font of a cell style does to its text."""
        if name not in self.looks:
            line, place = (self.styles.value("table-cell", name, f"style:text-{part}") for part in ("line-through-style", "position"))
            height = (place or "").split() or [""]
            self.looks[name] = (STRUCK if line not in {None, "none"} else 0) | (
                RAISED if height[0] == "super" or re.fullmatch(r"\d*[1-9]\d*%", height[0]) else LOWERED if re.match("sub|-", height[0]) else 0)
        return self.looks[name]

    # Cells -----------------------------------------------------------------------------------------------------------

    def value(self, cell, look):
        """(value, the number format it needs when its style has none); marks in a text say where its look changes."""
        sort = cell.get(q("office:value-type")) or ""
        marked = "\n".join(self.text(part, look=look) for part in cell if kind(part) in {"text:p", "text:h"})
        shown = _LOOK.sub("", marked)
        try:
            if sort in {"float", "percentage", "currency"}:
                number = float(cell.get(q("office:value"), ""))
                if shown.startswith("#") and cell.get(q("table:formula")) or not isfinite(number):  # an error in a formula
                    return shown, "General"
                places = len(match[1]) if (match := re.search(r"[.,](\d+)\s*%", shown)) else 0
                return number, f"0{'.' * bool(places)}{'0' * places}%" if sort == "percentage" else "General"
            if sort == "date":
                text = cell.get(q("office:date-value"), "")
                moment = datetime.fromisoformat(re.sub(r"(\.\d{6})\d+", r"\1", text))
                days = (moment.replace(tzinfo=None) - datetime(1899, 12, 30)) / timedelta(days=1)
                if days < 1:
                    return shown or text, "General"  # Excel has no days before 1900
                return days - 1 if days < 61 else days, "yyyy-mm-dd hh:mm:ss" if "T" in text and moment.time() != datetime.min.time() else "yyyy-mm-dd"
            if sort == "time":
                match = _DURATION.fullmatch(cell.get(q("office:time-value"), ""))
                days, hours, minutes, seconds = (float((part or "0").replace(",", ".")) for part in match.groups()[1:])
                return (-1 if match[1] else 1) * (days + hours / 24 + minutes / 1440 + seconds / 86400), "[h]:mm:ss"
            if sort == "boolean":
                return cell.get(q("office:boolean-value")) == "true", "General"
        except (ValueError, TypeError, AttributeError, OverflowError):
            return shown, "General"
        return marked if shown else cell.get(q("office:string-value")) or "", "General"

    def text(self, node, depth=0, look=None):
        """The text of a paragraph, without the notes and pictures anchored in it. With ``look``, marks say where that changes."""
        output = re.sub("[ \t\r\n]+", " ", node.text or "")
        for child in node:
            name = kind(child)
            if name == "text:s":
                output += " " * min(whole(child, "text:c"), 1000)
            elif name in {"text:line-break", "text:tab"}:
                output += "\n" if name == "text:line-break" else "\t"
            elif name and not name.startswith(("office:", "draw:", "svg:")):
                own = look
                if look is not None and name == "text:span":
                    changes = self.styles.look("text", child.get(q("text:style-name")))
                    own = (look & STRUCK if "strike" not in changes else STRUCK if changes["strike"] else 0) | (
                        look & 3 if "script" not in changes else {"sup": RAISED, "sub": LOWERED}.get(changes["script"], 0))
                inner = "".join(child.itertext()) if depth > MAX_NESTING else self.text(child, depth + 1, own)
                output += inner if own == look else f"{chr(16 + own)}{inner}{chr(16 + look)}"  # XML cannot hold these characters
            output += re.sub("[ \t\r\n]+", " ", child.tail or "")
        return output

    def extras(self, cell, row, column, links):
        """Links, comments, and what is anchored at the cell."""
        for node in links[:1]:
            target, _, place = node.get(q("xlink:href")).strip().partition("#")
            self.sheet.links.append((row, row, column, column, target.removeprefix("../"), place))
        for node in cell:
            name = kind(node)
            if name == "office:annotation":
                text = "\n".join(self.text(part) for part in node.iter(q("text:p")))
                self.sheet.comments[row, column] = (node.findtext(q("dc:creator")) or "").strip(), text
            elif name.startswith("draw:"):
                self.shape(node, row, column)

    def shape(self, node, row, column, depth=0):
        name, add = kind(node), self.sheet.objects.append
        if name in {"draw:g", "draw:a"} and depth < MAX_NESTING:
            for child in node:
                self.shape(child, row, column, depth + 1)
            return
        if name == "draw:frame":
            chart = next((found for child in node.iterchildren(q("draw:object")) if (found := self.chart(child)) is not None), None)
            if chart is not None:
                add((row, column, "chart", *chart))
                return
            images = node.findall(q("draw:image"))
            if images:
                alt = " ".join((node.findtext(q("svg:desc")) or node.findtext(q("svg:title")) or "").split())
                add((row, column, "picture", self.picture(images), alt))
                return
        text = "\n".join(filter(None, (self.text(part).strip() for part in node.iter(q("text:p")))))
        if text and name.startswith("draw:"):
            add((row, column, "text", text))

    def picture(self, images):
        from ..embedded_media.pictures import as_png
        for image in images:
            part = posixpath.normpath(unquote(image.get(q("xlink:href"), "")))
            if part not in self.saved:
                data = self.package.read(part) if part in self.package.names else None
                if data and not data.startswith((b"\x89PNG", b"\xff\xd8", b"GIF8")):
                    data = as_png(data)
                self.saved[part] = data
            if self.saved[part]:
                return self.saved[part]
        return None

    def chart(self, node):
        """([the title of a chart, the names of its series, the titles of its axes], [the cells it shows]), or None for another object."""
        part = posixpath.normpath(unquote(node.get(q("xlink:href"), ""))) + "/content.xml"
        data = self.package.read(part) if part in self.package.names else None
        root = parse(data)[0] if data else None
        body = None if root is None else root.find(f".//{q('office:chart')}/{q('chart:chart')}")
        if body is None:
            return None
        titles = [words(part) for name in ("chart:title", "chart:subtitle") for part in body.iterchildren(q(name))]
        header = next(body.iter(q("table:table-row")), None)
        cells = [words(cell) for cell in header][1:] if header is not None else []
        count = sum(1 for _ in body.iter(q("chart:series")))
        if header is None:
            cells = [(series.get(q("chart:label-cell-address"), ""),) for series in body.iter(q("chart:series"))]
        axes = [words(title) for title in body.iterfind(f".//{q('chart:axis')}/{q('chart:title')}")]
        self.charts.append(names := [name for name in (*titles, *cells[:max(count, 1)], *axes) if name])
        ranges = []
        for name, attribute in (("chart:categories", "table:cell-range-address"), ("chart:series", "chart:values-cell-range-address")):
            for part in body.iter(q(name)):
                try:
                    ranges.append("=" + _reference(part.get(q(attribute), "")))
                except Unreadable:  # numbers that only the chart holds
                    pass
        return names, ranges


def ods_to_xlsx(source, folder, options):
    """Write ``workbook.xlsx`` into ``folder``; see router._reader for the contract."""
    with ZipFile(source) as archive:
        try:
            book = _OpenBook(archive, options)
        except UnsupportedSource:
            raise
        except Exception:  # lxml, zipfile and zlib have errors of their own
            try:
                book = _OpenBook(archive, options, broken=True)
            except etree.XMLSyntaxError as exc:  # nothing in it is XML
                raise UnsupportedSource(DAMAGED) from exc
            book.package.damaged = True
    if not book.found and not book.package.damaged:
        raise UnsupportedSource("This file holds no spreadsheet; give it the extension of its real type and convert again.")
    if not book.sheets:
        raise UnsupportedSource(DAMAGED)
    if book.package.damaged:
        book.notes.append("Parts of this workbook are damaged and were left out; compare the result with the original.")
    if book.unread:
        book.notes.append("Some formulas could not be read exactly; their cells show the last value only.")
    path = folder / "workbook.xlsx"
    _write(book, path)
    return path, list(dict.fromkeys(book.notes))
