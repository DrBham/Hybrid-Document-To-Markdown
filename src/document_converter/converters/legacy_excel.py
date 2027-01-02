"""Rewrite Excel 97-2003 and XML Spreadsheet 2003 workbooks as a plain .xlsx, which the .xlsx path then reads."""
from datetime import datetime
from io import BytesIO
from itertools import zip_longest
from html import escape
from math import isfinite
import re

from lxml import etree
from openpyxl.styles.numbers import BUILTIN_FORMATS, is_date_format, is_timedelta_format

from ..core import progress
from ..core.encoding import XML_ENCODING_PATTERN, declared_encoding, decode_text
from ..core.models import UnsupportedSource
from .excel_formulas import UnreadableFormula, formula_text, convert_r1c1_formula
from .office_package import DAMAGED_MESSAGE
from .worksheets import UNKNOWN_CHART_RANGE, STORED_CHART_VALUES_PREFIX

MAX_ROWS, MAX_COLUMNS = 1048576, 16384
MAX_FORMULA_WORK = 32 * 1024 * 1024  # one shared formula can stand for thousands of cells
NUMBER_FORMATS = {**BUILTIN_FORMATS, **dict.fromkeys((*range(27, 32), 36, *range(50, 59)), "yyyy-mm-dd"),
           **dict.fromkeys(range(32, 36), "h:mm:ss")}  # 27 to 58 are the East Asian dates and times
MAX_HIDDEN_ROWS = 100_000
MAX_LINK_STEPS = 5_000_000  # cells looked at to find those a link covers
SHEET_VISIBLE, SHEET_HIDDEN, SHEET_VERY_HIDDEN = 0, 1, 2
RAISED, LOWERED, STRUCK = 1, 2, 8  # as in the font records of .xls
DAMAGED_DATA_ERRORS = (LookupError, ValueError, OverflowError, TypeError, ArithmeticError)  # what damaged bytes raise, with struct.error
_CONTROL = re.compile(r"[\0-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")


def rich_text(parts):
    """The .xlsx form of a text from its (text, look) parts; None when no part is raised, lowered or struck."""
    parts = [part for part in parts if part[0]]
    if not any(look for _, look in parts):
        return None
    marks = {RAISED: '<vertAlign val="superscript"/>', LOWERED: '<vertAlign val="subscript"/>'}
    return "".join(f"<r><rPr>{'<strike/>' if look & STRUCK else ''}{marks.get(look & 3, '')}</rPr>"
                   f'<t xml:space="preserve">{escape(_CONTROL.sub("", text), quote=False)}</t></r>' for text, look in parts)


def split_by_font(text, runs, look, looks):
    """The (text, look) parts of a text: ``runs`` has (position in UTF-16 units, font), ``looks`` the look of each font."""
    data = text.encode("utf-16-le", "surrogatepass")
    starts = [(0, look), *((2 * start, looks[font] if font < len(looks) else 0) for start, font in runs)]
    return [(data[start:end].decode("utf-16-le", "replace"), look)
            for (start, look), (end, _) in zip(starts, [*starts[1:], (len(data), 0)])]


class OldSheet:
    """One sheet as its reader found it; rows and columns count from 0."""

    def __init__(self, name, state=SHEET_VISIBLE, is_chart=False):
        self.name, self.state, self.is_chart = name, state, is_chart
        self.cells = {}  # (row, column): (value, number format)
        self.looks = {}  # (row, column): what its font does, if anything: RAISED, LOWERED, STRUCK
        self.rich = {}  # (row, column): the .xlsx form of a text whose parts differ in this
        self.formulas, self.arrays = {}, set()  # (row, column): text without "="; the cells whose formula is an array
        self.hidden_rows, self.hidden_columns = set(), []  # the columns as (first, last)
        self.merged = []  # (first row, first column, last row, last column)
        self.links = []  # (first row, last row, first column, last column, target, place in the target)
        self.tips = {}  # the first four of a link: its screen tip
        self.comments = {}  # (row, column): (author, text)
        self.objects = []  # (row, column, "picture", bytes or None, description), (.., "chart", names, its ranges, numbers that only it has), (.., "text", text), (.., "link", target, place in the target)
        self.pictures = []  # of the header, the footer and the background: bytes or None
        self.header = self.footer = ""  # of the printed page, in the codes of Excel
        self.validations = []  # as XlsxWriter keeps them
        self.damaged = False

    def validate(self, areas, source, message, wrong):
        """Keep the choices of cells, and the (title, text) that Excel shows beside them and after a wrong value."""
        found = {"input_title": message, "error_title": wrong}
        texts = {key: _CONTROL.sub("", text) for name, pair in found.items()
                 for key, text in zip((name, name.replace("title", "message")), pair) if text}
        if areas and (source or texts):
            self.validations.append({
                "cells": areas, "validate": "list" if source else "none", "criteria": "between", "ignore_blank": True, "dropdown": True,
                "show_input": bool(message), "show_error": bool(wrong), "value": _CONTROL.sub("", source), "maximum": None, **texts})


class OldWorkbook:
    """The sheets of a workbook, and what a formula needs to name them."""

    version = 8

    def __init__(self, options):
        self.options, self.sheets, self.date1904, self.notes = options, [], False, []
        self.count = self.size = self.work = self.pictures_size = 0
        self.unread = False
        self.defined = {}  # names and what they stand for

    def wanted(self, sheet):
        """Sheets nobody will see are named by the .xlsx path; reading their cells would only cost time."""
        chosen = self.options.sheets
        return sheet.name in chosen if chosen else sheet.state == SHEET_VISIBLE or self.options.include_hidden

    def add(self, sheet, row, column, value, number_format="General", look=0):
        if row >= MAX_ROWS or column >= MAX_COLUMNS or row < 0 or column < 0:
            sheet.damaged = True
            return
        if isinstance(value, str):
            value = _CONTROL.sub("", value.replace("\r\n", "\n").replace("\r", "\n"))
            self.size += len(value)
            if self.size > self.options.max_output_bytes:
                raise UnsupportedSource("This workbook holds more text than the app allows. Split it into smaller files.")
        elif isinstance(value, float) and not isfinite(value):
            value = "#NUM!"
        self.count += 1
        if self.count > self.options.max_sheet_cells:
            raise UnsupportedSource(f"This workbook has more than {self.options.max_sheet_cells:,} cells. "
                                    "Split it, or delete unused rows and columns.")
        sheet.cells[row, column] = value, number_format
        if look:
            sheet.looks[row, column] = look

    def add_formulas(self, sheet, found, shared, arrays):
        """Turn the tokens of a sheet into text: {cell: (tokens, extra)}, the last two by the first cell of their range."""
        for cell, (tokens, extra) in found.items():
            try:
                relative = tokens[:1] == b"\x01"  # the formula stands at another cell
                if relative:
                    anchor = int.from_bytes(tokens[1:3], "little"), int.from_bytes(tokens[3:5], "little")
                    if anchor in arrays:
                        if anchor != cell:
                            continue
                        relative, (tokens, extra) = False, arrays[anchor]
                        sheet.arrays.add(cell)
                    else:
                        tokens, extra = shared[anchor]
                self.work += len(tokens)
                if self.work > MAX_FORMULA_WORK:
                    raise UnreadableFormula
                text = formula_text(tokens, extra, self.version, self, cell, shared=relative)
                self.work += len(text)
                sheet.formulas[cell] = _CONTROL.sub("", text)
            except (UnreadableFormula, KeyError):
                self.unread = True


def workbook_to_xlsx(source, folder, options, password=None):
    """Write ``workbook.xlsx`` into ``folder``; see router._find_rewriter for the contract."""
    with source.open("rb") as stream:
        head = stream.read(4)
    if head.startswith(b"\xd0\xcf\x11\xe0") or head[:1] == b"\x09" and head[1:2] in b"\0\2\4\x08":
        from .xls_records import BiffWorkbook
        book = BiffWorkbook(source, options, password)
    else:
        book = _XmlBook(source, options)
    if not book.sheets:
        raise UnsupportedSource(DAMAGED_MESSAGE)
    damaged = [sheet.name for sheet in book.sheets if sheet.damaged]
    if damaged:
        book.notes.append("Parts of this workbook are damaged and were left out; check the worksheets: " + ", ".join(damaged))
    if book.unread:
        book.notes.append("Some formulas could not be read exactly; their cells show the last value only.")
    path = folder / "workbook.xlsx"
    _write(book, path)
    return path, list(dict.fromkeys(book.notes))


def _write(book, path):
    import xlsxwriter
    output = xlsxwriter.Workbook(str(path), {"date_1904": book.date1904})
    styles, taken, skipped, lost = {}, set(), 0, 0

    def style(number_format, value, look=0):
        if (type(value) in (int, float) and not 0 <= value < 2958466 and is_date_format(number_format)
                and not is_timedelta_format(number_format)):
            number_format = "General"  # no date: Excel shows ####
        if (number_format, look) not in styles:
            styles[number_format, look] = output.add_format({
                "num_format": _CONTROL.sub("", number_format), "font_strikeout": bool(look & STRUCK), "font_script": look & 3})
        return styles[number_format, look]

    def chart(names, ranges=(), rows=()):
        drawn = output.add_chart({"type": "column"})
        for name, cells in zip_longest(names, [*ranges[:100], None]):  # the last one says that the numbers are not known
            series = {"values": cells or "=" + UNKNOWN_CHART_RANGE, "values_data": [0]}
            drawn.add_series({"name": _CONTROL.sub("", name).lstrip("="), **series} if name else series)
        for number, (name, categories, values) in enumerate(rows):  # XlsxWriter keeps one list of numbers for every range
            drawn.add_series({"name": _CONTROL.sub("", name).lstrip("="), "categories": f"={STORED_CHART_VALUES_PREFIX}{2 * number + 1}", "values": f"={STORED_CHART_VALUES_PREFIX}{2 * number + 2}",
                              "categories_data": [text and _CONTROL.sub("", text) for text in categories], "values_data": values})
        return drawn

    pages = []
    for number, sheet in enumerate(book.sheets):
        name = base = re.sub(r"[\[\]:*?/\\]", "_", _CONTROL.sub("", sheet.name)) or f"Sheet{number + 1}"
        while name.casefold() in taken:
            name = f"{base} ({len(taken) + 1})"
        taken.add(name.casefold())
        if sheet.is_chart:
            page = output.add_chartsheet(f"S{number}")
            page.set_chart(chart(*next((item[3:] for item in sheet.objects if item[2] == "chart"), [()])))
        else:
            page = output.add_worksheet(f"S{number}")
            skipped += _write_sheet(page, sheet, style, chart, book)
        # shortcut: private; set_header() leaves out what is longer than 255 characters.
        page.header, page.footer = _CONTROL.sub("", sheet.header), _CONTROL.sub("", sheet.footer)
        page.header_footer_changed = bool(page.header or page.footer)
        for content in sheet.pictures:
            try:
                image = page._image_from_source("picture", {"image_data": _checked(book, content)})
            except Exception:  # as for the pictures in the sheet
                lost += 1
                continue
            image._header_position, page.has_header_vml = "LH", True
            page.header_images.append(image)
        pages.append((page, name))
        if sheet.state != SHEET_VISIBLE:
            page.hide() if sheet.state == SHEET_HIDDEN else page.very_hidden()
    if first := next((page for (page, _name), sheet in zip(pages, book.sheets) if sheet.state == SHEET_VISIBLE), None):
        first.activate()  # else XlsxWriter shows the first of all, also when it is hidden
    # shortcut: private; define_name() refuses names that other programs write.
    output.defined_names += [[_CONTROL.sub("", name), -1, _CONTROL.sub("", text), False] for name, text in book.defined.items()]
    for page, name in pages:
        page.name = name  # set last: names longer than Excel allows occur, and are kept
    output.close()
    if skipped:
        book.notes.append(f"{skipped} picture(s) are damaged, too large, or in a format that cannot be shown; their places are marked.")
    if lost:
        book.notes.append(f"{lost} picture(s) of page headers, footers or backgrounds are damaged, too large, or in a format that cannot be shown.")


def _checked(book, content):
    """A stored picture as a stream that a reader of the new workbook can take."""
    from PIL import Image
    book.pictures_size += len(content or b"")
    if not content or book.pictures_size > book.options.max_uncompressed_bytes:  # one picture can stand in thousands of cells
        raise ValueError
    Image.open(BytesIO(content)).close()  # a reader of the workbook refuses all of it for one picture that is too large
    return BytesIO(content)


def _address(target, place, tip=""):
    """What XlsxWriter needs to write a link just as it is."""
    from xlsxwriter.url import Url, UrlTypes
    url = Url("internal:")
    url._anchor, url._link, url._relationship_link, url._tip = place, place, "#" + place, tip
    if target:
        url._link_type, url._link = UrlTypes.URL, target
        url._relationship_link = Url._escape_url(target)
    return url


def _write_sheet(page, sheet, style, chart, book):
    """Fill one worksheet; returns how many pictures could not be written."""
    page.xls_strmax = 1 << 31  # XML spreadsheets may hold longer texts than Excel
    page._prepare_formula = lambda formula, *_: formula.removeprefix("=")  # it is ready; XlsxWriter would look for new functions, slowly

    steps, linked = 0, set()
    for top, bottom, left, right, target, place in sheet.links:
        covered = [(top, left)]
        if (top, left) != (bottom, right) and steps < MAX_LINK_STEPS:  # every filled cell of the range is a link
            steps += len(sheet.cells)
            covered = [cell for cell in sheet.cells if top <= cell[0] <= bottom and left <= cell[1] <= right] or covered
        target, place, tip = (_CONTROL.sub("", text) for text in (target, place, sheet.tips.get((top, bottom, left, right), "")))
        for row, column in covered:
            if (row, column) in linked:
                continue
            linked.add((row, column))
            page.write_url(row, column, _address(target, place, tip))
            page.write_blank(row, column, None, style("General", None))

    for (row, column), (value, number_format) in sheet.cells.items():
        look, formula = style(number_format, value, sheet.looks.get((row, column), 0)), sheet.formulas.get((row, column))
        if formula is not None:
            if (row, column) in sheet.arrays:
                value = str(value).upper() if isinstance(value, bool) else value
                page.write_array_formula(row, column, row, column, formula, look, "" if value is None else value)
            else:
                page.write_formula(row, column, "=" + formula, look, "" if value is None else value)
        elif isinstance(value, bool):
            page.write_boolean(row, column, value, look)
        elif isinstance(value, str):
            if value.startswith("<r>"):
                value += " "  # XlsxWriter would take it for a text with formats
            page.write_string(row, column, sheet.rich.get((row, column), value), look)
        elif value is not None:
            page.write_number(row, column, value, look)

    filled = {row for row, _ in sheet.cells}
    last = max(filled, default=0)
    inside = {row for row in sheet.hidden_rows if row <= last}
    if len(inside) > MAX_HIDDEN_ROWS:
        inside &= filled
    for row in sorted(inside | set(list(sheet.hidden_rows - inside)[:1])):  # one of the others is enough for the warning
        page.set_row(row, None, None, {"hidden": True})
    column = 0
    for first, final in sorted(sheet.hidden_columns):  # they may overlap, thousands of times in a hostile file
        first, final = max(first, column), min(final, MAX_COLUMNS - 1)
        if first <= final:
            page.set_column(first, final, None, None, {"hidden": True})
            column = final + 1
    for (row, column), (author, text) in sheet.comments.items():
        page.write_comment(row, column, _CONTROL.sub("", text), {"author": _CONTROL.sub("", author)})

    # shortcut: private; merge_range() would write every cell again and refuses overlaps.
    page.merge += [area for area in sheet.merged[:100_000] if area[0] <= area[2] < MAX_ROWS and area[1] <= area[3] < MAX_COLUMNS]

    page.validations += sheet.validations  # shortcut: private; data_validation() refuses long texts.
    skipped = 0
    for row, column, kind, content, *description in sheet.objects:
        row, column = min(row, MAX_ROWS - 1), min(column, MAX_COLUMNS - 1)
        if kind == "chart":
            page.insert_chart(row, column, chart(content, *description))
        elif kind == "picture":
            alt = _CONTROL.sub("", description[0] or "")
            try:
                page.insert_image(row, column, "picture", {"image_data": _checked(book, content), "description": alt})
            except Exception:  # XlsxWriter reads the size and fails in many ways on damaged pictures
                skipped += 1
                page.insert_textbox(row, column, f"[Picture not included: {alt or 'no description'}]")
        elif kind == "link":
            target, place = (_CONTROL.sub("", text) for text in (content, *description))
            page.insert_textbox(row, column, "", {"url": _address(f"{target}#{place}" if target and place else target, place)})
        else:
            page.insert_textbox(row, column, _CONTROL.sub("", content.replace("\r\n", "\n").replace("\r", "\n")))
    return skipped


_SS = "{urn:schemas-microsoft-com:office:spreadsheet}"
_X = "{urn:schemas-microsoft-com:office:excel}"
_HTML_LOOKS = {"S": STRUCK, "Sup": RAISED, "Sub": LOWERED, "Superscript": RAISED, "Subscript": LOWERED}
_NAMED_FORMATS = {
    "General Number": "General", "General Date": "yyyy-mm-dd h:mm", "Long Date": "d mmmm yyyy", "Medium Date": "d-mmm-yy",
    "Short Date": "yyyy-mm-dd", "Long Time": "h:mm:ss", "Medium Time": "h:mm AM/PM", "Short Time": "h:mm", "Currency": "$#,##0.00",
    "Euro Currency": "€#,##0.00", "Fixed": "0.00", "Standard": "#,##0.00", "Percent": "0.00%", "Scientific": "0.00E+00",
}


class _XmlBook(OldWorkbook):
    """XML Spreadsheet 2003: Excel's own text format, also a favourite of web applications."""

    def __init__(self, source, options):
        super().__init__(options)
        self.formats, sheet = {"Default": ("General", 0)}, None  # number format and look by the name of a style
        data = source.read_bytes()
        try:
            text = decode_text(data, "auto", declared_encoding(data, XML_ENCODING_PATTERN))[0]
        except ValueError as exc:
            raise UnsupportedSource(DAMAGED_MESSAGE) from exc
        # A wrong encoding would stop the parser, and a lone "&" would vanish: both are common in exports.
        text = re.sub(r"&(?!#?\w{1,32};)", "&amp;", re.sub(r"^\s*<\?xml[^>]*>", "", text))
        events = etree.iterparse(BytesIO(text.encode("utf-8", "replace")), events=("start", "end"), recover=True, resolve_entities=False,
                                 no_network=True, load_dtd=False, huge_tree=False, remove_comments=True)
        try:
            for event, element in events:
                if event == "start":
                    if element.tag == _SS + "Worksheet":
                        sheet = OldSheet(element.get(_SS + "Name") or f"Sheet{len(self.sheets) + 1}")
                        self.sheets.append(sheet)
                        self.row = self.column = 0
                        skip = bool(options.sheets) and sheet.name not in options.sheets
                    continue
                if element.tag == _SS + "Style":
                    self._style(element)
                elif element.tag == _X + "Date1904":
                    self.date1904 = True
                elif element.tag == _SS + "NamedRange":
                    if element.get(_SS + "Hidden") != "1":
                        try:
                            self.defined.setdefault(element.get(_SS + "Name") or "", convert_r1c1_formula((element.get(_SS + "RefersTo") or "").removeprefix("="), 0, 0))
                        except UnreadableFormula:
                            pass  # the formula that uses it still names it
                elif sheet is None:
                    continue
                elif element.tag == _SS + "Column":
                    first, last = self._span(element, self.column)
                    self.column = last + 1
                    if element.get(_SS + "Hidden") == "1" and first < MAX_COLUMNS:
                        sheet.hidden_columns.append((first, last))
                elif element.tag == _SS + "Row":
                    first, last = self._span(element, self.row)
                    self.row = last + 1
                    if element.get(_SS + "Hidden") == "1" and self.work < MAX_FORMULA_WORK:
                        self.work += last - first
                        sheet.hidden_rows.update(range(first, min(last + 1, MAX_ROWS)))
                    if not skip:
                        self._cells(sheet, first, element)
                    element.clear()
                    while element.getprevious() is not None:
                        del element.getparent()[0]
                elif element.tag in {_X + "Header", _X + "Footer"}:
                    setattr(sheet, "header" if element.tag == _X + "Header" else "footer", element.get(_X + "Data") or "")
                elif element.tag == _X + "DataValidation":
                    self._validation(sheet, element)
                elif element.tag == _X + "Visible" and element.text in {"SheetHidden", "SheetVeryHidden"}:
                    sheet.state = SHEET_HIDDEN if element.text == "SheetHidden" else SHEET_VERY_HIDDEN
                elif element.tag == _SS + "Worksheet":
                    progress.report(len(self.sheets), len(self.sheets) + 1)
                    element.clear()
                    sheet = None
        except etree.XMLSyntaxError:
            if not self.sheets:
                raise UnsupportedSource(DAMAGED_MESSAGE) from None
            self.sheets[-1].damaged = True
        if len(events.error_log) and self.sheets:
            self.notes.append("This XML workbook has errors that Excel would reject; check the result against its source.")

    def _style(self, element):
        text, look = self.formats.get(element.get(_SS + "Parent") or "Default", ("General", 0))
        if (found := element.find(_SS + "NumberFormat")) is not None:
            text = found.get(_SS + "Format")
        if (font := element.find(_SS + "Font")) is not None:
            look = _HTML_LOOKS.get(font.get(_SS + "VerticalAlign"), 0) | (STRUCK if font.get(_SS + "StrikeThrough") == "1" else 0)
        self.formats[element.get(_SS + "ID")] = _NAMED_FORMATS.get(text, text) or "General", look

    def _validation(self, sheet, element):
        """The choices and messages of cells that allow only certain values."""
        def text(name):
            return (element.findtext(_X + name) or "").strip()

        areas, first = [], None
        try:
            for part in text("Range").split(","):
                corners = [(_whole(row, 1) - 1, _whole(column, 1) - 1) for row, column in re.findall(r"R(\d+)C(\d+)", part)]
                if corners:
                    areas.append((*corners[0], *corners[-1]))
            first = areas[0][:2] if areas else (0, 0)
            source = text("CellRangeList") or text("Value") if text("Type") == "List" else ""
            source = source if source.startswith('"') or not source or "," in source and "(" not in source else convert_r1c1_formula(source.removeprefix("="), *first)
        except UnreadableFormula:
            source, self.unread = "", True
        if source and "," in source and "(" not in source and not source.startswith('"'):
            source = f'"{source}"'
        sheet.validate(areas, source, () if element.find(_X + "InputHide") is not None else (text("InputTitle"), text("InputMessage")),
                       () if element.find(_X + "ErrorHide") is not None else (text("ErrorTitle"), text("ErrorMessage")))

    @staticmethod
    def _span(element, position):
        """First and last row or column of an element, from its Index (counted from 1) and Span."""
        first = _whole(element.get(_SS + "Index"), position + 1) - 1
        return first, first + _whole(element.get(_SS + "Span"), 0)

    def _cells(self, sheet, row, element):
        column = 0
        for cell in element.iterchildren(_SS + "Cell"):
            column = _whole(cell.get(_SS + "Index"), column + 1) - 1
            data, comment, link = cell.find(_SS + "Data"), cell.find(_SS + "Comment"), cell.get(_SS + "HRef")
            formula = cell.get(_SS + "Formula")
            number_format, look = self.formats.get(cell.get(_SS + "StyleID") or "Default", ("General", 0))
            value = None if data is None else self._value(data)
            if type(value) is float and data.get(_SS + "Type") == "DateTime" and not is_date_format(number_format):
                number_format = "yyyy-mm-dd" if value == int(value) else "yyyy-mm-dd hh:mm:ss"  # programs often forget the format; the number alone says nothing
            if value not in (None, "") or formula:
                self.add(sheet, row, column, value, number_format, look)
                if isinstance(value, str) and len(data) and (rich := rich_text(self._parts(data, look))) and (row, column) in sheet.cells:
                    sheet.rich[row, column] = rich
            if formula and (row, column) in sheet.cells:
                try:
                    sheet.formulas[row, column] = convert_r1c1_formula(_CONTROL.sub("", formula.removeprefix("=")), row, column)
                    self.work += len(formula)
                    if cell.get(_SS + "ArrayRange"):
                        sheet.arrays.add((row, column))
                except UnreadableFormula:
                    self.unread = True
            if row < MAX_ROWS and column < MAX_COLUMNS:
                if comment is not None:
                    sheet.comments[row, column] = comment.get(_SS + "Author") or "", "".join(comment.itertext()).strip()
                if link:
                    target, _, place = link.partition("#")
                    sheet.links.append((row, row, column, column, target, place))
                    sheet.tips[row, row, column, column] = cell.get(_X + "HRefScreenTip") or ""
            across, down = _whole(cell.get(_SS + "MergeAcross"), 0), _whole(cell.get(_SS + "MergeDown"), 0)
            if across or down:
                sheet.merged.append((row, column, row + down, column + across))
            column += 1 + across

    def _parts(self, node, look, inside=0, depth=0):
        """The (text, look) parts of a text in HTML; ``look`` is that of the text outside its tags."""
        yield node.text or "" if depth < 50 else "".join(node.itertext()), look
        for child in node if depth < 50 else ():
            own = inside | _HTML_LOOKS.get(etree.QName(child).localname, 0)
            yield from self._parts(child, own, own, depth + 1)
            yield child.tail or "", look

    def _value(self, data):
        text, kind = "".join(data.itertext()), data.get(_SS + "Type")
        try:
            if kind == "Number" and "_" not in text:
                return float(text) if isfinite(float(text)) else text
            if kind == "Boolean":
                return text.strip() not in {"0", "", "false"}
            if kind == "DateTime":
                moment = datetime.fromisoformat(text.strip())
                start = datetime(1904, 1, 1) if self.date1904 else datetime(1899, 12, 30)
                days = (moment - start).total_seconds() / 86400
                return days - 1 if 1 <= days < 61 and not self.date1904 else days  # Excel's 29 February 1900
        except (ValueError, OverflowError):
            pass  # not what it says it is: the text stays
        return text


def _whole(text, default):
    """A count from the file, never negative and never beyond the sheet."""
    return min(int(text), MAX_ROWS) if text and text.isascii() and text.isdigit() and len(text) < 10 else default
