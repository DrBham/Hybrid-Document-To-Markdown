"""Rewrite old workbooks as a plain .xlsx file, which worksheets.py then converts like any other.

Old workbooks are the .xls files of Excel 2 to 2003, which xls_records reads, and XML Spreadsheet 2003 files, which
this module reads. Both readers fill an ``OldWorkbook`` with ``OldSheet`` objects, and XlsxWriter writes them out.
"""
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
from .cell_format import DATE_SERIAL_LIMIT
from .excel_formulas import UnreadableFormula, formula_text, convert_r1c1_formula
from .office_package import DAMAGED_MESSAGE
from .worksheets import UNKNOWN_CHART_RANGE, STORED_CHART_VALUES_PREFIX

MAX_ROWS, MAX_COLUMNS = 1048576, 16384
MAX_FORMULA_WORK = 32 * 1024 * 1024  # bytes of tokens and text; one shared formula can stand for thousands of cells
NUMBER_FORMATS = {**BUILTIN_FORMATS, **dict.fromkeys((*range(27, 32), 36, *range(50, 59)), "yyyy-mm-dd"),
                  **dict.fromkeys(range(32, 36), "h:mm:ss")}  # 27 to 58 are the East Asian dates and times
MAX_HIDDEN_ROWS = 100_000
MAX_MERGED_RANGES = 100_000
MAX_LINK_CELL_CHECKS = 5_000_000  # cells looked at to find those a link covers
SHEET_VISIBLE, SHEET_HIDDEN, SHEET_VERY_HIDDEN = 0, 1, 2
SUPERSCRIPT, SUBSCRIPT, STRIKETHROUGH = 1, 2, 8  # font effects, as in the font records of .xls; they can be combined
DAMAGED_DATA_ERRORS = (LookupError, ValueError, OverflowError, TypeError, ArithmeticError)  # besides struct.error
_CONTROL_CHARACTER_PATTERN = re.compile(r"[\0-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")


def rich_text_xml(parts):
    """The .xlsx form of a text from its (text, font effects) parts; None when no part has an effect."""
    parts = [part for part in parts if part[0]]
    if not any(font_effects for _, font_effects in parts):
        return None
    tags = {SUPERSCRIPT: '<vertAlign val="superscript"/>', SUBSCRIPT: '<vertAlign val="subscript"/>'}
    runs = []
    for text, font_effects in parts:
        strike = "<strike/>" if font_effects & STRIKETHROUGH else ""
        escaped = escape(_CONTROL_CHARACTER_PATTERN.sub("", text), quote=False)
        runs.append(f'<r><rPr>{strike}{tags.get(font_effects & 3, "")}</rPr><t xml:space="preserve">{escaped}</t></r>')
    return "".join(runs)


def split_by_font(text, runs, font_effects, effects_by_font):
    """The (text, font effects) parts of a text.

    ``runs`` has (position in UTF-16 units, font) where a font begins, ``font_effects`` is that of the text before.
    """
    data = text.encode("utf-16-le", "surrogatepass")
    starts = [(0, font_effects), *((2 * start, effects_by_font[font] if font < len(effects_by_font) else 0)
                                   for start, font in runs)]
    ends = [*(start for start, _ in starts[1:]), len(data)]
    return [(data[start:end].decode("utf-16-le", "replace"), effects) for (start, effects), end in zip(starts, ends)]


class OldSheet:
    """One sheet as its reader found it; rows and columns count from 0."""

    def __init__(self, name, state=SHEET_VISIBLE, is_chart=False):
        self.name, self.state, self.is_chart = name, state, is_chart
        self.cells = {}  # (row, column): (value, number format)
        self.font_effects = {}  # (row, column): SUPERSCRIPT, SUBSCRIPT, STRIKETHROUGH; only cells that have some
        self.rich_texts = {}  # (row, column): the .xlsx form of a text whose parts have different effects
        self.formulas = {}  # (row, column): text without "="
        self.array_cells = set()  # the cells whose formula is an array formula
        self.hidden_rows, self.hidden_columns = set(), []  # the columns as (first, last)
        self.merged = []  # (first row, first column, last row, last column)
        self.links = []  # (first row, last row, first column, last column, target, place in the target)
        self.link_tips = {}  # the first four of a link: its screen tip
        self.comments = {}  # (row, column): (author, text)
        # (row, column, "picture", bytes or None, description), (row, column, "text", text),
        # (row, column, "link", target, place in the target) or
        # (row, column, "chart", names, its ranges, series whose numbers only the chart has)
        self.objects = []
        self.page_pictures = []  # of the header, the footer and the background: bytes or None
        self.header = self.footer = ""  # of the printed page, in the codes of Excel
        self.validations = []  # as XlsxWriter keeps them
        self.damaged = False

    def add_validation(self, areas, source, input_message, error_message):
        """Keep the choices of cells, and the (title, text) that Excel shows beside them and after a wrong value."""
        texts = {}
        for kind, message in (("input", input_message), ("error", error_message)):
            for key, text in zip((f"{kind}_title", f"{kind}_message"), message):
                if text:
                    texts[key] = _CONTROL_CHARACTER_PATTERN.sub("", text)
        if areas and (source or texts):
            self.validations.append({
                "cells": areas, "validate": "list" if source else "none", "criteria": "between", "ignore_blank": True,
                "dropdown": True, "show_input": bool(input_message), "show_error": bool(error_message),
                "value": _CONTROL_CHARACTER_PATTERN.sub("", source), "maximum": None, **texts})


class OldWorkbook:
    """The sheets of a workbook, and what a formula needs to name them."""

    version = 8

    def __init__(self, options):
        self.options, self.sheets, self.date1904, self.notes = options, [], False, []
        # How much was read so far, for the limits; formula_work and picture_bytes count what is written, too.
        self.cell_count = self.text_size = self.formula_work = self.picture_bytes = 0
        self.has_unreadable_formula = False
        self.defined_names = {}  # names and what they stand for

    def is_wanted(self, sheet):
        """Sheets nobody will see are only named in the result; reading their cells would only cost time."""
        chosen = self.options.sheets
        if chosen:
            return sheet.name in chosen
        return sheet.state == SHEET_VISIBLE or self.options.include_hidden

    def add_cell(self, sheet, row, column, value, number_format="General", font_effects=0):
        """Keep a cell, counted from 0. A value is a number, text, truth value, or None for a formula without result."""
        if row >= MAX_ROWS or column >= MAX_COLUMNS or row < 0 or column < 0:
            sheet.damaged = True
            return
        if isinstance(value, str):
            value = _CONTROL_CHARACTER_PATTERN.sub("", value.replace("\r\n", "\n").replace("\r", "\n"))
            self.text_size += len(value)
            if self.text_size > self.options.max_output_bytes:
                raise UnsupportedSource("This workbook holds more text than the app allows. "
                                        "Split it into smaller files.")
        elif isinstance(value, float) and not isfinite(value):
            value = "#NUM!"
        self.cell_count += 1
        if self.cell_count > self.options.max_sheet_cells:
            raise UnsupportedSource(f"This workbook has more than {self.options.max_sheet_cells:,} cells. "
                                    "Split it, or delete unused rows and columns.")
        sheet.cells[row, column] = value, number_format
        if font_effects:
            sheet.font_effects[row, column] = font_effects

    def add_formulas(self, sheet, formulas, shared_formulas, array_formulas):
        """Turn the formulas of a sheet into text.

        ``formulas`` is {cell: (tokens, data behind them)}, the other two the same by the first cell of their range.
        """
        for cell, (tokens, extra) in formulas.items():
            try:
                is_shared = tokens[:1] == b"\x01"  # the formula stands at another cell
                if is_shared:
                    first_cell = int.from_bytes(tokens[1:3], "little"), int.from_bytes(tokens[3:5], "little")
                    if first_cell in array_formulas:
                        if first_cell != cell:
                            continue
                        is_shared, (tokens, extra) = False, array_formulas[first_cell]
                        sheet.array_cells.add(cell)
                    else:
                        tokens, extra = shared_formulas[first_cell]
                self.formula_work += len(tokens)
                if self.formula_work > MAX_FORMULA_WORK:
                    raise UnreadableFormula
                text = formula_text(tokens, extra, self.version, self, cell, shared=is_shared)
                self.formula_work += len(text)
                sheet.formulas[cell] = _CONTROL_CHARACTER_PATTERN.sub("", text)
            except (UnreadableFormula, KeyError):
                self.has_unreadable_formula = True


def workbook_to_xlsx(source, folder, options, password=None):
    """Write ``workbook.xlsx`` into ``folder``; returns its path and the warnings, as the router expects it."""
    with source.open("rb") as stream:
        head = stream.read(4)
    is_compound_file = head.startswith(b"\xd0\xcf\x11\xe0")
    is_record_stream = head[:1] == b"\x09" and head[1:2] in b"\0\2\4\x08"  # a BOF record of Excel 2, 3, 4 or later
    if is_compound_file or is_record_stream:
        from .xls_records import BiffWorkbook
        book = BiffWorkbook(source, options, password)
    else:
        book = _XmlWorkbook(source, options)
    if not book.sheets:
        raise UnsupportedSource(DAMAGED_MESSAGE)
    damaged = [sheet.name for sheet in book.sheets if sheet.damaged]
    if damaged:
        book.notes.append("Parts of this workbook are damaged and were left out; check the worksheets: "
                          + ", ".join(damaged))
    if book.has_unreadable_formula:
        book.notes.append("Some formulas could not be read exactly; their cells show the last value only.")
    path = folder / "workbook.xlsx"
    _write_workbook(book, path)
    return path, list(dict.fromkeys(book.notes))


def _write_workbook(book, path):
    """Write an OldWorkbook as .xlsx, with notes about the pictures that had to be left out."""
    import xlsxwriter
    output = xlsxwriter.Workbook(str(path), {"date_1904": book.date1904})
    writer = _SheetWriter(book, output)
    used_names, pages = set(), []
    for index, sheet in enumerate(book.sheets):
        name = _unused_sheet_name(sheet.name, index, used_names)
        used_names.add(name.casefold())
        if sheet.is_chart:
            page = output.add_chartsheet(f"S{index}")
            page.set_chart(writer.build_chart(*next((item[3:] for item in sheet.objects if item[2] == "chart"), [()])))
        else:
            page = output.add_worksheet(f"S{index}")
            writer.write_sheet(page, sheet)
        writer.write_page_texts_and_pictures(page, sheet)
        pages.append((page, name))
        if sheet.state == SHEET_HIDDEN:
            page.hide()
        elif sheet.state != SHEET_VISIBLE:
            page.very_hidden()
    first_visible = next((page for (page, _), sheet in zip(pages, book.sheets) if sheet.state == SHEET_VISIBLE), None)
    if first_visible:
        first_visible.activate()  # else XlsxWriter shows the first of all, also when it is hidden
    # shortcut: private; define_name() refuses names that other programs write.
    for name, text in book.defined_names.items():
        name, text = (_CONTROL_CHARACTER_PATTERN.sub("", part) for part in (name, text))
        output.defined_names.append([name, -1, text, False])
    for page, name in pages:
        page.name = name  # set last: names longer than Excel allows occur, and are kept
    output.close()
    if writer.skipped_pictures:
        book.notes.append(f"{writer.skipped_pictures} picture(s) are damaged, too large, or in a format that cannot "
                          "be shown; their places are marked.")
    if writer.skipped_page_pictures:
        book.notes.append(f"{writer.skipped_page_pictures} picture(s) of page headers, footers or backgrounds are "
                          "damaged, too large, or in a format that cannot be shown.")


def _unused_sheet_name(name, index, used_names):
    """The name of a sheet without the characters Excel forbids, and with a number when it is taken."""
    base = re.sub(r"[\[\]:*?/\\]", "_", _CONTROL_CHARACTER_PATTERN.sub("", name)) or f"Sheet{index + 1}"
    name = base
    while name.casefold() in used_names:
        name = f"{base} ({len(used_names) + 1})"
    return name


def _open_checked_picture(book, content):
    """A stored picture as a stream; raises when a reader of the new workbook could not take it."""
    from PIL import Image
    book.picture_bytes += len(content or b"")
    # The sum is limited, as one picture can stand in thousands of cells.
    if not content or book.picture_bytes > book.options.max_uncompressed_bytes:
        raise ValueError
    Image.open(BytesIO(content)).close()  # a reader of the workbook refuses all of it for one picture that is too large
    return BytesIO(content)


def _build_link(target, place, tip=""):
    """What XlsxWriter needs to write a link just as it is."""
    from xlsxwriter.url import Url, UrlTypes
    url = Url("internal:")
    url._anchor, url._link, url._relationship_link, url._tip = place, place, "#" + place, tip
    if target:
        url._link_type, url._link = UrlTypes.URL, target
        url._relationship_link = Url._escape_url(target)
    return url


class _SheetWriter:
    """Writes the content of OldSheet objects into the sheets of an XlsxWriter workbook."""

    def __init__(self, book, output):
        self.book, self.output = book, output
        self.formats = {}  # (number format, font effects): format object of XlsxWriter
        self.skipped_pictures = self.skipped_page_pictures = 0

    def write_sheet(self, page, sheet):
        page.xls_strmax = 1 << 31  # XML spreadsheets may hold longer texts than Excel
        # The formulas are ready; XlsxWriter would look for new functions in them, slowly.
        page._prepare_formula = lambda formula, *_: formula.removeprefix("=")
        self._write_links(page, sheet)
        self._write_cells(page, sheet)
        _hide_rows_and_columns(page, sheet)
        for (row, column), (author, text) in sheet.comments.items():
            author, text = (_CONTROL_CHARACTER_PATTERN.sub("", part) for part in (author, text))
            page.write_comment(row, column, text, {"author": author})
        # shortcut: private; merge_range() would write every cell again and refuses overlaps.
        page.merge += [(top, left, bottom, right) for top, left, bottom, right in sheet.merged[:MAX_MERGED_RANGES]
                       if top <= bottom < MAX_ROWS and left <= right < MAX_COLUMNS]
        page.validations += sheet.validations  # shortcut: private; data_validation() refuses long texts.
        self._write_objects(page, sheet)

    def _cell_format(self, number_format, value, font_effects=0):
        """The format object for a cell; each one is made once."""
        is_number_without_date = type(value) in (int, float) and not 0 <= value < DATE_SERIAL_LIMIT
        if is_number_without_date and is_date_format(number_format) and not is_timedelta_format(number_format):
            number_format = "General"  # Excel shows ####
        if (number_format, font_effects) not in self.formats:
            self.formats[number_format, font_effects] = self.output.add_format({
                "num_format": _CONTROL_CHARACTER_PATTERN.sub("", number_format),
                "font_strikeout": bool(font_effects & STRIKETHROUGH), "font_script": font_effects & 3})
        return self.formats[number_format, font_effects]

    def _write_links(self, page, sheet):
        """Every filled cell in the range of a link becomes a link; the first link of a cell counts."""
        checked_cells, linked_cells = 0, set()
        for top, bottom, left, right, target, place in sheet.links:
            cells = [(top, left)]
            if (top, left) != (bottom, right) and checked_cells < MAX_LINK_CELL_CHECKS:
                checked_cells += len(sheet.cells)
                cells = [(row, column) for row, column in sheet.cells
                         if top <= row <= bottom and left <= column <= right] or cells
            tip = sheet.link_tips.get((top, bottom, left, right), "")
            target, place, tip = (_CONTROL_CHARACTER_PATTERN.sub("", text) for text in (target, place, tip))
            for row, column in cells:
                if (row, column) in linked_cells:
                    continue
                linked_cells.add((row, column))
                page.write_url(row, column, _build_link(target, place, tip))
                page.write_blank(row, column, None, self._cell_format("General", None))

    def _write_cells(self, page, sheet):
        find_format, font_effects = self._cell_format, sheet.font_effects  # looked up once for a million cells
        for (row, column), (value, number_format) in sheet.cells.items():
            cell_format = find_format(number_format, value, font_effects.get((row, column), 0))
            formula = sheet.formulas.get((row, column))
            if formula is not None:
                if (row, column) in sheet.array_cells:
                    value = str(value).upper() if isinstance(value, bool) else value
                    value = "" if value is None else value
                    page.write_array_formula(row, column, row, column, formula, cell_format, value)
                else:
                    page.write_formula(row, column, "=" + formula, cell_format, "" if value is None else value)
            elif isinstance(value, bool):
                page.write_boolean(row, column, value, cell_format)
            elif isinstance(value, str):
                if value.startswith("<r>"):
                    value += " "  # XlsxWriter would take it for a text with formats
                page.write_string(row, column, sheet.rich_texts.get((row, column), value), cell_format)
            elif value is not None:
                page.write_number(row, column, value, cell_format)

    def _write_objects(self, page, sheet):
        """Charts, pictures, links and texts that lie on the sheet; a text says where a picture is missing."""
        for row, column, kind, content, *details in sheet.objects:
            row, column = min(row, MAX_ROWS - 1), min(column, MAX_COLUMNS - 1)
            if kind == "chart":
                page.insert_chart(row, column, self.build_chart(content, *details))
            elif kind == "picture":
                description = _CONTROL_CHARACTER_PATTERN.sub("", details[0] or "")
                try:
                    image_data = _open_checked_picture(self.book, content)
                    page.insert_image(row, column, "picture", {"image_data": image_data, "description": description})
                except Exception:  # XlsxWriter reads the size and fails in many ways on damaged pictures
                    self.skipped_pictures += 1
                    page.insert_textbox(row, column, f"[Picture not included: {description or 'no description'}]")
            elif kind == "link":
                target, place = (_CONTROL_CHARACTER_PATTERN.sub("", text) for text in (content, *details))
                address = f"{target}#{place}" if target and place else target
                page.insert_textbox(row, column, "", {"url": _build_link(address, place)})
            else:
                text = content.replace("\r\n", "\n").replace("\r", "\n")
                page.insert_textbox(row, column, _CONTROL_CHARACTER_PATTERN.sub("", text))

    def build_chart(self, names, ranges=(), stored_series=()):
        """A chart that carries its texts, its ranges and the numbers that only it has; its kind does not matter."""
        chart = self.output.add_chart({"type": "column"})
        for name, cells in zip_longest(names, [*ranges[:100], None]):  # None: the numbers are not known
            series = {"values": cells or "=" + UNKNOWN_CHART_RANGE, "values_data": [0]}
            if name:
                series["name"] = _CONTROL_CHARACTER_PATTERN.sub("", name).lstrip("=")
            chart.add_series(series)
        for index, (name, categories, values) in enumerate(stored_series):
            # XlsxWriter keeps one list of numbers for every range, so each needs a range of its own.
            chart.add_series({
                "name": _CONTROL_CHARACTER_PATTERN.sub("", name).lstrip("="),
                "categories": f"={STORED_CHART_VALUES_PREFIX}{2 * index + 1}",
                "values": f"={STORED_CHART_VALUES_PREFIX}{2 * index + 2}",
                "categories_data": [text and _CONTROL_CHARACTER_PATTERN.sub("", text) for text in categories],
                "values_data": values})
        return chart

    def write_page_texts_and_pictures(self, page, sheet):
        """The header and footer of the printed page, and the pictures there or behind the cells."""
        # shortcut: private; set_header() leaves out what is longer than 255 characters.
        page.header = _CONTROL_CHARACTER_PATTERN.sub("", sheet.header)
        page.footer = _CONTROL_CHARACTER_PATTERN.sub("", sheet.footer)
        page.header_footer_changed = bool(page.header or page.footer)
        for content in sheet.page_pictures:
            try:
                image_data = _open_checked_picture(self.book, content)
                image = page._image_from_source("picture", {"image_data": image_data})
            except Exception:  # as for the pictures in the sheet
                self.skipped_page_pictures += 1
                continue
            image._header_position, page.has_header_vml = "LH", True
            page.header_images.append(image)


def _hide_rows_and_columns(page, sheet):
    filled_rows = {row for row, _ in sheet.cells}
    last_row = max(filled_rows, default=0)
    hidden_rows = {row for row in sheet.hidden_rows if row <= last_row}
    if len(hidden_rows) > MAX_HIDDEN_ROWS:
        hidden_rows &= filled_rows
    one_empty_row = set(list(sheet.hidden_rows - hidden_rows)[:1])  # one of the others is enough for the warning
    for row in sorted(hidden_rows | one_empty_row):
        page.set_row(row, None, None, {"hidden": True})
    next_column = 0
    for first, last in sorted(sheet.hidden_columns):  # they may overlap, thousands of times in a hostile file
        first, last = max(first, next_column), min(last, MAX_COLUMNS - 1)
        if first <= last:
            page.set_column(first, last, None, None, {"hidden": True})
            next_column = last + 1


# The namespaces of XML Spreadsheet 2003: "ss" and "x".
_SS = "{urn:schemas-microsoft-com:office:spreadsheet}"
_X = "{urn:schemas-microsoft-com:office:excel}"
# The HTML tags in the text of a cell, and the values of VerticalAlign in a style.
_FONT_EFFECT_BY_NAME = {"S": STRIKETHROUGH, "Sup": SUPERSCRIPT, "Sub": SUBSCRIPT,
                        "Superscript": SUPERSCRIPT, "Subscript": SUBSCRIPT}
_NAMED_FORMATS = {
    "General Number": "General", "General Date": "yyyy-mm-dd h:mm", "Long Date": "d mmmm yyyy",
    "Medium Date": "d-mmm-yy", "Short Date": "yyyy-mm-dd", "Long Time": "h:mm:ss", "Medium Time": "h:mm AM/PM",
    "Short Time": "h:mm", "Currency": "$#,##0.00", "Euro Currency": "€#,##0.00", "Fixed": "0.00",
    "Standard": "#,##0.00", "Percent": "0.00%", "Scientific": "0.00E+00",
}


class _XmlWorkbook(OldWorkbook):
    """XML Spreadsheet 2003: Excel's own text format, also a favourite of web applications."""

    def __init__(self, source, options):
        super().__init__(options)
        self.formats = {"Default": ("General", 0)}  # name of a style: (number format, font effects)
        self.sheet = None  # the one that is being read
        self.skips_cells = False  # whether the user does not want this sheet
        self.next_row = self.next_column = 0
        events = etree.iterparse(BytesIO(_read_xml_text(source).encode("utf-8", "replace")), events=("start", "end"),
                                 recover=True, resolve_entities=False, no_network=True, load_dtd=False,
                                 huge_tree=False, remove_comments=True)
        try:
            for event, element in events:
                if event == "start":
                    if element.tag == _SS + "Worksheet":
                        self._start_sheet(element)
                    continue
                read_element = _WORKBOOK_ELEMENT_READERS.get(element.tag)
                if read_element is None and self.sheet is not None:
                    read_element = _SHEET_ELEMENT_READERS.get(element.tag)
                if read_element is not None:
                    read_element(self, element)
        except etree.XMLSyntaxError:
            if not self.sheets:
                raise UnsupportedSource(DAMAGED_MESSAGE) from None
            self.sheets[-1].damaged = True
        if len(events.error_log) and self.sheets:
            self.notes.append("This XML workbook has errors that Excel would reject; "
                              "check the result against its source.")

    def _start_sheet(self, element):
        self.sheet = OldSheet(element.get(_SS + "Name") or f"Sheet{len(self.sheets) + 1}")
        self.sheets.append(self.sheet)
        self.next_row = self.next_column = 0
        self.skips_cells = bool(self.options.sheets) and self.sheet.name not in self.options.sheets

    def _finish_sheet(self, element):
        progress.report(len(self.sheets), len(self.sheets) + 1)
        element.clear()
        self.sheet = None

    def _read_style(self, element):
        number_format, font_effects = self.formats.get(element.get(_SS + "Parent") or "Default", ("General", 0))
        if (format_element := element.find(_SS + "NumberFormat")) is not None:
            number_format = format_element.get(_SS + "Format")
        if (font := element.find(_SS + "Font")) is not None:
            font_effects = _FONT_EFFECT_BY_NAME.get(font.get(_SS + "VerticalAlign"), 0)
            if font.get(_SS + "StrikeThrough") == "1":
                font_effects |= STRIKETHROUGH
        number_format = _NAMED_FORMATS.get(number_format, number_format) or "General"
        self.formats[element.get(_SS + "ID")] = number_format, font_effects

    def _read_date_system(self, _element):
        self.date1904 = True

    def _read_named_range(self, element):
        if element.get(_SS + "Hidden") == "1":
            return
        try:
            formula = (element.get(_SS + "RefersTo") or "").removeprefix("=")
            self.defined_names.setdefault(element.get(_SS + "Name") or "", convert_r1c1_formula(formula, 0, 0))
        except UnreadableFormula:
            pass  # the formula that uses it still names it

    def _read_column(self, element):
        first, last = self._read_span(element, self.next_column)
        self.next_column = last + 1
        if element.get(_SS + "Hidden") == "1" and first < MAX_COLUMNS:
            self.sheet.hidden_columns.append((first, last))

    def _read_row(self, element):
        first, last = self._read_span(element, self.next_row)
        self.next_row = last + 1
        if element.get(_SS + "Hidden") == "1" and self.formula_work < MAX_FORMULA_WORK:
            self.formula_work += last - first
            self.sheet.hidden_rows.update(range(first, min(last + 1, MAX_ROWS)))
        if not self.skips_cells:
            self._read_cells(first, element)
        element.clear()
        while element.getprevious() is not None:  # the rows before it are done: free their memory
            del element.getparent()[0]

    def _read_header(self, element):
        self.sheet.header = element.get(_X + "Data") or ""

    def _read_footer(self, element):
        self.sheet.footer = element.get(_X + "Data") or ""

    def _read_visibility(self, element):
        if element.text == "SheetHidden":
            self.sheet.state = SHEET_HIDDEN
        elif element.text == "SheetVeryHidden":
            self.sheet.state = SHEET_VERY_HIDDEN

    def _read_validation(self, element):
        """The choices and messages of cells that allow only certain values."""
        def child_text(name):
            return (element.findtext(_X + name) or "").strip()

        areas = []
        try:
            for part in child_text("Range").split(","):
                corners = [(_parse_count(row, 1) - 1, _parse_count(column, 1) - 1)
                           for row, column in re.findall(r"R(\d+)C(\d+)", part)]
                if corners:
                    areas.append((*corners[0], *corners[-1]))
            first_cell = areas[0][:2] if areas else (0, 0)
            source = ""
            if child_text("Type") == "List":
                source = child_text("CellRangeList") or child_text("Value")
            is_list_of_texts = "," in source and "(" not in source
            if source and not source.startswith('"') and not is_list_of_texts:
                source = convert_r1c1_formula(source.removeprefix("="), *first_cell)
        except UnreadableFormula:
            source, self.has_unreadable_formula = "", True
        if "," in source and "(" not in source and not source.startswith('"'):
            source = f'"{source}"'
        input_message = error_message = ()
        if element.find(_X + "InputHide") is None:
            input_message = child_text("InputTitle"), child_text("InputMessage")
        if element.find(_X + "ErrorHide") is None:
            error_message = child_text("ErrorTitle"), child_text("ErrorMessage")
        self.sheet.add_validation(areas, source, input_message, error_message)

    @staticmethod
    def _read_span(element, position):
        """First and last row or column of an element, from its Index (counted from 1) and Span."""
        first = _parse_count(element.get(_SS + "Index"), position + 1) - 1
        return first, first + _parse_count(element.get(_SS + "Span"), 0)

    def _read_cells(self, row, row_element):
        column = 0
        for cell in row_element.iterchildren(_SS + "Cell"):
            column = _parse_count(cell.get(_SS + "Index"), column + 1) - 1
            self._read_cell_content(row, column, cell)
            if row < MAX_ROWS and column < MAX_COLUMNS:
                self._read_comment_and_link(row, column, cell)
            columns_across = _parse_count(cell.get(_SS + "MergeAcross"), 0)
            rows_down = _parse_count(cell.get(_SS + "MergeDown"), 0)
            if columns_across or rows_down:
                self.sheet.merged.append((row, column, row + rows_down, column + columns_across))
            column += 1 + columns_across

    def _read_cell_content(self, row, column, cell):
        sheet, data, formula = self.sheet, cell.find(_SS + "Data"), cell.get(_SS + "Formula")
        number_format, font_effects = self.formats.get(cell.get(_SS + "StyleID") or "Default", ("General", 0))
        value = None if data is None else self._parse_value(data)
        is_date = type(value) is float and data.get(_SS + "Type") == "DateTime"
        if is_date and not is_date_format(number_format):
            # Programs often forget the format, and the number alone says nothing.
            number_format = "yyyy-mm-dd" if value == int(value) else "yyyy-mm-dd hh:mm:ss"
        if value not in (None, "") or formula:
            self.add_cell(sheet, row, column, value, number_format, font_effects)
            if isinstance(value, str) and len(data):  # a text with HTML tags
                rich_text = rich_text_xml(self._split_by_tags(data, font_effects))
                if rich_text and (row, column) in sheet.cells:
                    sheet.rich_texts[row, column] = rich_text
        if formula and (row, column) in sheet.cells:
            try:
                formula_without_sign = _CONTROL_CHARACTER_PATTERN.sub("", formula.removeprefix("="))
                sheet.formulas[row, column] = convert_r1c1_formula(formula_without_sign, row, column)
                self.formula_work += len(formula)
                if cell.get(_SS + "ArrayRange"):
                    sheet.array_cells.add((row, column))
            except UnreadableFormula:
                self.has_unreadable_formula = True

    def _read_comment_and_link(self, row, column, cell):
        sheet, comment, link = self.sheet, cell.find(_SS + "Comment"), cell.get(_SS + "HRef")
        if comment is not None:
            text = "".join(comment.itertext()).strip()
            sheet.comments[row, column] = comment.get(_SS + "Author") or "", text
        if link:
            target, _, place = link.partition("#")
            sheet.links.append((row, row, column, column, target, place))
            sheet.link_tips[row, row, column, column] = cell.get(_X + "HRefScreenTip") or ""

    def _split_by_tags(self, node, font_effects, outer_effects=0, depth=0):
        """The (text, font effects) parts of a text in HTML.

        ``font_effects`` is that of the text outside the tags of ``node``, ``outer_effects`` only what tags around add.
        """
        is_too_deep = depth >= 50
        yield "".join(node.itertext()) if is_too_deep else node.text or "", font_effects
        for child in () if is_too_deep else node:
            effects = outer_effects | _FONT_EFFECT_BY_NAME.get(etree.QName(child).localname, 0)
            yield from self._split_by_tags(child, effects, effects, depth + 1)
            yield child.tail or "", font_effects

    def _parse_value(self, data):
        """The value of a cell: a number, truth value or text; a date as the day number of Excel."""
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


def _read_xml_text(source):
    """The text of an XML workbook, mended so that the parser can read it."""
    data = source.read_bytes()
    try:
        text = decode_text(data, "auto", declared_encoding(data, XML_ENCODING_PATTERN))[0]
    except ValueError as exc:
        raise UnsupportedSource(DAMAGED_MESSAGE) from exc
    # A wrong encoding would stop the parser, and a lone "&" would vanish: both are common in exports.
    return re.sub(r"&(?!#?\w{1,32};)", "&amp;", re.sub(r"^\s*<\?xml[^>]*>", "", text))


_WORKBOOK_ELEMENT_READERS = {
    _SS + "Style": _XmlWorkbook._read_style,
    _X + "Date1904": _XmlWorkbook._read_date_system,
    _SS + "NamedRange": _XmlWorkbook._read_named_range,
}
_SHEET_ELEMENT_READERS = {
    _SS + "Column": _XmlWorkbook._read_column,
    _SS + "Row": _XmlWorkbook._read_row,
    _X + "Header": _XmlWorkbook._read_header,
    _X + "Footer": _XmlWorkbook._read_footer,
    _X + "DataValidation": _XmlWorkbook._read_validation,
    _X + "Visible": _XmlWorkbook._read_visibility,
    _SS + "Worksheet": _XmlWorkbook._finish_sheet,
}


def _parse_count(text, default):
    """A count from the file, never negative and never beyond the sheet."""
    return min(int(text), MAX_ROWS) if text and text.isascii() and text.isdigit() and len(text) < 10 else default
