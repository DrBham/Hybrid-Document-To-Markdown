"""Read .xls workbooks of Excel 2 to 2003: a stream of BIFF records (MS-XLS) with OfficeArt drawings (MS-ODRAW).

``BiffWorkbook`` fills the sheets that legacy_excel then writes as a plain .xlsx file.
"""
from functools import lru_cache
import re
from struct import error as StructError, iter_unpack, unpack_from
import zlib

from ..core import progress
from ..core.models import UnsupportedSource
from ..core.markdown_escaping import description_without_path
from ..embedded_media.picture_formats import MAX_UNZIPPED_BYTES, convert_to_png
from .cell_format import format_number
from .excel_formulas import ERROR_VALUES, UnreadableFormula, formula_text, readable_defined_name, sheet_prefix
from .legacy_excel import (
    DAMAGED_DATA_ERRORS, NUMBER_FORMATS, SHEET_VISIBLE, STRIKETHROUGH, OldSheet, OldWorkbook, rich_text_xml,
    split_by_font)
from .office_crypto import decrypt_rc4_blocks, rc4_key_function, xor_obfuscation_key
from .office_package import DAMAGED_MESSAGE, open_compound_file
from .worksheets import MAX_CHART_COLUMNS, MAX_CHART_ROWS, parse_cell_range

_DAMAGED_RECORD_ERRORS = (StructError, *DAMAGED_DATA_ERRORS)

# Kinds of records. The versions of the format may use different numbers for the same record: those stand in a set.
_BOF_RECORDS = {0x009, 0x209, 0x409, 0x809}  # the beginning of a workbook, sheet or chart
_RECORD_EOF = 0x0A
_CONTINUE_RECORD_START = b"\x3c\0"  # a record that only goes on with the one before it
# Of the whole workbook
_RECORD_ENCRYPTION = 0x2F
_RECORD_CODE_PAGE = 0x42
_RECORD_DATE_MODE = 0x22
_RECORD_SHEET = 0x85
_RECORD_SHEET_EXCEL_4 = 0x8F
_FONT_RECORDS = {0x31, 0x231}
_RECORD_SHARED_TEXTS = 0xFC
_RECORD_NUMBER_FORMAT = 0x41E
_RECORD_NUMBER_FORMAT_OLD = 0x1E
_RECORD_CELL_STYLE = 0xE0
_RECORD_CELL_STYLE_EXCEL_2 = 0x43
_CELL_STYLE_RECORDS = {_RECORD_CELL_STYLE, _RECORD_CELL_STYLE_EXCEL_2, 0x243, 0x443}
_NAME_RECORDS = {0x18, 0x218}
_RECORD_LINKED_BOOK = 0x1AE
_RECORD_SHEET_REFERENCES = 0x17
_RECORD_EXTERNAL_NAME = 0x23
_RECORD_PICTURES = 0xEB
_RECORD_PAGE_DRAWING = 0x866  # the pictures of headers and footers; in a sheet the shapes that show them
# Of a sheet: its cells
_RECORD_SHARED_TEXT_CELL = 0xFD
_RECORD_RK_CELL = 0x27E
_RECORD_RK_CELLS = 0xBD  # several cells of a row
_FORMULA_RECORDS = {0x06, 0x206, 0x406}
_NUMBER_RECORDS = {0x203, 0x03}
_RECORD_INTEGER_CELL = 0x02
_BOOLEAN_OR_ERROR_RECORDS = {0x205, 0x05}
_TEXT_RECORDS = {0x204, 0x04, 0xD6}
_CELL_RECORDS = {*_FORMULA_RECORDS, *_NUMBER_RECORDS, _RECORD_INTEGER_CELL, *_BOOLEAN_OR_ERROR_RECORDS,
                 *_TEXT_RECORDS}
_FORMULA_TEXT_RECORDS = {0x207, 0x07}  # the result of the formula before it
# Of a sheet: everything else
_RECORD_SHARED_FORMULA, _RECORD_SHARED_FORMULA_OLD = 0x4BC, 0xBC
_RECORD_ARRAY_FORMULA, _RECORD_ARRAY_FORMULA_OLD = 0x221, 0x21
_RECORD_ROW = 0x208
_RECORD_COLUMNS = 0x7D
_RECORD_MERGED_CELLS = 0xE5
_RECORD_LINK = 0x1B8
_RECORD_LINK_TIP = 0x800
_RECORD_DRAWING = 0xEC
_RECORD_OBJECT = 0x5D
_RECORD_TEXT_BOX = 0x1B6
_RECORD_OBJECT_PICTURE = 0x7F
_RECORD_HEADER, _RECORD_FOOTER = 0x14, 0x15
_RECORD_BACKGROUND_PICTURE = 0xE9
_RECORD_NOTE = 0x1C
_RECORD_VALIDATION = 0x1BE
_CHART_SHEET_PAGE_RECORDS = {_RECORD_HEADER, _RECORD_FOOTER, _RECORD_PAGE_DRAWING}  # of a sheet that is a chart
# Of a chart
_RECORD_CHART_BEGIN, _RECORD_CHART_END = 0x1033, 0x1034  # around the details of the record before
_RECORD_CHART_SERIES = 0x1003
_RECORD_CHART_TEXT = 0x1025
_RECORD_CHART_STRING = 0x100D
_RECORD_CHART_TEXT_TARGET = 0x1027
_RECORD_CHART_SOURCE = 0x1051
_RECORD_CHART_STORED_PART = 0x1065
_RECORD_CHART_NUMBER, _RECORD_CHART_LABEL = 0x203, 0x204

# Records that are never encrypted: BOF, encryption, INTERFACEHDR, USREXCL, FILELOCK, RRDINFO, RRDHEAD.
_UNENCRYPTED_RECORDS = {0x809, _RECORD_ENCRYPTION, 0xE1, 0x194, 0x195, 0x196, 0x138}
_SUBSTREAM_CHART = 0x20  # in the BOF record
_SHEET_FORM_CHART, _SHEET_FORM_MACRO_CODE = 2, 6

_CODE_PAGES = {367: "ascii", 1200: "utf-16-le", 10000: "mac-roman", 32768: "mac-roman", 32769: "cp1252"}
_BUILTIN_NAMES = ("Consolidate_Area Auto_Open Auto_Close Extract Database Criteria Print_Area Print_Titles Recorder "
                  "Data_Form Auto_Activate Auto_Deactivate Sheet_Title _FilterDatabase").split()

# Kinds of objects on a sheet
_OBJECT_CHART, _OBJECT_TEXT_BOX, _OBJECT_BUTTON, _OBJECT_NOTE = 5, 6, 7, 0x19
_CHECKABLE_OBJECTS = {11, 12}  # a check box and an option button
_LIST_OBJECTS = {18, 20}  # a list box and a drop-down
_OBJECT_PART_CHECK_STATE, _OBJECT_PART_LIST = 0x12, 0x13
_UNCHECKED_MARK, _MARK_BY_CHECK_STATE = "\u2610 ", {1: "\u2611 ", 2: "\u2612 "}

# What a text or a source of a chart belongs to
_CHART_TITLE = 1
_AXIS_ORDER = {3: 0, 2: 1, 7: 2}  # category, value, series axis: the order of an .xlsx chart
_CHART_VALUES, _CHART_CATEGORIES = 1, 2

# Kinds of OfficeArt records and the properties of a shape
_ART_ALL_PICTURES, _ART_PICTURE_STORE, _ART_STORED_PICTURE = 0xF000, 0xF001, 0xF007
_ART_DRAWING, _ART_SHAPE_GROUP, _ART_SHAPE = 0xF002, 0xF003, 0xF004
_ART_ANCHOR, _ART_CLIENT_DATA = 0xF010, 0xF011
_ART_PROPERTY_RECORDS = {0xF00B, 0xF122}
_ART_METAFILES = {0xF01A, 0xF01B}  # EMF and WMF
_ART_JPEG_OR_PNG = {0xF01D, 0xF02A, 0xF01E}
_ART_DIB_OR_TIFF = {0xF01F, 0xF029}
_PROPERTY_PICTURE, _PROPERTY_DESCRIPTION, _PROPERTY_LINK, _PROPERTY_VISIBILITY = 0x104, 0x381, 0x382, 0x3BF
_HIDDEN_FLAGS = 0x20002  # "hidden" and the flag that says that it counts
_MAX_GROUP_DEPTH = 60

# Flags of a hyperlink (MS-OSHARED 2.3.7.1)
_LINK_HAS_ADDRESS, _LINK_HAS_PLACE, _LINK_HAS_DISPLAY_TEXT, _LINK_HAS_FRAME = 0x01, 0x08, 0x10, 0x80
_LINK_ADDRESS_IS_TEXT = 0x101


def rk_number(raw):
    """A number squeezed into 30 bits: a whole number or the top of a double, maybe times 100."""
    if raw & 2:
        value = (raw - (raw >> 31 << 32)) >> 2
    else:
        value = unpack_from("<d", bytes(4) + (raw & 0xFFFFFFFC).to_bytes(4, "little"))[0]
    return value / 100 if raw & 1 else value


def _read_records(data, position=0):
    """(kind, body, bodies of the CONTINUE records after it, offset of the next record) of every record."""
    size = len(data)
    while position + 4 <= size:
        kind, length = unpack_from("<HH", data, position)
        start, position = position + 4, position + 4 + length
        continued = []
        while data[position:position + 2] == _CONTINUE_RECORD_START and position + 4 <= size:
            end = position + 4 + int.from_bytes(data[position + 2:position + 4], "little")
            continued.append(data[position + 4:end])
            position = end
        yield kind, data[start:start + length], continued, position


def _read_areas(body, offset):
    """A list of cell ranges with its length in front: [(first row, first column, last row, last column)]."""
    numbers = unpack_from(f"<{unpack_from('<H', body, offset)[0] * 4}H", body, offset + 2)
    return list(zip(numbers[::4], numbers[2::4], numbers[1::4], numbers[3::4]))


def _decrypt_stream(data, body, version, password):
    """The stream of an encrypted workbook as Excel reads it once it has the password.

    ``body`` is the encryption record, which names the method and holds the key data.
    """
    if version < 8 or body[:2] == b"\0\0":  # the old method: each byte is changed with one of 16 key bytes
        key_offset = 0 if version < 8 else 2
        key, check = body[key_offset:key_offset + 2], unpack_from("<H", body, key_offset + 2)[0]
        plain_values = [[(value ^ byte) << 3 & 255 | (value ^ byte) >> 5 for value in range(256)]
                        for byte in xor_obfuscation_key(password, key, check)]

        def decrypt(start, clear_size, content):
            first = start + len(content) + 2 * clear_size  # the key turns with the end of the whole record
            return bytes(plain_values[(first + index) & 15][value] for index, value in enumerate(content))
    else:
        decrypted = decrypt_rc4_blocks(data, 1024, rc4_key_function(body[2:], password))

        def decrypt(start, clear_size, content):
            return decrypted[start + clear_size:start + clear_size + len(content)]

    result, position = bytearray(), 0
    while position + 4 <= len(data):
        kind, length = unpack_from("<HH", data, position)
        content = data[position + 4:position + 4 + length]
        clear_size = 0  # so many bytes at the beginning are not encrypted
        if kind in _UNENCRYPTED_RECORDS:
            clear_size = len(content)
        elif kind == _RECORD_SHEET:
            clear_size = 4
        # A decrypted copy must not say that it is encrypted: the kind of that record becomes an unknown one.
        result += b"\xff\xff" if kind == _RECORD_ENCRYPTION else data[position:position + 2]
        result += data[position + 2:position + 4]
        result += content[:clear_size] + decrypt(position + 4, clear_size, content[clear_size:])
        position += 4 + length
    return bytes(result)


class _RecordTextReader:
    """Reads texts that go on over the ends of records; in each new record a flag tells the width of its characters."""

    def __init__(self, records, position):
        self.records, self.record_index, self.position = records, 0, position

    def read_bytes(self, count):
        output = b""
        while True:
            part = self.records[self.record_index][self.position:self.position + count - len(output)]
            self.position += len(part)
            output += part
            if len(output) == count:
                return output
            self._next_record()

    def _next_record(self):
        self.record_index, self.position = self.record_index + 1, 0

    def read_chars(self, count, is_wide):
        """A text of ``count`` characters, each in one byte or, when it is wide, in two."""
        output = b""
        while count:
            record = self.records[self.record_index]
            size = min(count << is_wide, len(record) - self.position >> is_wide << is_wide)
            part = record[self.position:self.position + size]
            self.position += size
            output += part if is_wide else part.decode("latin-1").encode("utf-16-le")
            count -= size >> is_wide
            if count:
                self._next_record()
                is_wide = self.records[self.record_index][0] & 1
                self.position = 1
        return output.decode("utf-16-le", "replace")

    def read_text(self):
        """(text, its font runs) of the table of shared texts.

        In the file: count of characters, flags, sizes of the font runs and the phonetic data, characters, these two.
        Written for speed: a workbook may have a million texts, and most of them stand in one record.
        """
        record, position = self.records[self.record_index], self.position
        if position + 3 > len(record):
            header = self.read_bytes(3)
        else:
            header = record[position:position + 3]
            self.position += 3
        count, flags = header[0] | header[1] << 8, header[2]
        runs_size = 4 * int.from_bytes(self.read_bytes(2), "little") if flags & 8 else 0
        phonetic_size = int.from_bytes(self.read_bytes(4), "little") if flags & 4 else 0
        record, position = self.records[self.record_index], self.position
        end = position + (count << (flags & 1))
        if end <= len(record):
            text = record[position:end].decode("utf-16-le" if flags & 1 else "latin-1", "replace")
            self.position = end
        else:
            text = self.read_chars(count, flags & 1)
        font_runs = self.read_bytes(runs_size)
        while phonetic_size:
            left = len(self.records[self.record_index]) - self.position
            if phonetic_size <= left:
                self.position += phonetic_size
                break
            phonetic_size -= left
            self._next_record()
        return text, font_runs


def _read_shapes(data):
    """Every shape of an OfficeArt drawing as a dict.

    "anchor": (row, column) or None, "picture": number of a stored picture from 1 or 0, "alt": its description,
    "link": bytes of a hyperlink, "hidden", "end": offset where its client data ends, which tells its object record.
    """
    shapes = []
    unfinished = [(0, len(data), None, None)]  # (offset, end, group, shape) of the containers around the current one
    while unfinished:
        position, end, group, shape = unfinished.pop()
        while position + 8 <= end:
            flags, kind, length = unpack_from("<HHI", data, position)
            position += 8
            record_end = min(position + length, end)
            is_container = kind in (_ART_DRAWING, _ART_SHAPE_GROUP, _ART_SHAPE) or flags & 15 == 15
            if is_container:
                if len(unfinished) > _MAX_GROUP_DEPTH:
                    break
                unfinished.append((record_end, end, group, shape))
                if kind == _ART_SHAPE_GROUP:
                    group, shape = {"anchor": group and group["anchor"]}, None
                elif kind == _ART_SHAPE:
                    shape = {"anchor": group and group["anchor"], "picture": 0, "alt": "", "link": b"",
                             "hidden": False, "end": 0}
                    shapes.append(shape)
                end = record_end
                continue
            if shape is not None:
                if kind == _ART_ANCHOR and length >= 8:
                    _, column, _, row = unpack_from("<4H", data, position)
                    shape["anchor"] = row, column
                    if group is not None and group["anchor"] is None:
                        group["anchor"] = row, column
                elif kind in _ART_PROPERTY_RECORDS:
                    _read_shape_properties(data[position:record_end], flags >> 4, shape)
                elif kind == _ART_CLIENT_DATA:
                    shape["end"] = record_end
            position = record_end
    return shapes


def _read_shape_properties(data, count, shape):
    """Put the properties that matter into ``shape``; long values stand one after the other behind the table."""
    count = min(count, len(data) // 6)
    value_offset = 6 * count
    for index in range(count):
        name, value = unpack_from("<HI", data, 6 * index)
        content = b""
        if name & 0x8000:  # the value is the size of a long one
            content = data[value_offset:value_offset + value]
            value_offset += len(content)
        name &= 0x3FFF
        if name == _PROPERTY_PICTURE:
            shape["picture"] = value
        elif name == _PROPERTY_DESCRIPTION:
            shape["alt"] = content.decode("utf-16-le", "replace").strip("\0")
        elif name == _PROPERTY_LINK:
            shape["link"] = content
        elif name == _PROPERTY_VISIBILITY:
            shape["hidden"] = value & _HIDDEN_FLAGS == _HIDDEN_FLAGS


def _read_stored_pictures(data):
    """The stored pictures of the workbook, in the order in which shapes count them."""
    pictures, position, end = [], 0, len(data)
    while position + 8 <= end:
        _, kind, length = unpack_from("<HHI", data, position)
        position += 8
        if kind in (_ART_ALL_PICTURES, _ART_PICTURE_STORE):
            continue  # the pictures stand inside
        if kind == _ART_STORED_PICTURE:
            name_size = data[position + 33] if position + 33 < end else 0
            pictures.append(data[position + 36 + name_size:position + length])
        position += length
    return pictures


@lru_cache(maxsize=64)
def _extract_picture(data):
    """A stored picture as PNG or JPEG; None when it cannot be shown."""
    if len(data) < 8:
        return None
    flags, kind = unpack_from("<HH", data)
    start = 8 + (32 if flags >> 4 & 1 else 16)  # behind one or two checksums
    if kind in _ART_METAFILES:
        content = data[start + 34:]
        is_compressed = data[start + 32:start + 33] == b"\0"
        if is_compressed:
            try:
                content = zlib.decompressobj().decompress(content, MAX_UNZIPPED_BYTES)
            except zlib.error:
                return None
        return convert_to_png(content)
    content = data[start + 1:]
    if kind in _ART_JPEG_OR_PNG:
        return content
    return convert_to_png(content) if kind in _ART_DIB_OR_TIFF else None


class _ChartReader:
    """Collects the texts of a chart, the cells it shows, and the numbers that only the chart has."""

    def __init__(self, book):
        self.book = book
        self.open_blocks = []  # [kind of the record before BEGIN, its text, what the text belongs to]
        self.last_kind = 0
        self.titles, self.named_series, self.axis_titles, self.other_texts = [], [], [], []
        self.ranges = []  # the cells of categories and values, as formulas
        self.series_names = []  # of every series, in order; "" for one without a name
        self.series_without_cells = set()  # indexes of series whose values no reader sees in a sheet
        self.category_formats = {}  # index of a series: the number format of its categories
        self.stored_part = 0
        self.stored_values = {}  # (_CHART_VALUES or _CHART_CATEGORIES, index of a series): {point: value}

    def read(self, kind, body, continued):
        """Take what matters from the next record of the chart."""
        if kind == _RECORD_CHART_BEGIN:
            self.open_blocks.append([self.last_kind, "", 0])
        elif kind == _RECORD_CHART_END and self.open_blocks:
            self._finish_block(*self.open_blocks.pop())
        elif kind == _RECORD_CHART_STORED_PART:
            self.stored_part = unpack_from("<H", body)[0]
        elif (self.stored_part in (_CHART_VALUES, _CHART_CATEGORIES)
              and kind in (_RECORD_CHART_NUMBER, _RECORD_CHART_LABEL)):
            point, series = unpack_from("<HH", body)
            if point <= MAX_CHART_ROWS:
                values = self.stored_values.setdefault((self.stored_part, series), {})
                is_number = kind == _RECORD_CHART_NUMBER
                values[point] = unpack_from("<d", body, 6)[0] if is_number else self.book.read_text(body, 6, 2)[0]
        elif kind == _RECORD_TEXT_BOX and continued and unpack_from("<H", body, 10)[0]:
            self.other_texts.append(_read_box_text(body, continued)[0].strip())
        elif kind == _RECORD_CHART_STRING and self.open_blocks and not self.open_blocks[-1][1]:
            self.open_blocks[-1][1] = self.book.read_text(body, 2, 1)[0]
        elif kind == _RECORD_CHART_TEXT_TARGET and self.open_blocks:
            self.open_blocks[-1][2] = unpack_from("<H", body)[0]
        elif kind == _RECORD_CHART_SOURCE and len(body) > 7 and body[0] in (_CHART_VALUES, _CHART_CATEGORIES):
            self._read_source(body)
        self.last_kind = kind

    def _finish_block(self, kind, text, text_target):
        if kind == _RECORD_CHART_SERIES:
            self.series_names.append(text)
            if text:
                self.named_series.append(text)
        elif text and kind == _RECORD_CHART_TEXT:
            if text_target in _AXIS_ORDER:
                self.axis_titles.append((_AXIS_ORDER[text_target], text))
            elif text_target == _CHART_TITLE:
                self.titles.append(text)
            else:  # a label that somebody typed
                self.other_texts.append(text)

    def _read_source(self, body):
        """Where the values or the categories of the current series stand."""
        part, source_kind, _, format_number_id, size = unpack_from("<BBHHH", body)
        series, cells = len(self.series_names), ""
        try:
            if source_kind == 2:  # a formula
                formula = formula_text(body[8:8 + size], b"", self.book.version, self.book, (0, 0))
                cells = "=" + formula.lstrip("=")
        except UnreadableFormula:
            pass
        if part == _CHART_CATEGORIES:
            self.category_formats[series] = self.book.number_formats.get(format_number_id, "General")
        elif not cells or "#REF!" in cells or any(
                area.strip("=(").rpartition("!")[0] not in self.book.visible_sheet_names for area in cells.split(",")):
            self.series_without_cells.add(series)
        if cells and cells not in self.ranges:
            goes_before_values = part == _CHART_CATEGORIES and bool(self.ranges)  # as in an .xlsx
            self.ranges.insert(len(self.ranges) - goes_before_values, cells)

    def stored_series(self):
        """[(name, categories, values)] of the series whose numbers stand nowhere but in the chart."""
        book, found = self.book, []
        for series in sorted(self.series_without_cells & set(range(len(self.series_names)))):
            values = self.stored_values.get((_CHART_VALUES, series), {})
            categories = self.stored_values.get((_CHART_CATEGORIES, series), {})
            if not any(type(value) is float for value in values.values()):
                continue
            count = max((*values, *categories)) + 1
            number_format = self.category_formats.get(series, "General")
            book.cell_count += count  # a few bytes can ask for a thousand rows
            if len(found) > MAX_CHART_COLUMNS or book.cell_count > book.options.max_sheet_cells:
                book.notes.append("This workbook has more numbers in its charts than the app allows; "
                                  "some are left out.")
                break
            shown_categories = [format_number(value, number_format) if type(value) is float else value
                                for value in map(categories.get, range(count))]
            numbers = [value if type(value) is float else None for value in map(values.get, range(count))]
            found.append((self.series_names[series], shown_categories, numbers))
        return found

    def texts(self):
        """The texts in the order an .xlsx chart holds them: title, series, axis titles, others."""
        axis_titles = [text for _, text in sorted(self.axis_titles)]
        other_texts = [text for text in self.other_texts if re.search(r"\w", text)]
        return list(dict.fromkeys(self.titles + self.named_series + axis_titles + other_texts))


def _read_box_text(body, continued):
    """The text of a box, and the index of the last CONTINUE record that holds a part of it."""
    reader = _RecordTextReader(continued, 1)
    return reader.read_chars(unpack_from("<H", body, 10)[0], continued[0][0] & 1), reader.record_index


class BiffWorkbook(OldWorkbook):
    """A workbook of Excel 2 to 2003 with the cells of the sheets that the user wants."""

    def __init__(self, source, options, password=None):
        super().__init__(options)
        self.data, self.password = self._read_stream(source), password
        if len(self.data) < 8 or unpack_from("<H", self.data)[0] not in _BOF_RECORDS:
            raise UnsupportedSource(DAMAGED_MESSAGE)
        bof_kind, _, version, _ = unpack_from("<4H", self.data)
        self.version = {0x009: 2, 0x209: 3, 0x409: 4}.get(bof_kind) or (
            8 if version >= 0x600 else 5 if version >= 0x500 else 2)
        self.encoding = "cp1252"
        self.sheet_offsets = []  # where the records of each sheet start
        self.shared_texts = []
        self.font_runs = {}  # index of a shared text: where another font begins
        self.rich_text_cache = {}  # (index of a shared text, font effects of its cell): its .xlsx form or None
        self.number_formats = dict(NUMBER_FORMATS) if self.version >= 5 else {}  # by their number
        self.font_effects = []  # of each font
        self.style_formats, self.style_fonts = [], []  # of each cell style: the numbers of its number format and font
        self.names = []  # all defined names in their order, which formulas count from 1
        self.visible_name_tokens = {}  # index of a name that users see: the formula it stands for
        self.linked_books = []  # [file name, sheet names, defined names]; "" is this workbook, None an add-in
        self.sheet_references = []  # version 8: (index of a linked book, first sheet, last sheet), before: texts
        # The data of all pictures first, which is split into the single ones when it is complete.
        self.pictures, self.page_pictures = bytearray(), bytearray()

        self._read_globals(source.stem)
        self.number_formats = {number: self.number_formats.get(number) or "General"
                               for number in {*self.number_formats, *self.style_formats}}
        self.pictures = _read_stored_pictures(bytes(self.pictures))
        self.page_pictures = _read_stored_pictures(bytes(self.page_pictures))
        self.visible_sheet_names = {sheet_prefix(sheet.name)[:-1] for sheet in self.sheets if self.is_wanted(sheet)}
        for index, tokens in self.visible_name_tokens.items():
            try:
                text = formula_text(tokens, b"", self.version, self, (0, 0))
                self.defined_names.setdefault(self.names[index], text)
            except UnreadableFormula:
                pass  # the formula that uses it still names it
        for index, (sheet, offset) in enumerate(zip(self.sheets, self.sheet_offsets)):
            if self.is_wanted(sheet):
                if offset + 4 > len(self.data) or unpack_from("<H", self.data, offset)[0] not in _BOF_RECORDS:
                    sheet.damaged = True
                else:
                    _SheetReader(self, sheet).read(offset)
            progress.report(index + 1, len(self.sheets) + 1)

    def _read_stream(self, source):
        """The records of the workbook: the whole file of an old version, later a stream in a compound file."""
        with source.open("rb") as stream:
            if stream.read(1) == b"\x09":
                stream.seek(0)
                return stream.read()
        try:
            with open_compound_file(str(source)) as container:
                entries = {"/".join(entry).lower(): entry for entry in container.listdir()}
                embedded = {entry[0] for entry in container.listdir() if entry[0].upper().startswith("MBD")}
                if embedded:
                    self.notes.append(f"{len(embedded)} file(s) embedded in this workbook are shown only as their "
                                      "picture; open them in Excel to read them.")
                return container.openstream(entries.get("workbook") or entries["book"]).read()
        except (OSError, LookupError, *DAMAGED_DATA_ERRORS) as exc:
            raise UnsupportedSource(DAMAGED_MESSAGE) from exc

    def read_text(self, data, position, length_size):
        """A text with its length in front, which takes ``length_size`` bytes, and where it ends."""
        count = int.from_bytes(data[position:position + length_size], "little")
        position += length_size
        if self.version < 8:
            end = position + count
            if end > len(data):
                raise ValueError
            return data[position:end].decode(self.encoding, "replace"), end
        flags = data[position]
        position += 1 + (2 if flags & 8 else 0) + (4 if flags & 4 else 0)
        end = position + (count << (flags & 1))
        if end > len(data):
            raise ValueError
        return data[position:end].decode("utf-16-le" if flags & 1 else "latin-1", "replace"), end

    def read_long_text(self, body, continued):
        """A text of its own record that may go on in CONTINUE records."""
        if self.version < 8 or not continued:
            return self.read_text(body + b"".join(continued), 0, 1 if self.version == 2 else 2)[0]
        return _RecordTextReader([body, *continued], 3).read_chars(unpack_from("<H", body)[0], body[2] & 1)

    def cell_style(self, style):
        """(number format, font effects) of a cell style."""
        font = self.style_fonts[style] if style < len(self.style_fonts) else 0
        return (self.number_formats.get(self.style_formats[style], "General")
                if style < len(self.style_formats) else "General",
                self.font_effects[font] if font < len(self.font_effects) else 0)

    def _read_globals(self, name):
        """Everything that belongs to the whole workbook; ``name`` is for the only sheet of a file without one."""
        depth = 0
        if self.version < 5 and unpack_from("<H", self.data, 6)[0] != 0x100:  # one sheet, no workbook around it
            self._add_sheet(OldSheet(name), 0)
        for kind, body, continued, next_offset in _read_records(self.data):
            try:
                if kind == _RECORD_ENCRYPTION:
                    self.data = _decrypt_stream(self.data, body, self.version, self.password)
                    self.sheets.clear()
                    self.sheet_offsets.clear()
                    self._read_globals(name)
                    return
                if kind in _BOF_RECORDS:
                    depth += 1
                elif kind == _RECORD_EOF:
                    depth -= 1
                    if depth <= 0:
                        break
                elif kind == _RECORD_SHEET_EXCEL_4:  # its sheets stand one after the other in the workbook
                    self._add_sheet(OldSheet(body[5:5 + body[4]].decode(self.encoding, "replace")), next_offset)
                else:
                    self._read_global_record(kind, body, continued)
            except _DAMAGED_RECORD_ERRORS as exc:
                if isinstance(exc, UnsupportedSource):
                    raise
                if kind == _RECORD_ENCRYPTION:  # nothing after it can be read
                    raise UnsupportedSource(DAMAGED_MESSAGE) from exc
                self.notes.append("A part of this workbook is damaged and was left out.")

    def _read_global_record(self, kind, body, continued):
        if kind == _RECORD_CODE_PAGE:
            self._read_code_page(body)
        elif kind == _RECORD_DATE_MODE:
            self.date1904 = body[0] == 1
        elif kind == _RECORD_SHEET:
            offset, state, form = unpack_from("<IBB", body)
            if form != _SHEET_FORM_MACRO_CODE:  # that is not a sheet but a page of old macro code
                title = self.read_text(body, 6, 1)[0]
                state = state & 3 if state & 3 < 3 else SHEET_VISIBLE
                self._add_sheet(OldSheet(title, state, form == _SHEET_FORM_CHART), offset)
        elif kind in _FONT_RECORDS:
            # The flag for struck out text, and 1 for a raised or 2 for a lowered one: the values of the font effects.
            self.font_effects.append(body[2] & STRIKETHROUGH | (body[8] & 3 if self.version >= 5 else 0))
            if len(self.font_effects) == 4:
                self.font_effects.append(0)  # there is no font 4
        elif kind == _RECORD_SHARED_TEXTS:
            self._read_shared_texts(body, continued)
        elif kind in (_RECORD_NUMBER_FORMAT, _RECORD_NUMBER_FORMAT_OLD):
            if self.version >= 5:
                number, code = unpack_from("<H", body)[0], self.read_text(body, 2, 2 if self.version == 8 else 1)[0]
            else:  # they are numbered by their order
                number = len(self.number_formats)
                code = self.read_text(body, 2 if kind == _RECORD_NUMBER_FORMAT else 0, 1)[0]
            self.number_formats[number] = code
        elif kind in _CELL_STYLE_RECORDS:
            self._read_cell_style(kind, body)
        elif kind in _NAME_RECORDS:
            self._read_defined_name(body)
        elif kind == _RECORD_LINKED_BOOK:
            self.linked_books.append(self._read_linked_book(body, continued))
        elif kind == _RECORD_SHEET_REFERENCES:
            body += b"".join(continued)
            if self.version == 8:
                count = min(unpack_from("<H", body)[0], len(body) // 6)
                self.sheet_references = [unpack_from("<Hhh", body, 2 + 6 * index) for index in range(count)]
            else:
                self.sheet_references.append(body[1:1 + body[0] + 1].decode(self.encoding, "replace"))
        elif kind == _RECORD_EXTERNAL_NAME:
            if self.version < 8 and not self.linked_books:
                self.linked_books = [[None, [], []]]
            external_names = self.linked_books[-1][2]
            external_names.append(readable_defined_name(self.read_text(body, 6, 1)[0]) if self.version >= 5 else "")
        elif kind == _RECORD_PICTURES:
            self.pictures += body + b"".join(continued)
        elif kind == _RECORD_PAGE_DRAWING:
            self.page_pictures += body[14:] + b"".join(continued)

    def _add_sheet(self, sheet, offset):
        self.sheets.append(sheet)
        self.sheet_offsets.append(offset)

    def _read_code_page(self, body):
        """Keep the encoding of the texts, if Python knows it."""
        page = unpack_from("<H", body)[0]
        encoding = _CODE_PAGES.get(page, f"cp{page}")
        try:
            "".encode(encoding)
            self.encoding = encoding
        except LookupError:
            pass

    def _read_shared_texts(self, body, continued):
        reader, count = _RecordTextReader([body, *continued], 8), unpack_from("<I", body, 4)[0]
        try:
            for _ in range(count):
                text, font_runs = reader.read_text()
                self.shared_texts.append(text)
                if font_runs:
                    self.font_runs[len(self.shared_texts) - 1] = font_runs
        except IndexError:
            pass  # some writers count more texts than they store; a cell without its text shows the damage

    def _read_cell_style(self, kind, body):
        if kind == _RECORD_CELL_STYLE:
            font, number_format = unpack_from("<HH", body)
        elif kind == _RECORD_CELL_STYLE_EXCEL_2:
            font, number_format = body[0], body[2] & 0x3F
        else:
            font, number_format = body[0], body[1]
        self.style_fonts.append(font)
        self.style_formats.append(number_format)

    def _read_defined_name(self, body):
        self.names.append(self._parse_defined_name(body))
        is_visible = not body[0] & 0x2F  # neither hidden, nor a macro, nor a name of Excel itself
        if self.version >= 5 and is_visible:
            start = 15 + (body[3] << (body[14] & 1)) if self.version == 8 else 14 + body[3]
            self.visible_name_tokens[len(self.names) - 1] = body[start:start + unpack_from("<H", body, 4)[0]]

    def _parse_defined_name(self, body):
        if self.version == 2:
            return body[5:5 + body[3]].decode(self.encoding, "replace")
        flags, count = unpack_from("<H", body)[0], body[3]
        start = {8: 15, 5: 14}.get(self.version, 6)
        is_wide = self.version == 8 and body[14] & 1
        encoding = "utf-16-le" if is_wide else "latin-1" if self.version == 8 else self.encoding
        name = body[start:start + (count << is_wide)].decode(encoding, "replace")
        is_builtin = flags & 0x20
        if is_builtin and name and ord(name[0]) < len(_BUILTIN_NAMES):
            return _BUILTIN_NAMES[ord(name[0])]
        return readable_defined_name(name)

    def _read_linked_book(self, body, continued):
        """[file name, sheet names, defined names]; the file name is "" for this workbook and None for add-ins."""
        sheet_count = unpack_from("<H", body)[0]
        if body[2:4] == b"\x01\x04":
            return ["", [], []]
        if body[2:4] == b"\x01\x3a":
            return [None, [], []]
        reader = _RecordTextReader([body, *continued], 2)
        path, sheet_names = reader.read_text()[0], []
        for _ in range(sheet_count):
            try:
                sheet_names.append(reader.read_text()[0])
            except IndexError:
                break
        return [re.split(r"[\0-\x1f/\\]", path)[-1], sheet_names, []]

    def read_sheet_prefix(self, tokens, position):
        """The sheet or sheets that a token of a formula names, as ``Sheet1!``."""
        if self.version < 8:
            reference, first, last = unpack_from("<h8xhh", tokens, position)
            if reference > 0:  # a sheet of another file, as \x01folder\[file]sheet
                match = re.fullmatch(r"\x01.*?\[([^\[\]]+)\]([^\[\]]+)", self.sheet_references[reference - 1], re.S)
                if not match:
                    raise UnreadableFormula
                return sheet_prefix(match[2], book=match[1])
            file_name, sheet_names = "", None
        else:
            book_index, first, last = self.sheet_references[unpack_from("<H", tokens, position)[0]]
            file_name, sheet_names, _ = self.linked_books[book_index]
        if first == last == -1 and file_name is not None:
            return "#REF!"  # the sheet was deleted; Excel shows the formula like this
        if file_name is None or first < 0 or last < 0:
            raise UnreadableFormula
        if file_name == "":
            return sheet_prefix(self.sheets[first].name, self.sheets[last].name)
        return sheet_prefix(sheet_names[first], sheet_names[last], file_name)

    def defined_name(self, number):
        """The name that a formula uses by its number, which counts from 1."""
        if not number:
            raise UnreadableFormula
        return self.names[number - 1]

    def external_name(self, sheet, number):
        """A name of another file or sheet, or a function of an add-in, by the numbers in a formula."""
        if not number:
            raise UnreadableFormula
        if self.version < 8:
            if sheet < 0:
                return self.names[number - 1]
            raise UnreadableFormula
        book_index, first, _ = self.sheet_references[sheet]
        file_name, _, external_names = self.linked_books[book_index]
        if file_name == "":  # a name may belong to one sheet
            return (sheet_prefix(self.sheets[first].name) if first >= 0 else "") + self.names[number - 1]
        if file_name is None:
            return external_names[number - 1]
        return sheet_prefix(file_name) + external_names[number - 1]


class _SheetReader:
    """Reads the records of one sheet into its OldSheet."""

    def __init__(self, book, sheet):
        self.book, self.sheet = book, sheet
        self.last_cell = None
        # (tokens, data behind them) of formulas: by cell; of shared and array formulas by the first cell of the range
        self.formulas, self.shared_formulas, self.array_formulas = {}, {}, {}
        self.drawing, self.page_drawing = bytearray(), bytearray()
        # One dict for each object. "kind"; "text"; version 8: "id", and "state" of a check box or "list": (tokens,
        # chosen); older versions: "place": (row, column); "chart": its _ChartReader; "picture"; "is_drawn": its shape
        # was found.
        self.objects = []
        self.object_by_drawing_end = {}  # offset in the drawing where the client data of its shape ends: object
        self.notes = []  # bodies of the records of comments

    def read(self, start):
        """Read all records from the offset where the sheet starts.

        The cells are read in the loop itself: a call for each of a million cells would take too long.
        """
        book, sheet, version = self.book, self.sheet, self.book.version
        add_cell, cell_style, shared_texts = book.add_cell, book.cell_style, book.shared_texts
        depth, chart, chart_depth = 0, None, 0
        pending_style = None  # of a formula whose result is a text, which comes in a record of its own
        for kind, body, continued, _ in _read_records(book.data, start):
            try:
                if kind in _BOF_RECORDS:
                    depth += 1
                    if unpack_from("<H", body, 2)[0] == _SUBSTREAM_CHART:
                        chart, chart_depth = self._start_chart(is_whole_sheet=depth == 1), depth
                    continue
                if kind == _RECORD_EOF:
                    if chart_depth == depth:
                        chart, chart_depth = None, 0
                    depth -= 1
                    if depth <= 0:
                        break
                    continue
                if chart is not None and (depth > 1 or kind not in _CHART_SHEET_PAGE_RECORDS):
                    chart.read(kind, body, continued)
                    continue
                if kind == _RECORD_SHARED_TEXT_CELL:
                    row, column, style_index, text_index = unpack_from("<HHHI", body)
                    if text_index >= len(shared_texts):
                        add_cell(sheet, row, column, "[damaged text]")
                        sheet.damaged = True
                    elif shared_texts[text_index]:
                        number_format, font_effects = cell_style(style_index)
                        add_cell(sheet, row, column, shared_texts[text_index], number_format, font_effects)
                        if text_index in book.font_runs:
                            self._add_rich_text(row, column, text_index, font_effects)
                elif kind == _RECORD_RK_CELL:
                    row, column, style_index, raw = unpack_from("<HHHI", body)
                    add_cell(sheet, row, column, rk_number(raw), *cell_style(style_index))
                elif kind == _RECORD_RK_CELLS:
                    row, column = unpack_from("<HH", body)
                    for index in range((len(body) - 6) // 6):
                        style_index, raw = unpack_from("<HI", body, 4 + 6 * index)
                        add_cell(sheet, row, column + index, rk_number(raw), *cell_style(style_index))
                elif kind in _CELL_RECORDS:
                    row, column, style_index = unpack_from("<HHH", body)
                    style, value_offset = cell_style(style_index), 6
                    if version == 2:
                        style, value_offset = self._read_excel_2_style(body), 7
                    self.last_cell = row, column
                    if kind in _FORMULA_RECORDS:
                        value, formula = self._read_formula(body + b"".join(continued))
                        pending_style = style if value is None else None
                        add_cell(sheet, row, column, value, *style)
                        self.formulas[row, column] = formula
                    elif kind in _NUMBER_RECORDS:
                        add_cell(sheet, row, column, unpack_from("<d", body, value_offset)[0], *style)
                    elif kind == _RECORD_INTEGER_CELL:
                        add_cell(sheet, row, column, unpack_from("<H", body, value_offset)[0], *style)
                    elif kind in _BOOLEAN_OR_ERROR_RECORDS:
                        value, is_error = body[value_offset], body[value_offset + 1]
                        value = ERROR_VALUES.get(value, "#N/A") if is_error else value != 0
                        add_cell(sheet, row, column, value, *style)
                    elif text := book.read_long_text(body[value_offset:], continued):
                        add_cell(sheet, row, column, text, *style)
                elif kind in _FORMULA_TEXT_RECORDS:
                    if pending_style is not None:
                        style, pending_style = pending_style, None
                        book.cell_count -= 1  # the cell was counted with its formula
                        add_cell(sheet, *self.last_cell, book.read_long_text(body, continued), *style)
                elif (read_record := _SHEET_RECORD_READERS.get(kind)) is not None:
                    read_record(self, body, continued)
            except _DAMAGED_RECORD_ERRORS as exc:
                if isinstance(exc, UnsupportedSource):
                    raise
                sheet.damaged = True
        else:
            sheet.damaged = True  # the stream ends before the sheet does
        self._finish()

    def _finish(self):
        """Put what was collected from several records together: formulas, comments and objects."""
        book, sheet = self.book, self.sheet
        book.add_formulas(sheet, self.formulas, self.shared_formulas, self.array_formulas)
        self._add_comments()
        hidden_found = self._add_drawn_objects()
        self._add_other_objects()
        if hidden_found:
            book.notes.append(f"Hidden pictures or shapes skipped in worksheet: {sheet.name}")
        for shape in _read_shapes(bytes(self.page_drawing)):
            if 0 < shape["picture"] <= len(book.page_pictures):
                sheet.page_pictures.append(_extract_picture(book.page_pictures[shape["picture"] - 1]))

    def _start_chart(self, is_whole_sheet):
        """The reader for a chart that begins: a sheet of its own, or the last object on this one."""
        chart = _ChartReader(self.book)
        if is_whole_sheet:
            self.sheet.is_chart = True
            self.objects.append({"kind": _OBJECT_CHART, "chart": chart, "text": "", "place": (0, 0)})
        elif self.objects:
            self.objects[-1]["chart"] = chart
        return chart

    def _add_rich_text(self, row, column, text_index, font_effects):
        """Keep the .xlsx form of a text with several fonts; one long text may stand in thousands of cells."""
        book, key = self.book, (text_index, font_effects)
        if key not in book.rich_text_cache:
            runs = iter_unpack("<HH", book.font_runs[text_index])
            parts = split_by_font(book.shared_texts[text_index], runs, font_effects, book.font_effects)
            book.rich_text_cache[key] = rich_text_xml(parts)
        if book.rich_text_cache[key]:
            self.sheet.rich_texts[row, column] = book.rich_text_cache[key]

    def _read_excel_2_style(self, body):
        """(number format, font effects) of a cell of Excel 2, which holds the numbers of both itself."""
        font, font_effects = body[5] >> 6, self.book.font_effects
        return (self.book.number_formats.get(body[5] & 0x3F, "General"),
                font_effects[font] if font < len(font_effects) else 0)

    def _read_formula(self, body):
        """The last result of a formula (None: a text follows) and its (tokens, data behind them)."""
        version = self.book.version
        start = 7 if version == 2 else 6
        result = body[start:start + 8]
        if result[6:8] == b"\xff\xff" and result[0] < 4:  # no number: a text, truth value, error or nothing
            value = {0: None, 1: result[2] != 0, 2: ERROR_VALUES.get(result[2], "#N/A"), 3: ""}[result[0]]
        else:
            value = unpack_from("<d", result)[0]
        position = 16 if version < 5 else 20
        size = body[position] if version == 2 else unpack_from("<H", body, position)[0]
        position += 1 if version == 2 else 2
        return value, (body[position:position + size], body[position + size:])

    def _read_shared_formula(self, body, _continued):
        top, _, left = unpack_from("<HHB", body)
        size = unpack_from("<H", body, 8)[0]
        formula = body[10:10 + size], body[10 + size:]
        self.shared_formulas[self.last_cell] = self.shared_formulas[top, left] = formula

    def _read_array_formula(self, body, continued):
        version = self.book.version
        top, _, left = unpack_from("<HHB", body)
        start = 14 if version >= 5 else 10 if version > 2 else 8
        size = unpack_from("<H", body, start - 2)[0] if version > 2 else body[7]
        content = body + b"".join(continued)
        self.array_formulas[top, left] = content[start:start + size], content[start + size:]

    def _read_row(self, body, _continued):
        if unpack_from("<H", body, 12)[0] & 0x20:
            self.sheet.hidden_rows.add(unpack_from("<H", body)[0])

    def _read_columns(self, body, _continued):
        first, last, _, _, flags = unpack_from("<5H", body)
        if flags & 1:
            self.sheet.hidden_columns.append((first, last))

    def _read_merged_cells(self, body, _continued):
        self.sheet.merged += _read_areas(body, 0)

    def _read_link(self, body, continued):
        body += b"".join(continued)
        self.sheet.links.append((*unpack_from("<4H", body), *self._read_link_target(body[8:])))

    def _read_link_tip(self, body, _continued):
        self.sheet.link_tips[unpack_from("<4H", body, 2)] = body[10:].decode("utf-16-le", "replace").split("\0")[0]

    def _read_drawing(self, body, continued):
        self.drawing += body + b"".join(continued)

    def _read_header(self, body, _continued):
        if any(body[:2]):  # some programs write an empty one without its flags
            self.sheet.header = self.book.read_text(body, 0, 2 if self.book.version >= 8 else 1)[0]

    def _read_footer(self, body, _continued):
        if any(body[:2]):
            self.sheet.footer = self.book.read_text(body, 0, 2 if self.book.version >= 8 else 1)[0]

    def _read_page_drawing(self, body, continued):
        self.page_drawing += body[14:] + b"".join(continued)

    def _read_background_picture(self, body, continued):
        self.sheet.page_pictures.append(convert_to_png((body + b"".join(continued))[8:]))

    def _read_object(self, body, continued):
        item = self._parse_object(body) if self.book.version >= 8 else self._parse_old_object(body)
        self.objects.append(item)
        self.object_by_drawing_end[len(self.drawing)] = item
        if self.book.version == 8:
            self.drawing += b"".join(continued)  # Excel puts the rest of a long drawing behind the object

    def _parse_old_object(self, body):
        kind, _, _, column, _, row = unpack_from("<6H", body, 4)
        text = ""
        if self.book.version == 5 and kind in (_OBJECT_TEXT_BOX, _OBJECT_BUTTON) and len(body) > 50:
            count, _, formats_size = unpack_from("<3H", body, 44)
            end = len(body) - formats_size - (count & 1)  # texts are filled up to an even length
            text = body[max(end - count, 50):max(end, 50)].decode(self.book.encoding, "replace")
        return {"kind": kind, "text": text, "place": (row, column)}

    @staticmethod
    def _parse_object(body):
        kind, object_id = unpack_from("<HH", body, 4)
        item, position = {"kind": kind, "id": object_id, "text": ""}, 22
        while (kind in _CHECKABLE_OBJECTS or kind in _LIST_OBJECTS) and position + 6 <= len(body):
            part, size = unpack_from("<HH", body, position)
            if part == _OBJECT_PART_LIST:  # the last part; its size field does not tell its size
                size = unpack_from("<H", body, position + 4)[0]
                padded = body.ljust(position + size + 12, b"\xff")
                _, chosen, list_style = unpack_from("<3H", padded, position + 6 + size)
                # The arrows of filters, pivot tables and validated cells are drop-downs too; they have another style.
                if size > 6 and list_style >> 8 == 0:
                    tokens_size = unpack_from("<H", body, position + 6)[0]
                    item["list"] = body[position + 12:position + 12 + tokens_size], chosen
                break
            if part == _OBJECT_PART_CHECK_STATE and kind in _CHECKABLE_OBJECTS:
                state = unpack_from("<H", body, position + 4)[0]
                item["state"] = _MARK_BY_CHECK_STATE.get(state, _UNCHECKED_MARK)
            position += 4 + size
        return item

    def _read_text_box(self, body, continued):
        """The text of the last object; behind it the drawing may go on."""
        rest = continued
        if unpack_from("<H", body, 10)[0]:
            text, last_text_record = _read_box_text(body, continued)
            if self.objects:
                self.objects[-1]["text"] = text
            rest = continued[last_text_record + 2:]  # one record with the fonts stands between
        self.drawing += b"".join(rest)

    def _read_object_picture(self, body, continued):
        if self.objects:
            self.objects[-1]["picture"] = convert_to_png((body + b"".join(continued))[8:])

    def _read_note(self, body, _continued):
        self.notes.append(body)

    def _read_validation(self, body, continued):
        """The choices and messages of cells that allow only certain values."""
        book = self.book
        if book.version != 8:
            return
        body += b"".join(continued)
        flags, position, texts = unpack_from("<I", body)[0], 4, []
        for _ in range(4):
            text, position = book.read_text(body, position, 2)
            texts.append(text.strip("\0"))
        title, error_title, message, error_message = texts
        size = unpack_from("<H", body, position)[0]
        tokens, position = body[position + 4:position + 4 + size], position + 4 + size
        position += 4 + unpack_from("<H", body, position)[0]  # a second formula, for the end of a range of numbers
        areas = _read_areas(body, position)
        source = ""
        is_list = flags & 15 == 3
        if is_list and areas:
            try:
                source = formula_text(tokens, b"", book.version, book, areas[0][:2], shared=True).replace("\0", ",")
            except UnreadableFormula:
                book.has_unreadable_formula = True
        shows_message, shows_error = flags & 0x40000, flags & 0x80000
        self.sheet.add_validation(areas, source, (title, message) if shows_message else (),
                                  (error_title, error_message) if shows_error else ())

    def _describe_choice(self, tokens, chosen):
        """What a list on the sheet offers, and what is chosen: the number of a line, or 0."""
        try:
            source = formula_text(tokens, b"", self.book.version, self.book, (0, 0))
        except UnreadableFormula:
            self.book.has_unreadable_formula = True
            return ""
        value, number_format = "", ""
        area = parse_cell_range(source)
        if area:
            first_row, first_column, last_row, _ = area  # from 1
            if 0 < chosen <= last_row - first_row + 1:
                value, number_format = self.sheet.cells.get((first_row + chosen - 2, first_column - 1), ("", ""))
        is_number = type(value) in (int, float)
        shown = format_number(value, number_format) if is_number else str(value or f"number {chosen}")
        return f"Choices: {source}" + (f" (chosen: {shown})" if chosen else "")

    def _add_comments(self):
        """Give the cells their comments; in version 8 the text of a comment stands in an object."""
        book, comments = self.book, self.sheet.comments
        text_by_id = {item.get("id"): item["text"] for item in self.objects if item["kind"] == _OBJECT_NOTE}
        cell = None
        for body in self.notes:
            try:
                row, column, size = unpack_from("<HHH", body)
                if book.version == 8:
                    text = text_by_id.get(unpack_from("<H", body, 6)[0], "")
                    author = book.read_text(body, 8, 2)[0] if len(body) > 10 else ""
                    comments[row, column] = author, text
                    continue
                text = body[6:].decode(book.encoding, "replace")
                if row == 0xFFFF and cell:  # the rest of a long note
                    comments[cell] = "", comments[cell][1] + text[:size]
                else:
                    cell = row, column
                    comments[cell] = "", text[:size]
            except _DAMAGED_RECORD_ERRORS:
                self.sheet.damaged = True

    def _add_drawn_objects(self):
        """Pictures, charts and texts at the cell their shape starts in; returns whether hidden ones were left out."""
        book, sheet, hidden_found = self.book, self.sheet, False
        for shape in _read_shapes(bytes(self.drawing)):
            item = self.object_by_drawing_end.get(shape["end"], {"kind": 0, "text": ""})
            item["is_drawn"] = True
            place = shape["anchor"] or (0, 0)
            if item["kind"] == _OBJECT_NOTE:
                continue
            if shape["hidden"] and not book.options.include_hidden:
                hidden_found = hidden_found or bool(item["text"].strip() or shape["picture"])
                continue
            if "chart" in item:
                self._add_chart(place, item["chart"])
            elif shape["picture"]:
                index = shape["picture"] - 1
                picture = _extract_picture(book.pictures[index]) if index < len(book.pictures) else None
                sheet.objects.append((*place, "picture", picture, shape["alt"]))
            control = self._describe_choice(*item["list"]) if "list" in item else item.get("state", "")
            text = control + item["text"].strip()
            if not text and not shape["picture"] and "chart" not in item and shape["alt"].strip():
                text = f"Shape: {description_without_path(shape['alt'].strip())}"
            if text:
                sheet.objects.append((*place, "text", text))
            if shape["link"]:
                try:
                    sheet.objects.append((*place, "link", *self._read_link_target(shape["link"])))
                except _DAMAGED_RECORD_ERRORS:
                    sheet.damaged = True
        return hidden_found

    def _add_other_objects(self):
        """The objects without a shape in the drawing: those of older versions, and the chart of a chart sheet."""
        for item in self.objects:
            if "is_drawn" in item or item["kind"] == _OBJECT_NOTE:
                continue
            place = item.get("place", (0, 0))
            if "chart" in item:
                self._add_chart(place, item["chart"])
            elif "picture" in item:
                self.sheet.objects.append((*place, "picture", item["picture"], ""))
            elif item["text"].strip():
                self.sheet.objects.append((*place, "text", item["text"].strip()))

    def _add_chart(self, place, chart):
        self.sheet.objects.append((*place, "chart", chart.texts(), chart.ranges, chart.stored_series()))

    def _read_link_target(self, body):
        """(the address that a link opens, the place there)."""
        flags, position = unpack_from("<I", body, 20)[0], 24
        if flags & _LINK_HAS_DISPLAY_TEXT:
            _, position = _read_link_text(body, position)
        if flags & _LINK_HAS_FRAME:
            _, position = _read_link_text(body, position)
        target = place = ""
        if flags & _LINK_ADDRESS_IS_TEXT == _LINK_ADDRESS_IS_TEXT:
            target, position = _read_link_text(body, position)
        elif flags & _LINK_HAS_ADDRESS:
            target, position = self._read_link_address(body, position)
        if flags & _LINK_HAS_PLACE and position < len(body):
            place, _ = _read_link_text(body, position)
        return target, place

    def _read_link_address(self, body, position):
        """The address of a link, which starts with the class id of its kind, and where it ends."""
        class_id, position = body[position:position + 16], position + 16
        if class_id[:4] == b"\xe0\xc9\xea\x79":  # an address of the web
            size = unpack_from("<I", body, position)[0]
            target = body[position + 4:position + 4 + size].decode("utf-16-le", "replace").split("\0")[0]
            return target, position + 4 + size
        if class_id[:4] == b"\x03\x03\0\0":  # a file: its short name, 24 other bytes, then perhaps its full name
            folders_up, size = unpack_from("<HI", body, position)
            target = body[position + 6:position + 6 + size].decode(self.book.encoding, "replace").split("\0")[0]
            position += 6 + size + 24
            size = unpack_from("<I", body, position)[0]
            if size:
                name_size = unpack_from("<I", body, position + 4)[0]
                target = body[position + 10:position + 10 + name_size].decode("utf-16-le", "replace")
            return "../" * min(folders_up, 20) + target, position + 4 + size
        return "", len(body)


def _read_link_text(body, position):
    """A text of a hyperlink with its length in front, and where it ends."""
    size = unpack_from("<I", body, position)[0] * 2
    text = body[position + 4:position + 4 + size].decode("utf-16-le", "replace")
    return text.split("\0")[0], position + 4 + size


# What reads the records of a sheet that are no cells.
_SHEET_RECORD_READERS = {
    _RECORD_SHARED_FORMULA: _SheetReader._read_shared_formula,
    _RECORD_SHARED_FORMULA_OLD: _SheetReader._read_shared_formula,
    _RECORD_ARRAY_FORMULA: _SheetReader._read_array_formula,
    _RECORD_ARRAY_FORMULA_OLD: _SheetReader._read_array_formula,
    _RECORD_ROW: _SheetReader._read_row,
    _RECORD_COLUMNS: _SheetReader._read_columns,
    _RECORD_MERGED_CELLS: _SheetReader._read_merged_cells,
    _RECORD_LINK: _SheetReader._read_link,
    _RECORD_LINK_TIP: _SheetReader._read_link_tip,
    _RECORD_DRAWING: _SheetReader._read_drawing,
    _RECORD_OBJECT: _SheetReader._read_object,
    _RECORD_HEADER: _SheetReader._read_header,
    _RECORD_FOOTER: _SheetReader._read_footer,
    _RECORD_PAGE_DRAWING: _SheetReader._read_page_drawing,
    _RECORD_BACKGROUND_PICTURE: _SheetReader._read_background_picture,
    _RECORD_TEXT_BOX: _SheetReader._read_text_box,
    _RECORD_NOTE: _SheetReader._read_note,
    _RECORD_VALIDATION: _SheetReader._read_validation,
    _RECORD_OBJECT_PICTURE: _SheetReader._read_object_picture,
}
