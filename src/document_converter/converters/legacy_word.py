"""Read Word 97-2003 documents (.doc), and their forerunners, into one local HTML page.

The format is Microsoft's [MS-DOC]. Text is addressed by character position (cp), counted in UTF-16 units over all
pieces of the text; formats are addressed by the byte offset (fc) of the character in the file.
"""
from bisect import bisect_right
from collections import namedtuple
from dataclasses import dataclass, field
from hashlib import sha256
from html import escape
from itertools import accumulate, groupby, takewhile
from operator import attrgetter, itemgetter
import re
import struct
import zlib

import olefile

from ..core import progress
from ..core.models import UnsupportedSource
from ..core.markdown_escaping import description_without_path
from ..embedded_media.converter import encode_image_data_uri
from ..embedded_media.picture_formats import MAX_UNZIPPED_BYTES, convert_to_png
from . import embedded_files
from .docx_structure import (CAPTION_PATTERN, CODE_FONTS, CODE_LINE_PATTERN, CODE_STYLE_PATTERN, COURIER_FONTS, GENERATED_FIELDS, FIELD_ARGUMENT_PATTERN, LINK_FIELD_PATTERN, MARKDOWN_NUMBER_PATTERN,
                             NUMERIC_LABEL_PATTERN, PAGE_NUMBER_PATTERN, SECTION_NAME_PATTERN, SECTION_TITLE_PATTERN, generated_field_text, format_list_number, ListLevel, meaningful_alt_text, ListNumbering,
                             text_with_address)
from .embedded_files import convert_embedded_file, new_placeholder_block
from .html_converter import url_scheme
from .office_crypto import decrypt_word_streams
from .office_package import DAMAGED_MESSAGE, UNKNOWN_ENCRYPTION_MESSAGE, open_compound_file
from .epub_reader import write_html_page

# Tables of the file: their pair in FibRgFcLcb97, and the offset of that pair in the header of Word 6 and 95.
_TABLES = {
    "styles": (1, 0x60), "footnotes": (2, 0x68), "footnote text": (3, 0x70), "comments": (4, 0x78), "comment text": (5, 0x80),
    "sections": (6, 0x88), "headers": (11, 0xB0), "characters": (12, 0xB8), "paragraphs": (13, 0xC0), "fonts": (15, 0xD0),
    "bookmark names": (21, 0x100), "bookmark starts": (22, 0x108), "pieces": (33, 0x160), "authors": (36, 0x178),
    "comment marks": (37, 0x180), "shapes": (40, None), "header shapes": (41, None), "comment starts": (42, 0x1B2),
    "comment ends": (43, 0x1BA), "endnotes": (46, 0x1D2), "endnote text": (47, 0x1DA), "drawings": (50, None),
    "boxes": (56, None), "header boxes": (58, None), "lists": (73, None), "list overrides": (74, None),
}
_STORIES = ("text", "footnotes", "headers", "macros", "comments", "endnotes", "boxes", "header boxes")
# Names of built-in styles by their number (sti); the file has them in the language of the author's Word.
_STYLE_NAMES = {
    **{number: f"heading {number}" for number in range(1, 10)}, **{number + 18: f"toc {number}" for number in range(1, 10)},
    **{number + 52: f"list bullet {number}" for number in range(2, 6)}, **{number + 56: f"list number {number}" for number in range(2, 6)},
    29: "footnote text", 34: "caption", 35: "table of figures", 45: "macro text", 48: "list bullet", 49: "list number", 62: "title",
    74: "subtitle", 87: "strong", 98: "html code", 101: "html preformatted", 180: "quote", 181: "intense quote",
}
# Number formats (nfc) under the names of WordprocessingML.
LIST_NUMBER_FORMATS = ("decimal upperRoman lowerRoman upperLetter lowerLetter ordinal cardinalText ordinalText hex chicago ideographDigital "
            "japaneseCounting aiueo iroha decimalFullWidth decimalHalfWidth japaneseLegal japaneseDigitalTenThousand "
            "decimalEnclosedCircle decimalFullWidth2 aiueoFullWidth irohaFullWidth decimalZero bullet").split()

# Property modifiers (sprms) and the properties they set. Values are numbers, or bytes for those in _RAW.
_PARAGRAPH = {0x2461: "align", 0x2403: "align", 0x4600: "style", 0x2640: "outline", 0x260A: "level", 0x460B: "list", 0x2416: "table", 0x2417: "row end", 0x6649: "depth",
              0x244B: "cell end", 0x244C: "row end", 0x442C: "drop cap", 0xD608: "cells", 0x3404: "header",
              12: "auto number", 13: "auto level"}
_CHARACTER = {0x0835: "bold", 0x0836: "italic", 0x0837: "strike", 0x2A53: "strike", 0x083C: "hidden", 0x0800: "deleted",
              0x2A48: "script", 0x4A30: "style", 0x4A4F: "font", 0x4A51: "other font", 0x6A03: "location", 0x6A09: "symbol", 0x0806: "data",
              0x080A: "object", 0x0855: "special", 0x0856: "object"}
_RAW = {0xD608, 0x6A09, 12}
_TOGGLES = {0x0835, 0x0836, 0x0837, 0x083C}
_OPERAND_SIZES = (1, 1, 2, 4, 2, 2, None, 3)
_MOVED = {0x6645, 0x6646, 0x646B}  # sprmPHugePapx, sprmPTableProps: the modifiers stand in the Data stream
# One-byte modifiers of Word 6, which the pieces of later files use too, and what they are called now.
_OLD_CODES = {2: 0x4600, 5: 0x2403, 12: 12, 13: 13, 24: 0x2416, 25: 0x2417, 46: 0x442C, 65: 0x0800, 68: 0x6A03, 71: 0x0806, 74: 0x6A09,
              75: 0x080A, 80: 0x4A30,
              85: 0x0835, 86: 0x0836, 87: 0x0837, 92: 0x083C, 93: 0x4A4F, 104: 0x2A48, 117: 0x0855, 118: 0x0856, 120: 0x2640,
              186: 0x3404, 190: 0xD608}
# Operand sizes of the modifiers of Word 6 and 95 where it is not 1; -1: a length byte comes first, -2: a length word.
_OLD_SIZES = {**dict.fromkeys((3, 12, 15, 23, 68, 74, 81, 82, 103, 105, 106, 108, 120, 133, 191), -1), 188: -2, 190: -2, 0: 0, 83: 0,
              **dict.fromkeys((2, 16, 17, 18, 19, 21, 22, 26, 27, 28, *range(30, 37), *range(38, 44), 45, 46, 47, 48, 49, 69, 72, 80, 93,
                               96, 97, 99, 101, 107, 109, 110, *range(121, 125), 140, 141, 144, 145, 148, 149, 154, 155, *range(161, 171),
                               182, 183, 184, 189, 195, 197, 198), 2),
              **dict.fromkeys((73, 95, 136, 137), 3), **dict.fromkeys((20, 70, 192, 194, 196, 200), 4),
              **dict.fromkeys((193, 199), 5), 187: 12}
# Code pages by the primary language and by the character set of a font: before Word 97 a character was one byte.
_LANGUAGES = {**dict.fromkeys((0x02, 0x19, 0x22, 0x23, 0x2F), "cp1251"),
              **dict.fromkeys((0x05, 0x0E, 0x15, 0x18, 0x1A, 0x1B, 0x1C, 0x24), "cp1250"),
              0x08: "cp1253", 0x1F: "cp1254", 0x0D: "cp1255", 0x01: "cp1256", 0x25: "cp1257", 0x26: "cp1257", 0x27: "cp1257",
              0x11: "cp932", 0x12: "cp949", 0x04: "gbk", 0x1E: "cp874"}
WINDOWS_CHARSETS = {77: "mac_roman", 128: "cp932", 129: "cp949", 134: "gbk", 136: "cp950", 161: "cp1253", 162: "cp1254", 177: "cp1255",
             178: "cp1256", 186: "cp1257", 204: "cp1251", 222: "cp874", 238: "cp1250"}

_BREAKS = re.compile("[\r\x07\x0c]")
CONTROL_CHARACTERS = re.compile("[\x00-\x08\x0a-\x1f\x7f-\x9f\xad]")
_OLD_CONTROLS = re.compile("[\x00-\x08\x0a-\x1f\x7f]")  # the rest are letters in some code pages
_ODD = re.compile("[\ud800-\udfff\ue000-\uf8ff\ufffe\uffff]")
_FIELD_MARKS = re.compile("[\x13-\x15]")
_STRONG = re.compile("</?strong>")
_NO_ALT = 'alt="\0"'
HEADER_OR_FOOTER = "edge"  # headers and footers: no notes and no embedded files, but their pictures
_CODE = "\0code"
_PAGE = "\0page"
_PAGE_FIELDS = {"PAGE", "NUMPAGES", "SECTIONPAGES", "SECTION"}
_SILENT_FIELDS = {"ASK", "SET", "XE", "TC", "TA", "RD", "PRIVATE"}  # Word never shows their result
DELETIONS_WARNING = "Tracked deletions were left out; the text is shown with all changes accepted."
HIDDEN_TEXT_WARNING = "Hidden Word text was skipped."
_INDENT = 400  # twips, 7 mm: a row that starts this much further right is moved, not in another column
_MAX_OBJECTS = 50
MAX_NESTED_FIELDS = 50  # inside each other
_KINDS = {".xls": "Excel sheet", ".xlsx": "Excel sheet", ".xlsm": "Excel sheet", ".xlsb": "Excel sheet", ".doc": "Word document",
          ".docx": "Word document", ".docm": "Word document", ".ppt": "PowerPoint presentation", ".pptx": "PowerPoint presentation",
          ".pptm": "PowerPoint presentation", ".odt": "text document", ".ods": "spreadsheet", ".odp": "presentation"}


def _u16(data, position):
    return struct.unpack_from("<H", data, position)[0]


def _u32(data, position):
    return struct.unpack_from("<I", data, position)[0]


def _plc(data, size):
    """A table of n + 1 rising positions followed by n entries of ``size`` bytes."""
    count = (len(data) - 4) // (4 + size)
    if count < 0:
        return (), []
    first, positions = 4 * (count + 1), struct.unpack_from(f"<{count + 1}i", data)
    # Damaged from the first position that falls back; ranges that overlap could also repeat a text without end.
    good = next((index for index in range(count) if positions[index + 1] < positions[index]), count)
    return positions[:good + 1], [data[first + size * n:first + size * (n + 1)] for n in range(good)]


def _records(data, position, end):
    """(instance, type, start, end) of the OfficeArt records in a container."""
    end = min(end, len(data))
    while 0 <= position <= end - 8:
        head, kind, size = struct.unpack_from("<HHI", data, position)
        position += 8
        yield head >> 4, kind, position, min(position + size, end)
        position += size


def with_wmf_size_header(picture, width, height):
    """A WMF with the header that says its size in twips."""
    head = struct.pack("<IHhhhhHI", 0x9AC6CDD7, 0, 0, 0, min(width, 32767), min(height, 32767), 1440, 0)
    checksum = 0
    for word in struct.unpack("<10H", head):
        checksum ^= word
    return head + struct.pack("<H", checksum) + picture


def _strings(data, old=False, extra=None):
    """[(string, extra bytes)] of a string table (STTB)."""
    found = []
    wide = not old and data[:2] == b"\xff\xff"
    position = 2 if old else 6 if wide else 4
    extra = extra if extra is not None else 0 if old else _u16(data, position - 2) if len(data) >= position else 0
    while position + 1 + wide <= len(data):
        size = _u16(data, position) * 2 if wide else data[position]
        position += 1 + wide
        text = data[position:position + size]
        found.append((text.decode("utf-16-le" if wide else "cp1252", "replace"), data[position + size:position + size + extra]))
        position += size + extra
    return found


Piece = namedtuple("Piece", "start end offset width modifier")
# A link and formats, then the font, "bold by any style", HTML and plain text.
Span = namedtuple("Span", "link strong em script strike code font heavy html text")


@dataclass
class _Style:
    name: str = ""
    kind: int = 0
    paragraph: dict = field(default_factory=dict)
    character: dict = field(default_factory=dict)


@dataclass
class Paragraph:
    style: int = 0
    name: str = ""
    props: dict = field(default_factory=dict)
    spans: list = field(default_factory=list)
    after: list = field(default_factory=list)  # blocks anchored in it: text boxes, embedded files
    item: tuple | None = None  # (kind, label, level, list) as in docx_structure
    place: str = ""  # "cell" or "box" when it does not stand in the text itself
    range: tuple = (0, 0)
    anchors: list = field(default_factory=list)  # bookmarks that links in the text jump to
    caption: bool = False  # holds a SEQ field

    @property
    def text(self):
        return "".join(span.text for span in self.spans)

    @property
    def listed(self):
        """Its text for a plain list."""
        return "".join(text_with_address("".join(span.text for span in spans), link) for link, spans in groupby(self.spans, lambda span: span.link))


@dataclass
class Table:
    rows: list = field(default_factory=list)  # (properties of the row, blocks of each cell)
    cells: list = field(default_factory=list)
    blocks: list = field(default_factory=list)


@dataclass
class Field:
    separated: bool
    code: str = ""
    kind: str = ""
    link: str = ""
    result: bool = False  # past the separator, where the text that Word shows stands
    silent: bool = False
    shown: bool = False
    look: dict | None = None  # of the last run of the code
    form: int | None = None  # where the Data stream describes the form field
    object: str = ""  # the program of an embedded object that has not been converted


class DocumentWriter:
    """The text of one document with its formats, and the HTML made of it."""

    def __init__(self, main, table, data, folder, options, objects):
        self.main, self.table, self.data = main, table, data
        self.begin(folder, options, objects)
        version, language, flags = _u16(main, 2), _u16(main, 6), _u16(main, 10)
        self.old = version < 0xC1
        self.bytes = self.old and not flags & 0x1000  # Word 95 for East Asia already writes UTF-16
        self.controls = _OLD_CONTROLS if self.old else CONTROL_CHARACTERS
        self.codec = "mac_roman" if _u16(main, 0x14) == 256 else _LANGUAGES.get(language & 0x3FF, "cp1252")
        if flags & 0x100:
            raise UnsupportedSource(UNKNOWN_ENCRYPTION_MESSAGE)  # before Word 6
        if self.old:
            self.table = self.data = main
            counts = struct.unpack_from("<8i", main, 0x34)
        else:
            words = 34 + 2 * _u16(main, 32)
            longs = words + 2 + 4 * _u16(main, words)
            counts = struct.unpack_from("<8i", main, words + 14)
            self.pair_count, self.pairs = _u16(main, longs), longs + 2
        starts = [0, *accumulate(max(0, count) for count in counts)]
        self.stories = dict(zip(_STORIES, zip(starts, starts[1:])))
        self.pieces, self.text = self.read_text(starts[-1])
        self.piece_starts = [piece.start for piece in self.pieces]
        self.characters = self.optional(lambda: self.read_formats("characters"), [[], [], []])
        self.paragraphs = self.optional(lambda: self.read_formats("paragraphs"), [[], [], []])
        self.section_ends = set(_plc(self.part("sections"), 12)[0][1:])
        self.note_marks = {cp: (kind[:-1], index) for kind in ("footnotes", "endnotes")
                           for index, cp in enumerate(_plc(self.part(kind), 2)[0][:-1])}
        self.note_places = sorted(self.note_marks)
        self.fonts = self.optional(self.read_fonts, [])
        self.sheet = self.optional(self.read_styles, {})
        self.numbering = self.optional(self.read_lists, ListNumbering(None))
        self.shapes = self.optional(self.read_shapes, {})
        self.blips = self.optional(self.read_blips, [])

    def begin(self, folder, options, objects):
        """What the reader of Rich Text Format, which writes its pages with this class, needs as well."""
        self.folder, self.options, self.objects = folder, options, objects
        self.warnings, self.parts, self.notes, self.fields = [], {}, [], []
        self.cache, self.pictures, self.inline, self.place, self.quiet, self.cells = {}, {}, {}, "", False, 0
        self.anchors, self.files, self.converted, self.boxes, self.quoted, self.media, self.automatic = {}, [], 0, 0, 0, 0, None

    def optional(self, read, default):
        """A part whose damage costs that part, not the document."""
        try:
            return read()
        except (struct.error, IndexError, ValueError, KeyError, OverflowError, RecursionError):
            self.warnings.append("Parts of this document are damaged and were left out; compare it with the original.")
            return default

    def pair(self, name):
        """Offset and length of a table."""
        index, old = _TABLES[name]
        if self.old:
            if _u16(self.main, 2) < 0x65:  # Word 2 keeps its tables elsewhere
                return 0, 0
            return struct.unpack_from("<Ii", self.main, old) if old else (0, 0)
        return struct.unpack_from("<Ii", self.main, self.pairs + 8 * index) if index < self.pair_count else (0, 0)

    def part(self, name):
        start, size = self.pair(name)
        return self.table[start:start + max(0, size)]

    # Text and formats ---------------------------------------------------------------------------------------

    def read_text(self, total):
        clx, position, self.modifiers = self.part("pieces"), 0, []
        while clx[position:position + 1] == b"\1":
            size = _u16(clx, position + 1)
            self.modifiers.append(clx[position + 3:position + 3 + size])
            position += 3 + size
        pieces, parts, room = [], [], len(self.main)
        if clx[position:position + 1] == b"\2":
            positions, entries = _plc(clx[position + 5:position + 5 + _u32(clx, position + 1)], 8)
        else:
            positions, entries = (0, total), [struct.pack("<HIH", 0, _u32(self.main, 0x18), 0)]
        for start, end, entry in zip(positions, positions[1:], entries):
            _, offset, modifier = struct.unpack("<HIH", entry)
            width = 1 if self.bytes else 2
            if not self.old and offset & 0x40000000:
                offset, width = (offset & 0x3FFFFFFF) // 2, 1
            if start != (pieces[-1].end if pieces else 0) or end <= start or (room := room - (end - start)) < 0:
                break  # damaged, or made to unpack without end
            data = self.main[offset:offset + width * (end - start)]
            if width == 1:
                text = data.decode("latin-1" if self.old else "cp1252", "replace")
            else:
                text = "".join(map(chr, struct.unpack(f"<{len(data) // 2}H", data[:len(data) // 2 * 2])))
            pieces.append(Piece(start, end, offset, width, modifier))
            parts.append(text.ljust(end - start, "\0"))
        if not pieces:
            raise UnsupportedSource(DAMAGED_MESSAGE)
        return pieces, "".join(parts)

    def read_formats(self, name):
        """(starts, ends, property bytes) of the runs in the 512-byte pages a table points to."""
        data, wide, runs = self.part(name), 2 if self.old else 4, []
        count = max(0, (len(data) - 4) // (4 + wide))
        for number in dict.fromkeys(struct.unpack_from(f"<{count}{'H' if self.old else 'I'}", data, 4 * (count + 1)) if count else ()):
            number &= 0x3FFFFF
            page = self.main[512 * number:512 * number + 512]
            if len(page) < 512 or not page[511] or page[511] > 101:
                continue
            count = page[511]
            offsets = struct.unpack_from(f"<{count + 1}I", page)
            for index, (start, end) in enumerate(zip(offsets, offsets[1:])):
                if name == "characters":
                    place = 2 * page[4 * (count + 1) + index]
                    found = page[place + 1:place + 1 + page[place]] if place else b""
                else:
                    place = 2 * page[4 * (count + 1) + index * (7 if self.old else 13)]
                    size, place = 2 * page[place] - 1, place + 1
                    if size < 0:
                        size, place = 2 * page[place], place + 1
                    found = page[place:place + size]
                if start < end:
                    runs.append((start, end, found))
        runs.sort(key=itemgetter(0))
        return [list(column) for column in zip(*runs)] or [[], [], []]

    def locate(self, cp):
        """The piece of a character and its byte offset."""
        piece = self.pieces[max(0, bisect_right(self.piece_starts, cp) - 1)]
        return piece, piece.offset + (cp - piece.start) * piece.width

    def sprms(self, data, depth=0):
        """(code, operand) of each property modifier."""
        if self.old:
            yield from self.old_sprms(data)
            return
        position = 0
        while position + 2 <= len(data):
            code = _u16(data, position)
            position += 2
            size = _OPERAND_SIZES[code >> 13]
            if size is None and code in {0xD606, 0xD608}:
                size = int.from_bytes(data[position:position + 2], "little") - 1
                position += 2
            elif size is None:
                size = data[position] if position < len(data) else 0
                position += 1
                if code == 0xC615 and size == 255:  # tab stops: deleted ones of 4 bytes each, added ones of 3
                    deleted = 4 * int.from_bytes(data[position:position + 1])
                    size = 2 + deleted + 3 * int.from_bytes(data[position + 1 + deleted:position + 2 + deleted])
            operand = data[position:position + size]
            position += max(0, size)
            if code in _MOVED and depth < 2:
                start = int.from_bytes(operand, "little")
                size = int.from_bytes(self.data[start:start + 2], "little")
                yield from self.sprms(self.data[start + 2:start + 2 + size], depth + 1)
            else:
                yield code, operand

    @staticmethod
    def old_sprms(data):
        position = 0
        while position < len(data):
            code = data[position]
            size, position = _OLD_SIZES.get(code, 1), position + 1
            if size == -2:
                size, position = int.from_bytes(data[position:position + 2], "little") - 1, position + 2
            elif size == -1:
                size, position = int.from_bytes(data[position:position + 1]), position + 1
            operand = data[position:position + max(0, size)]
            position += len(operand)
            if len(operand) < size:
                return
            yield _OLD_CODES.get(code, 0) if code != 120 else 0, operand[:3] + b"\0" if code == 74 else operand

    def piece_sprms(self, modifier):
        """The modifiers a fast save hung on a whole piece."""
        if modifier & 1:
            yield from self.sprms(self.modifiers[modifier >> 1]) if modifier >> 1 < len(self.modifiers) else ()
        elif modifier:
            code = modifier >> 1 & 0x7F
            yield 0x260A if code == 0x0C else _OLD_CODES.get(code, 0), bytes([modifier >> 8])

    @staticmethod
    def apply(sprms, names, props, base):
        for code, operand in sprms:
            if code == 0x2A33:  # sprmCPlain
                props.clear()
            name = names.get(code)
            if name is None:
                continue
            value = operand if code in _RAW else int.from_bytes(operand, "little")
            if code in _TOGGLES and value & 0x80:
                value = base.get(name, 0) ^ (value & 1)
            props[name] = value
        return props

    def style(self, index):
        """A style with everything it inherits."""
        if index not in self.cache:
            chain, number = [], index
            while number in self.sheet and number not in chain and len(chain) < 50:
                chain.append(number)
                number = self.sheet[number][2]
            result = _Style()
            for number in reversed(chain):
                sti, name, _, result.kind, paragraph, character = self.sheet[number]
                result.name = _STYLE_NAMES.get(sti) or name.lower()
                if 1 <= sti <= 9:
                    result.paragraph["outline"] = sti - 1
                self.apply(self.sprms(paragraph), _PARAGRAPH, result.paragraph, {})
                self.apply(self.sprms(character), _CHARACTER, result.character, result.character)
            self.cache[index] = result
        return self.cache[index]

    def paragraph_props(self, cp):
        """Style and properties of the paragraph whose mark stands at cp."""
        piece, offset = self.locate(cp)
        starts, ends, found = self.paragraphs
        index = bisect_right(starts, offset) - 1
        data = found[index] if index >= 0 and offset < ends[index] else b""
        key = data, piece.modifier
        if key not in self.cache:
            style = int.from_bytes(data[:2], "little")
            props = dict(self.style(style).paragraph)
            props.pop("style", None)
            self.apply(self.sprms(data[2:]), _PARAGRAPH, props, {})
            self.apply(self.piece_sprms(piece.modifier), _PARAGRAPH, props, {})
            self.cache[key] = props.get("style", style), props
        return self.cache[key]

    def run(self, cp, end, style):
        """Where the run at cp ends, and its look."""
        piece, offset = self.locate(cp)
        starts, ends, found = self.characters
        index = bisect_right(starts, offset) - 1
        data, stop = b"", starts[index + 1] if index + 1 < len(starts) else offset + (end - cp) * piece.width
        if index >= 0 and offset < ends[index]:
            data, stop = found[index], ends[index]
        key = style, data, piece.modifier
        if key not in self.cache:
            base = self.style(style).character
            direct = self.apply(self.sprms(data), _CHARACTER, {}, base)
            self.apply(self.piece_sprms(piece.modifier), _CHARACTER, direct, base)
            named = self.style(direct["style"]).character if direct.get("style") else {}
            look = {**base, **named, **direct}
            look["heavy"], look["bold"] = bool(look.get("bold")), bool(direct.get("bold", named.get("bold")))
            look["italic"] = bool(direct.get("italic", named.get("italic")))
            look["coded"] = bool(direct.get("style") and CODE_STYLE_PATTERN.fullmatch(self.style(direct["style"]).name))
            self.cache[key] = look
        return min(end, piece.end, cp + max(1, -(-(stop - offset) // piece.width))), self.cache[key]

    def read_styles(self):
        """{index: (built-in number, name, parent, kind, paragraph sprms, character sprms)}"""
        data, sheet = self.part("styles"), {}
        if not data:
            return sheet
        position, count, base = 2 + _u16(data, 0), _u16(data, 2), _u16(data, 4)
        for index in range(count):
            if position + 2 > len(data):
                break
            size = _u16(data, position)
            style, position = data[position + 2:position + 2 + size], position + 2 + size
            if len(style) < base or not base:
                continue
            sti, kind, sizes = (_u16(style, place) for place in (0, 2, 4))
            if self.old:
                name = style[base + 1:base + 1 + style[base]].decode(self.codec, "replace")
                place = base + 2 + style[base]
            else:
                name = style[base + 2:base + 2 + 2 * _u16(style, base)].decode("utf-16-le", "replace")
                place = base + 4 + 2 * _u16(style, base)
            changes = []
            for _ in range(sizes & 15):
                place += place & 1
                size = int.from_bytes(style[place:place + 2], "little")
                changes.append(style[place + 2:place + 2 + size])
                place += 2 + size
            paragraph = character = b""
            if kind & 15 == 1 and changes:
                paragraph, character = changes[0][2:], b"".join(changes[1:2])
            elif kind & 15 == 2:
                character = b"".join(changes[:1])
            sheet[index] = sti & 0xFFF, name.split(",")[0], kind >> 4, kind & 15, paragraph, character
        return sheet

    def read_fonts(self):
        """(name, character set) of the fonts."""
        data, names, position = self.part("fonts"), [], 2 if self.old else 4
        while position < len(data):
            entry = data[position + 1:position + 1 + data[position]]
            position += 1 + data[position]
            name = entry[5:].split(b"\0")[0].decode("cp1252", "replace") if self.old else \
                entry[39:].decode("utf-16-le", "replace").split("\0")[0]
            names.append((name, entry[3] if len(entry) > 3 else 0))
        return names

    def read_lists(self):
        """Word's list tables as the numbering of docx_structure."""
        numbering, table = ListNumbering(None), self.table

        def level(position):
            start, form, flags = struct.unpack_from("<iBB", table, position)
            start = start if 0 <= start < 0x8000 else 0
            character, paragraph, limit = table[position + 24:position + 27]
            place = position + 28 + character + paragraph
            size = _u16(table, place)
            text = "".join(f"%{ord(char) + 1}" if char < "\t" else char
                           for char in table[place + 2:place + 2 + 2 * size].decode("utf-16-le", "replace"))
            name = "none" if form == 255 else LIST_NUMBER_FORMATS[form] if form < len(LIST_NUMBER_FORMATS) else str(form)
            return ListLevel(start, name, text, limit if flags & 8 else None, bool(flags & 4)), place + 2 + 2 * size

        start, size = self.pair("lists")
        if not size:
            return numbering
        definitions, count = {}, _u16(table, start)
        position = start + 2 + 28 * count
        for index in range(count):
            head = start + 2 + 28 * index
            levels = definitions[_u32(table, head)] = {}
            for number in range(1 if table[head + 26] & 1 else 9):
                levels[number], position = level(position)
        start, size = self.pair("list overrides")
        if not size:
            return numbering
        count = _u32(table, start)
        position = start + 4 + 16 * count
        for index in range(count):
            head = start + 4 + 16 * index
            key = _u32(table, head)
            levels, starts = dict(definitions.get(key, {})), {}
            position += 4
            for _ in range(table[head + 12]):
                first, flags = struct.unpack_from("<iI", table, position)
                position += 8
                if flags & 0x20:
                    levels[flags & 15], position = level(position)
                    first = levels[flags & 15].start
                if flags & 0x10:
                    starts[flags & 15] = first if 0 <= first < 0x8000 else 0
            numbering.nums[index + 1] = key, levels, starts
        return numbering

    # Drawings -----------------------------------------------------------------------------------------------

    def read_shapes(self):
        """{shape id: [(id, properties) of the shape or of each shape in the group]} for all drawings."""
        data, shapes = self.part("drawings"), {}

        def group(position, end, top, depth):
            found = []
            for _, kind, start, stop in _records(data, position, end):
                inner = self.shape(data, start, stop) if kind == 0xF004 else \
                    group(start, stop, False, depth + 1) if kind == 0xF003 and depth < 20 else []
                if top and inner:
                    shapes[inner[0][0]] = inner
                found += inner
            return found

        position = 0
        while position + 8 <= len(data):
            kind, size = struct.unpack_from("<HI", data, position + 2)
            if kind == 0xF002:
                for _, inner, start, stop in _records(data, position + 8, min(position + 8 + size, len(data))):
                    if inner == 0xF003:
                        group(start, stop, True, 0)
            position += 8 + size + 1  # a byte that says which story the next drawing belongs to
        return shapes

    @staticmethod
    def shape(data, position, end):
        """[(id, {property: number or bytes})] of a shape container."""
        number, props = 0, {}
        for count, kind, start, stop in _records(data, position, end):
            if kind == 0xF00A:
                number = _u32(data, start)
            elif kind in {0xF00B, 0xF121, 0xF122}:
                extra = start + 6 * count
                for index in range(min(count, (stop - start) // 6)):
                    code, value = struct.unpack_from("<HI", data, start + 6 * index)
                    if code & 0x8000:
                        props[code & 0x3FFF], extra = data[extra:min(extra + value, stop)], extra + value
                    else:
                        props[code & 0x3FFF] = value
        return [(number, props)]

    def read_blips(self):
        """Where the pictures of floating shapes stand: (data, start, end) of each picture record."""
        data, found = self.part("drawings"), []
        for _, kind, start, stop in _records(data, 0, len(data)):
            for _, inner, first, last in _records(data, start, stop) if kind == 0xF000 else ():
                for _, entry, place, limit in _records(data, first, last) if inner == 0xF001 else ():
                    if entry != 0xF007:
                        found.append((data, place - 8, limit))
                    elif place + 36 <= limit:
                        offset, own = _u32(data, place + 28), place + 36 + data[place + 33]
                        found.append((data, own, limit) if own + 8 < limit else (self.main, offset, len(self.main)))
            break  # the drawings follow
        return found

    def blip(self, data, position, end):
        """An <img> for a picture record; empty when nothing can be shown."""
        for instance, kind, start, stop in _records(data, position, end):
            if not 0xF018 <= kind <= 0xF117:
                return ""
            start += 32 if instance & 1 else 16
            if kind in {0xF01A, 0xF01B, 0xF01C}:
                width, height, size, packed = struct.unpack_from("<iiIB", data, start + 20)
                picture = data[start + 34:min(start + 34 + size, stop)]
                if not packed:
                    try:
                        picture = zlib.decompressobj().decompress(picture, MAX_UNZIPPED_BYTES)
                    except zlib.error:
                        return ""
                if kind == 0xF01B and 0 < width < 914400 * 22 and 0 < height < 914400 * 22:
                    picture = with_wmf_size_header(picture, width // 635, height // 635)
            else:
                picture = data[start + 1:stop]
            return self.save(picture)
        return ""

    def save(self, picture):
        """Write a picture into the folder and return its name."""
        suffix = next((suffix for mark, suffix in ((b"\x89PNG", ".png"), (b"\xff\xd8\xff", ".jpg"), (b"GIF8", ".gif"))
                       if picture.startswith(mark)), None)
        if not picture:
            return ""
        key = sha256(picture).digest()
        if key not in self.pictures:
            if suffix is None:
                drawn, suffix = convert_to_png(picture), ".png"
                if drawn is None:
                    return ""
                self.warnings.append("Pictures that browsers cannot show (EMF, WMF, TIFF) were redrawn as PNG.")
                progress.report(len(self.pictures) + 1, len(self.pictures) + 2)
            else:
                drawn = picture
            self.pictures[key] = f"image{len(self.pictures) + 1}{suffix}"
            (self.folder / self.pictures[key]).write_bytes(drawn)
        return self.pictures[key]

    def image(self, name, props):
        """An <img> with the alternative text of its shape; _NO_ALT waits for a caption."""
        alt = props.get(0x0381, b"")
        alt = " ".join(alt.decode("utf-16-le", "replace").split("\0")[0].split()) if isinstance(alt, bytes) else ""
        if name:  # one picture can stand in the text any number of times
            self.media += (self.folder / name).stat().st_size
            if self.media > min(self.options.max_uncompressed_bytes, self.options.max_output_bytes // 2):
                self.warnings.append("Pictures were left out where the Markdown would have become too large.")
                return "[Picture not included]"
        else:
            self.warnings.append("Some pictures are missing, linked, or in a format that cannot be shown.")
            if not alt and isinstance(props.get(0x0105), bytes):  # the name or path of the file it was made from
                alt = re.split(r"[\\/]", props[0x0105].decode("utf-16-le", "replace").split("\0")[0])[-1]
            return escape(f"[Picture not included{': ' + alt if alt else ''}]")
        return f'<img src="{name}" {f"alt=" + chr(34) + escape(alt) + chr(34) if meaningful_alt_text(alt) else _NO_ALT}>'

    def old_object(self, number, paragraph, look):
        """What stands for an embedded object in Word 6 and 95, where the object's folder holds the picture."""
        if self.embed(paragraph, look, number):
            return ""
        return self.image(self.save(self.objects.preview(number)), {})

    def inline_picture(self, offset, *_):
        """The picture that a character stands for."""
        if offset not in self.inline:
            self.inline[offset] = self.read_picture(offset)
        name, props = self.inline[offset]
        return "" if name is None else self.image(name, props)

    def read_picture(self, offset):
        """Name and shape properties of a picture in the Data stream; the name is None where there is no picture."""
        size, header, mode = struct.unpack_from("<iHH", self.data, offset)
        position, end = offset + header, min(offset + size, len(self.data))
        if mode == 8:  # before Word 97: a bare WMF
            return self.save(with_wmf_size_header(self.data[position:end], *struct.unpack_from("<HH", self.data, offset + 28))), {}
        if mode == 0x66:  # the name of a linked file
            position += 1 + self.data[position]
        props, name = {}, ""
        for _, kind, start, stop in _records(self.data, position, end):
            if kind == 0xF004:
                props = self.shape(self.data, start, stop)[0][1]
            elif not name:
                own = start + 36 + self.data[start + 33] if kind == 0xF007 and start + 36 <= stop else start - 8
                name = self.blip(self.data, own, stop)
        return name if name or 0x0104 in props else None, props

    # Stories: ranges of the text --------------------------------------------------------------------------------

    def paragraph_end(self, cp, end):
        for match in _BREAKS.finditer(self.text, cp, end):
            if match[0] != "\x0c" or match.end() in self.section_ends:
                return match.end()
        return end

    def story(self, cp, end):
        """The blocks of a range: paragraphs, and tables of cells that hold blocks."""
        cp, end = max(0, cp), min(end, len(self.text))
        outer, self.fields, place = self.fields, [], self.place  # a text box in a field has fields of its own
        marks, begun = self.field_marks(cp, end), None
        levels = [Table()]  # the first is the page itself
        while cp < end:
            stop = self.paragraph_end(cp, end)
            style, props = self.paragraph_props(stop - 1)
            depth = min(max(1, props.get("depth", 1)), 20) if props.get("table") else 0
            while len(levels) > depth + 1:
                table = self.close(levels.pop())
                levels[-1].blocks.append(table)
            while len(levels) < depth + 1:
                levels.append(Table())
            level, mark = levels[-1], self.text[stop - 1]
            self.place = "cell" if depth else place
            if props.get("row end") and depth:
                self.count(len(level.cells))
                level.rows.append((props, level.cells))
                level.cells, level.blocks, begun = [], [], None
                cp = stop
                continue
            paragraph = begun or Paragraph(place=self.place, range=(cp, stop))
            paragraph.style, paragraph.name, paragraph.props = style, self.style(style).name, props
            paragraph.range = paragraph.range[0], stop
            self.read_runs(paragraph, cp, stop - (mark in "\r\x07\x0c"), marks)
            cell_end = depth and (mark == "\x07" if depth == 1 else props.get("cell end"))
            _, look = self.run(stop - 1, stop, style)
            cp = stop
            unmarked = look.get("deleted") or look.get("hidden") and not self.options.include_hidden
            initial = props.get("drop cap", 0) & 7 and 0 < len(paragraph.text.strip()) < 4
            if (unmarked or initial) and not cell_end and mark == "\r":
                begun = paragraph  # without its mark it runs on into the next paragraph
                continue
            begun = None
            self.number(paragraph)
            level.blocks.append(paragraph)
            if cell_end:
                level.cells.append(level.blocks)
                level.blocks = []
        if begun is not None:
            levels[-1].blocks.append(begun)
        while len(levels) > 1:
            table = self.close(levels.pop())
            levels[-1].blocks.append(table)
        self.fields, self.place = outer, place
        return levels[0].blocks

    def count(self, cells):
        self.cells += cells
        if self.cells > self.options.max_cells:
            raise UnsupportedSource(f"This file has more than {self.options.max_cells:,} table cells. Split it into smaller files.")

    @staticmethod
    def close(table):
        if table.blocks or table.cells:  # the file ends inside a row
            table.rows.append(({}, table.cells + ([table.blocks] if table.blocks else [])))
        return table

    def field_marks(self, cp, end):
        """{cp of a mark: (kind, has a result)}; marks without a partner are left out."""
        marks, open_fields = {}, []
        for match in _FIELD_MARKS.finditer(self.text, cp, end):
            if match[0] == "\x13":
                open_fields.append([match.start()])
            elif open_fields and match[0] == "\x14":
                open_fields[-1].append(match.start())
            elif open_fields:
                begin, *separators = open_fields.pop()
                if len(open_fields) >= MAX_NESTED_FIELDS:
                    continue
                marks[begin], marks[match.start()] = ("begin", bool(separators)), ("end", bool(separators))
                if separators:
                    marks[separators[0]] = ("separator", True)
        return marks

    def number(self, paragraph):
        """Set the list label Word shows before a paragraph."""
        index, level = paragraph.props.get("list", 0), min(paragraph.props.get("level", 0), 8)
        index = index - 0x10000 if index > 0x7FFF else index
        automatic, self.automatic = self.automatic, None
        contents = re.fullmatch(r"toc ([1-9])|table of figures", paragraph.name)
        if contents and paragraph.text.strip():
            paragraph.item = "bullet", "", int(contents[1] or 1) - 1, "contents"
        elif index not in {0, -2047} and (label := self.numbering.next(abs(index), level)):
            # "List Bullet 2" is its own one-level list; the depth is in the style name.
            depth = re.fullmatch(r"list (?:bullet|number) ([2-5])", paragraph.name)
            paragraph.item = *label, int(depth[1]) - 1 if depth and not level else level, abs(index)
        elif kind := paragraph.props.get("auto level"):
            self.number_automatically(paragraph, kind, automatic)

    def number_automatically(self, paragraph, kind, before):
        """The bullets and numbers of Word 6: every paragraph carries its own format, the count runs on from its neighbours."""
        data = paragraph.props.get("auto number", b"")
        if kind == 12 or len(data) < 20:  # a paragraph that is passed over
            self.automatic = before
            return
        text = data[20:52].decode(self.codec, "replace")
        prefix, suffix, form = text[:data[1]], text[data[1]:data[1] + data[2]], data[0]
        level = kind - 1 if kind < 10 else 0
        if kind == 11 or form >= len(LIST_NUMBER_FORMATS) - 1:
            paragraph.item = "bullet", "", 0, "automatic"
            return
        counts = {key: value for key, value in (before or {}).items() if key <= level}  # {level: (format, count, label)}
        last = counts.get(level)
        count = last[1] + 1 if last and last[0] == form else _u16(data, 10)
        label = prefix + format_list_number(count, LIST_NUMBER_FORMATS[form])
        if data[3] & 4 and level:
            label = counts.get(level - 1, (0, 0, ""))[2] + label
        self.automatic = {**counts, level: (form, count, label)}
        paragraph.item = "ordered", label + suffix, level, "automatic"

    # Runs: text of one paragraph ----------------------------------------------------------------------------------

    def read_runs(self, paragraph, cp, end, marks):
        while cp < end:
            stop, look = self.run(cp, end, paragraph.style)
            following = bisect_right(self.note_places, cp)
            if following < len(self.note_places):  # a note mark is a run of its own
                stop = min(stop, self.note_places[following])
            deleted, hidden = look.get("deleted"), look.get("hidden") and not self.options.include_hidden
            text, gone, position = self.text[cp:stop], deleted or hidden, 0
            if gone and text.strip("\r\x07 \x13\x14\x15") and not self.quiet:
                self.warnings.append(DELETIONS_WARNING if deleted else HIDDEN_TEXT_WARNING)
            if not gone and cp in self.note_marks:
                self.put(paragraph, {**look, "script": 0}, "", self.note(*self.note_marks[cp]))
            if look.get("symbol") and not gone:
                font, code = struct.unpack("<HH", look["symbol"][:4].ljust(4, b"\0"))
                symbols = "".join(symbol_character(self.font(font)[0], code) for char in text if char not in "\r\x07")
                self.put(paragraph, look, symbols, plain=True)
                cp = stop
                continue
            for match in self.controls.finditer(text):
                if not gone:
                    self.put(paragraph, look, text[position:match.start()])
                position, place = match.end(), cp + match.start()
                if place in marks:
                    self.field_mark(paragraph, look, *marks[place], gone)
                elif gone:
                    continue
                elif match[0] in "\x0b\x0c\x0e":
                    self.put(paragraph, look, "\n", "<br>")
                elif match[0] == "\x1e":
                    self.put(paragraph, look, "\u2011")
                elif match[0] == "\x01" and look.get("data") and self.fields:
                    self.fields[-1].form = look.get("location")
                elif match[0] == "\x01" and look.get("location") is not None and look.get("special") and (
                        not self.quiet or self.quiet == HEADER_OR_FOOTER and not look.get("object")):
                    show = self.old_object if self.old and look.get("object") else self.inline_picture
                    self.put(paragraph, look, "", self.optional(lambda: show(look["location"], paragraph, look), ""))
                elif match[0] == "\x08" and look.get("special"):
                    self.anchor(paragraph, look, place)
            if not gone:
                self.put(paragraph, look, text[position:])
            cp = stop

    def font(self, index):
        return self.fonts[index] if index < len(self.fonts) else ("", 0)

    def readable(self, text, name, charset):
        """Text of a run in Unicode: old files have bytes in it, symbol fonts their own characters."""
        if self.bytes:
            text = "".join(symbol_character(name, ord(char)) for char in text) if charset == 2 else \
                text.encode("latin-1", "replace").decode(WINDOWS_CHARSETS.get(charset, self.codec), "replace")
        elif charset == 2:
            text = re.sub("[!-\xff]", lambda match: symbol_character(name, ord(match[0])), text)
        if _ODD.search(text):
            text = text.encode("utf-16-le", "surrogatepass").decode("utf-16-le", "replace").replace("\ufffe", "").replace("\uffff", "")
            fonts = (name,) if name.startswith("WP ") else (name, "Symbol")  # Word takes them for symbols in any font
            text = re.sub("[\uf000-\uf0ff]", lambda match: next(
                filter(None, (symbol_character(font, ord(match[0])) for font in fonts)), match[0]), text)
        return text

    def put(self, paragraph, look, text, html=None, plain=False):
        """Add text to the paragraph, or to the code of the field it stands in."""
        if not text and not html:
            return
        link, page = "", False
        for entry in reversed(self.fields):
            if not entry.result:
                entry.code += text
                entry.look = look
                return
            if entry.silent:
                return
            entry.shown = True
            link, page = link or entry.link, page or entry.kind in _PAGE_FIELDS
        symbols = text[0] >= "\uf000" if text else False
        name, charset = self.font(look.get("other font" if symbols else "font", look.get("font", 0)))
        if html is None and not plain:
            text = self.readable(text, name, charset)
        if html and html.startswith("<img"):
            look = {**look, "bold": 0, "italic": 0, "script": 0, "strike": 0}
        paragraph.spans.append(Span(
            link, look["bold"], look["italic"], {1: "sup", 2: "sub"}.get(look.get("script"), ""), bool(look.get("strike")),
            look["coded"], _PAGE if page else name.lower(), look["heavy"], escape(text, quote=False) if html is None else html, text))

    def anchor(self, paragraph, look, cp):
        """What floats at this place: pictures in the text, text boxes after the paragraph."""
        shapes, boxes = self.floating
        for number, props in self.shapes.get(shapes.get(cp), ()):
            told = number in boxes
            if told:
                paragraph.after += self.box(boxes.pop(number))
            if isinstance(props.get(0x00C0), bytes):  # WordArt
                self.put(paragraph, look, " ".join(props[0x00C0].decode("utf-16-le", "replace").split("\0")[0].split()))
            if 0 < props.get(0x0104, 0) <= len(self.blips):
                if self.quiet in {False, HEADER_OR_FOOTER}:
                    self.put(paragraph, look, "", self.optional(
                        lambda: self.image(self.blip(*self.blips[props[0x0104] - 1]), props), ""))
            elif not isinstance(props.get(0x00C0), bytes) and not told:
                self.put(paragraph, look, self.described(props), plain=True)

    @staticmethod
    def described(props):
        """The alternative text of a drawing of which nothing else can be shown, such as an arrow."""
        alt = " ".join(props[0x0381].decode("utf-16-le", "replace").split("\0")[0].split()) if isinstance(props.get(0x0381), bytes) else ""
        return f"[Drawing not included: {description_without_path(alt)}]" if meaningful_alt_text(alt) else ""

    def box(self, story):
        """The text of a box, which stands outside the line it is anchored in."""
        if self.boxes >= 5:
            return []
        place, self.place, self.boxes = self.place, self.place or "box", self.boxes + 1
        blocks = self.story(*story)
        self.place, self.boxes = place, self.boxes - 1
        return blocks

    def field_mark(self, paragraph, look, kind, separated, invisible):
        if kind == "begin":
            self.fields.append(Field(separated))
        elif self.fields and kind == "separator":
            entry = self.fields[-1]
            entry.result, entry.kind = True, (entry.code.split() or [""])[0].upper()
            entry.link, entry.silent = self.link(entry.code), entry.kind in _SILENT_FIELDS
            paragraph.caption = paragraph.caption or entry.kind == "SEQ"
            if entry.kind == "EMBED" and not invisible and not self.quiet:
                entry.object = (entry.code.split() + [""])[1]
                if look.get("location") is not None and "chart" not in entry.object.lower():
                    entry.silent = self.optional(lambda: self.embed(paragraph, look, look["location"]), False)
                if not entry.silent and not entry.shown and not embedded_files.PICTURE_PROGRAM_PATTERN.search(entry.object):
                    self.warnings.append(embedded_files.NOT_CONVERTED_WARNING)
        elif self.fields:
            entry = self.fields.pop()
            name = (entry.code.split() or [""])[0].upper()
            if invisible:
                return
            if entry.object and not entry.shown and not entry.silent:
                self.put(paragraph, look, f"[Embedded object: {entry.object}]")
            elif name in {"FORMCHECKBOX", "FORMDROPDOWN"} and entry.form is not None and not entry.shown:
                self.put(paragraph, look, self.optional(lambda: self.form_value(entry.form), ""))
            elif name in {"MACROBUTTON", "GOTOBUTTON"} and not entry.shown:
                self.put(paragraph, entry.look or look, (entry.code.split(None, 2) + ["", ""])[2].strip())
            elif name == "SYMBOL" and not entry.shown:
                words = [quoted or word for quoted, word in FIELD_ARGUMENT_PATTERN.findall(entry.code)]
                font = words[words.index("\\f") + 1] if "\\f" in words[:-1] else ""
                if len(words) > 1 and words[1].isdigit() and int(words[1]) < 0x10000:
                    self.put(paragraph, look, symbol_character(font, int(words[1])), plain=True)
            elif name in GENERATED_FIELDS and not entry.shown:
                self.put(paragraph, look, generated_field_text(entry.code), plain=True)

    def link(self, code):
        """The target of a HYPERLINK field, unless a click on it would run something."""
        target = _link_target(code)
        if url_scheme(target) in {"", "http", "https", "mailto"}:
            return target
        self.warnings.append("Unsupported link scheme removed.")
        return ""

    def form_value(self, offset):
        """What a check box or a drop-down list shows."""
        position = offset + _u16(self.data, offset + 4)
        bits, position = _u16(self.data, position + 4), position + 10
        state = bits >> 2 & 31
        position += 4 + 2 * _u16(self.data, position)
        if state == 25:
            state = _u16(self.data, position)
        if bits & 3 == 1:
            return "\u2611" if state else "\u2610"
        position += 2
        for _ in range(5):  # formats and help texts
            position += 4 + 2 * _u16(self.data, position)
        entries = _strings(self.data[position:position + 0x10000])
        return entries[state][0] if state < min(len(entries), _u16(self.data, position + 2)) else ""

    def embed(self, paragraph, look, number):
        """Convert an embedded file; True when its Markdown takes the place of the preview picture."""
        # A file inside a file may hold fewer of them: 50 in each of 50 in each of 50 would never end.
        found = self.objects.file(number) if self.converted < _MAX_OBJECTS // 10 ** embedded_files.nesting_depth else None
        if found is None:
            return False
        self.converted += 1
        progress.report(self.converted, self.converted + 1)
        name, data, icon = found
        suffix = name[name.rfind("."):].lower()
        markdown, warnings = convert_embedded_file(data, name, self.options)
        self.warnings += warnings
        kind = _KINDS.get(suffix, "file")
        if name == "object" + suffix:
            name = f"{kind} {self.converted}"
        if not markdown:
            if icon:
                self.put(paragraph, look, f"[Embedded file: {name}]")
            return False
        token = new_placeholder_block()
        self.parts[token] = markdown
        if icon or self.place:
            self.files.append(f"<h3>{escape(name)}</h3><div>{token}</div>")
            self.put(paragraph, look, f"[Embedded file: {name}]")
        else:
            paragraph.after.append(f"<p><em>Embedded {kind}:</em></p><div>{token}</div>")
        return True

    def note(self, kind, index):
        """A reference like those of the .docx path; its note goes to the list at the end."""
        if self.quiet or (kind, index) in self.notes:
            return ""
        self.notes.append((kind, index))
        token = new_placeholder_block()
        self.parts[token] = f'<sup><a href="#{kind}-{index + 1}" id="{kind}-ref-{index + 1}">[{len(self.notes)}]</a></sup>'
        return token

    def html(self, paragraph):
        spans = paragraph.spans
        if any(span.link.startswith("#") for span in spans):
            spans = [span._replace(link=self.anchors.get(span.link[1:], "")) if span.link.startswith("#") else span for span in spans]
        return _nest(spans).replace(_NO_ALT, 'alt="Word document image"')

    # What needs the whole text ------------------------------------------------------------------------------------

    def resolve_links(self, blocks):
        """Point links inside the document at headings, or at an anchor put before their paragraph."""
        paragraphs = list(all_paragraphs(blocks))
        wanted = {span.link[1:] for paragraph in paragraphs for span in paragraph.spans if span.link.startswith("#")}
        if not wanted:
            return
        slugs, used = {}, {}
        for paragraph in paragraphs:
            if self.heading(paragraph):
                slug = re.sub(r"[^\w\- ]", "", (self.label(paragraph) + " ".join(paragraph.text.split())).lower()).replace(" ", "-")
                count = used[slug] = used.get(slug, -1) + 1
                slugs[id(paragraph)] = f"{slug}-{count}" if count else slug
        paragraphs.sort(key=lambda paragraph: paragraph.range)
        starts = [paragraph.range[0] for paragraph in paragraphs]
        for name, cp in self.bookmarks():
            index = bisect_right(starts, cp) - 1
            if name not in wanted or index < 0 or cp >= paragraphs[index].range[1]:
                continue
            slug = slugs.get(id(paragraphs[index]))
            if not slug and paragraphs[index].text.strip():
                paragraphs[index].anchors.append(name)
            self.anchors[name] = "#" + (slug or name) if slug or paragraphs[index].text.strip() else ""

    def bookmarks(self):
        """(name, cp) of each bookmark."""
        names = _strings(self.part("bookmark names"), self.old)
        return [(name, cp) for (name, _), cp in zip(names, _plc(self.part("bookmark starts"), 4)[0])]

    def mark_code(self, blocks):
        """Code by style or by font, under the rules of docx_structure._mark_code."""
        paragraphs = [paragraph for paragraph in all_paragraphs(blocks) if paragraph.text.strip()]
        mono = {id(paragraph) for paragraph in paragraphs
                if all(span.font in CODE_FONTS for span in paragraph.spans if span.text.strip())}
        by_font = 2 * len(mono) <= len(paragraphs)  # a document typed in Courier is not all code
        groups = [[]]
        for block in blocks:
            if not isinstance(block, Paragraph) or block.item or not block.text.strip() or \
                    block.name.startswith(("heading", "title", "toc")):
                groups.append([])
            elif CODE_STYLE_PATTERN.fullmatch(block.name) and "preformatted" not in block.name:
                block.name = _CODE
            elif "preformatted" in block.name or by_font and id(block) in mono:
                groups[-1].append(block)  # Courier and pasted web text are also used for prose
            else:
                groups.append([])
        for group in groups:
            doubtful = any("preformatted" in block.name or any(span.font in COURIER_FONTS for span in block.spans) for block in group)
            lines = [line for block in group for line in block.text.split("\n")]
            if not doubtful or max(map(len, lines)) <= 120 and any(map(CODE_LINE_PATTERN.search, lines)):
                for block in group:
                    block.name = _CODE
        for paragraph in paragraphs:
            coded = by_font and id(paragraph) not in mono
            paragraph.spans = [span._replace(code=True, strong=False, em=False, script="", strike=False)
                               if span.text.strip() and (span.code or coded and span.font in CODE_FONTS and len(span.text) <= 120)
                               else span._replace(code=False) for span in paragraph.spans]

    @staticmethod
    def add_captions(blocks):
        """The caption near a picture without a description describes it."""
        for index, block in enumerate(blocks):
            if not isinstance(block, Paragraph) or not any(_NO_ALT in span.html for span in block.spans):
                continue
            candidates = [block]
            for side in (blocks[index + 1:index + 20], blocks[max(0, index - 20):index][::-1]):
                near = list(takewhile(lambda other: isinstance(other, Paragraph), side))
                candidates += [other for other in near if other.text.strip()][:2]
            for text, other in ((" ".join(other.text.split()), other) for other in candidates):
                if text and ("caption" in other.name or other.caption or CAPTION_PATTERN.match(text)):
                    alt = f'alt="{escape(text[:250])}"'
                    block.spans = [span._replace(html=span.html.replace(_NO_ALT, alt)) for span in block.spans]
                    break

    @staticmethod
    def label(paragraph):
        """The list label as text in front of the paragraph."""
        if not paragraph.item or paragraph.item[3] == "contents" or paragraph.item[0] == "bullet":
            return ""
        return paragraph.item[1] + " " if paragraph.item[1] else ""

    def anchor_tags(self, paragraph):
        tokens = {new_placeholder_block(): f'<a id="{escape(name)}"></a>' for name in paragraph.anchors}
        self.parts.update(tokens)
        return "".join(tokens)

    # HTML ---------------------------------------------------------------------------------------------------------

    def write(self, blocks, cell=False):
        """HTML of each block."""
        output, position = [], 0
        self.add_captions(blocks)
        while position < len(blocks):
            block = blocks[position]
            if not isinstance(block, Paragraph):
                output.append(block if isinstance(block, str) else self.write_table(block, cell))
                position += 1
                continue
            if block.name == _CODE and not cell:
                lines = list(takewhile(lambda other: isinstance(other, Paragraph) and other.name == _CODE, blocks[position:]))
                output.append(f"<pre>{escape(chr(10).join(line.text for line in lines))}</pre>")
                output += [html for line in lines for html in self.write(line.after)]
                position += len(lines)
                continue
            if block.item and not cell and not self.heading(block):
                items = []
                while position < len(blocks) and isinstance(blocks[position], Paragraph) and blocks[position].item:
                    entry = blocks[position]
                    if self.heading(entry):
                        break
                    kind, label, level, number = entry.item
                    text = self.anchor_tags(entry) + (self.contents(entry) if number == "contents" else self.html(entry))
                    if _shows(text) or kind != "bullet":
                        items.append((kind, label, level, number, text))
                    position += 1
                    if entry.after:
                        break
                output.append(list_to_html(items))
                output += self.write(entry.after, cell)
                continue
            output.append(self.write_paragraph(block, cell))
            output += self.write(block.after, cell)
            position += 1
        return [html for html in output if html]

    def write_paragraph(self, paragraph, cell):
        text, level = self.html(paragraph), self.heading(paragraph)
        if not _shows(text) and not (level and SECTION_NAME_PATTERN.fullmatch(self.label(paragraph).strip())):
            return ""
        text, label = self.anchor_tags(paragraph) + text, escape(self.label(paragraph))
        if level:
            return f"<h{level}>{label}{_STRONG.sub('', text)}</h{level}>"
        if paragraph.item and paragraph.item[0] == "bullet":
            label = "• "
        box = re.match("[\u2610\u2611](?=.*\\w)", text, re.S)
        if box and not cell and not label:  # a task, as the .docx path writes it
            token = new_placeholder_block()
            self.parts[token] = "- [x]" if box[0] == "\u2611" else "- [ ]"
            text = token + " " + text[1:].lstrip()
        if not cell and paragraph.name in {"quote", "intense quote"}:
            return f"<blockquote><p>{text}</p></blockquote>"
        return f"<p>{label}{text}</p>"

    def contents(self, paragraph):
        """An entry of a table of contents without its page number."""
        spans = paragraph.spans
        tab = max((index for index, span in enumerate(spans) if "\t" in span.text), default=None)
        if tab is not None:
            rest = spans[tab].text.rpartition("\t")[2] + "".join(span.text for span in spans[tab + 1:])
            if PAGE_NUMBER_PATTERN.fullmatch(rest.strip()):
                self.warnings.append("Page numbers in the table of contents were left out; entries link to their headings.")
                kept = spans[tab].text.rpartition("\t")[0]
                spans = spans[:tab] + [spans[tab]._replace(html=escape(kept, quote=False), text=kept)]
        return self.html(Paragraph(spans=spans))

    def heading(self, paragraph):
        """The heading level of a paragraph, inferred as in docx_structure when its style names none."""
        name = re.fullmatch(r"heading ([1-6])", paragraph.name)
        if name and paragraph.place != "cell":
            return int(name[1])
        text = " ".join(paragraph.text.split())
        if paragraph.props.get("align") == 1 and not paragraph.place:
            named = f"{self.label(paragraph).strip()} {text}".strip()
            if SECTION_NAME_PATTERN.fullmatch(named) or SECTION_TITLE_PATTERN.fullmatch(named):
                return 2
        if not text or paragraph.place or paragraph.name == _CODE or paragraph.item and paragraph.item[3] == "contents":
            return None
        outline = paragraph.props.get("outline", 9)
        if outline < 9:
            return min(outline + 1, 6)
        if len(text) > 120 or len(text.split()) > 12 or text.endswith((".", ":", ";", ",")):
            return None
        title = paragraph.name == "title"
        strong = title or all(span.heavy for span in paragraph.spans if span.text.strip())
        label = paragraph.item[1] if paragraph.item and paragraph.item[0] == "ordered" else ""
        if label and NUMERIC_LABEL_PATTERN.fullmatch(label) and strong:
            depth = len(label.rstrip(".").split("."))
            return min(depth + 1, 6) if depth > 1 or text.isupper() or title else None
        if label:
            return None
        if title:
            return 1
        return 2 if strong and text.isupper() and len(text.split()) <= 8 else None

    def write_table(self, table, inner=False):
        rows = []
        for props, cells in table.rows:
            rows.append((props.get("header"), self.row_cells(props, cells)))
        rows = [row for row in rows if row[1]]
        if not any(blocks for _, cells in rows for blocks, *_ in cells):
            return ""
        edges = sorted({edge for _, cells in rows for _, *sides, _ in cells for edge in sides})
        columns, last = {}, None
        for edge in edges:  # edges a few points apart are one column to the eye
            if last is None or edge - last > 60:
                columns[edge], last = len(set(columns.values())), edge
            else:
                columns[edge] = columns[last]
        merged = any(vertical for _, cells in rows for *_, vertical in cells)
        same = len({len(cells) for _, cells in rows}) == 1
        grid, above = [], {}
        for header, cells in rows:
            line = []
            for index, (blocks, left, right, vertical) in enumerate(cells):
                column = index if same and not merged else columns[left]
                width = 1 if same and not merged else max(1, columns[right] - columns[left])
                if vertical == 1 and column in above:
                    above[column][2] += 1
                    continue
                if index == 0 and column and vertical != 1:
                    if left - min(columns) < _INDENT:
                        width, column = width + column, 0
                    line += [[[], 1, 1] for _ in range(column)]  # the row starts in a later column
                entry = [blocks, width, 1]
                line.append(entry)
                above[column] = entry
            grid.append((header, line))
        spans = any(width > 1 or height > 1 for _, line in grid for _, width, height in line)
        nested = any(isinstance(block, Table) for _, line in grid for blocks, *_ in line for block in blocks)
        html, head = [], []
        for index, (header, line) in enumerate(grid):
            tag = "th" if header or index == 0 and not (spans or nested or inner) else "td"
            row = []
            for blocks, width, height in line:
                content = [re.sub(r"^<p>(.*)</p>$", r"\1", text, flags=re.S) if len(blocks) == 1 or not (spans or nested) else text
                           for text in self.write(blocks, cell=True)]
                if len(content) == 1:
                    content[0] = re.sub(r"^<p>(.*)</p>$", r"\1", content[0], flags=re.S)
                size = (f' colspan="{width}"' if width > 1 else "") + (f' rowspan="{height}"' if height > 1 else "")
                row.append(f"<{tag}{size}>{('' if spans or nested else '<br>').join(content)}</{tag}>")
            (head if header and len(head) == index else html).append(f"<tr>{''.join(row)}</tr>")
        # The page converter takes some tables for page layout; this mark says that it is one with data.
        opening = "<table>" if len(grid) == 1 and len(grid[0][1]) == 1 and len(grid[0][1][0][0]) > 1 else '<table role="table">'
        if spans or nested:
            return opening + (f"<thead>{''.join(head)}</thead><tbody>" if head else "") + "".join(html) + \
                ("</tbody>" if head else "") + "</table>"
        return opening + "".join(head + html) + "</table>"

    def row_cells(self, props, cells):
        """[(blocks, left edge, right edge, vertical merge)]: 0 none, 1 goes on from above, 3 starts."""
        data = props.get("cells", b"")
        count = data[0] if data else 0
        blocks = without_empty_paragraphs(cells)
        if not count or len(data) < 1 + 2 * (count + 1):
            return [(cell, index * 1000, (index + 1) * 1000, 0) for index, cell in enumerate(blocks)]
        edges = struct.unpack_from(f"<{count + 1}h", data, 1)
        size, first, found = 10 if self.old else 20, 1 + 2 * (count + 1), []
        for index, cell in enumerate(blocks[:count]):
            flags = _u16(data, first + size * index) if first + size * index + 2 <= len(data) else 0
            if flags & 2 and found:  # merged into the cell before it
                found[-1] = found[-1][0] + cell, found[-1][1], edges[index + 1], found[-1][3]
            else:
                found.append((cell, edges[index], edges[index + 1], flags >> 5 & 3))
        more = [cell for cell in blocks[count:] if cell]  # the row holds more cells than it declares
        if more:
            self.warnings.append("Parts of this document are damaged; compare its tables with the original.")
        return found + [(cell, edges[-1] + 1000 * index, edges[-1] + 1000 * (index + 1), 0) for index, cell in enumerate(more)]

    def convert(self):
        self.floating = self.optional(lambda: self.floats("shapes", "boxes"), ({}, {}))
        blocks = self.story(*self.stories["text"])
        for story in list(self.floating[1].values()):  # boxes whose place in the text was not found
            blocks += self.box(story)
        return self.write_all(blocks)

    def write_all(self, blocks):
        """The text, then its notes, headers, comments and embedded files."""
        self.optional(lambda: self.resolve_links(blocks), None)
        self.mark_code(blocks)
        output = self.write(blocks)
        if self.notes:
            output.append(f"<div>{self.note_list()}</div>")
        extras = []
        lines = self.optional(self.header_lines, [])
        if lines:
            extras.append("<h2>Headers and footers</h2><ul>" + "".join(f"<li>{line}</li>" for line in lines) + "</ul>")
            self.warnings.append("Word headers and footers are listed at the end.")
        comments = self.optional(self.comment_lines, [])
        if comments:
            extras.append("<h2>Comments</h2><ul>" + "".join(f"<li>{line}</li>" for line in comments) + "</ul>")
            self.warnings.append("Word comments are listed at the end with the text they refer to.")
        if self.files:
            extras.append("<h2>Embedded files</h2>" + "".join(self.files))
        return output + (["<hr>"] + extras if extras else [])

    def floats(self, shapes, boxes):
        """({cp: shape id}, {shape id: range of its text})"""
        positions, entries = _plc(self.part(shapes), 26)
        first = self.stories["headers"][0] if shapes == "header shapes" else 0
        anchors = {first + cp: _u32(entry, 0) for cp, entry in zip(positions, entries)}
        positions, entries = _plc(self.part(boxes), 22)
        base = self.stories[boxes][0]
        return anchors, {_u32(entry, 14): (base + start, min(base + end, self.stories[boxes][1]))
                         for start, end, entry in zip(positions, positions[1:], entries) if start < end and not _u16(entry, 8)}

    def note_list(self):
        items, self.place = [], "note"
        for kind, index in self.notes:  # a note may refer to another one, which then joins the list
            texts = [text for text in (self.html(block).strip() for block in all_paragraphs(self.note_blocks(kind, index))) if text]
            back = f' <a href="#{kind}-ref-{index + 1}">↑</a>'
            body = f" {texts[0]}{back}" if len(texts) == 1 else "".join(f"<p>{text}</p>" for text in texts[:-1]) + \
                f"<p>{''.join(texts[-1:])}{back}</p>"
            items.append(f'<li id="{kind}-{index + 1}">{body}</li>')
        self.place = ""
        token = new_placeholder_block()
        text = re.sub('src="(image[^"]+)"', lambda match: f'src="{encode_image_data_uri(self.folder / match[1])}"',
                      "<ol>" + "\n".join(items) + "\n</ol>")
        # References and equations in the notes: the router fills in each token once.
        self.parts[token] = re.sub("EMBEDDEDPART[0-9A-F]{32}", lambda match: self.parts.get(match[0], ""), text)
        return token

    def note_blocks(self, kind, index):
        positions, base = _plc(self.part(kind + " text"), 0)[0], self.stories[kind + "s"][0]
        return self.story(base + positions[index], base + positions[index + 1]) if index + 1 < len(positions) else []

    def header_parts(self):
        """The blocks of all headers, then of all footers."""
        positions, base = _plc(self.part("headers"), 0)[0], self.stories["headers"][0]
        self.floating = self.floats("header shapes", "header boxes")
        stories = [(index, start, end) for index, (start, end) in enumerate(zip(positions, positions[1:])) if index > 5 and start < end]
        parts = [self.story(base + start, min(base + end, self.stories["headers"][1]))
                 for index, start, end in sorted(stories, key=lambda story: story[0] % 6 in {2, 3, 5})]
        return parts + [self.box(story) for story in list(self.floating[1].values())]

    def header_lines(self):
        """Lines of headers, then of footers, each once."""
        self.quiet, lines = HEADER_OR_FOOTER, {}
        for part in self.header_parts():
            for paragraph in all_paragraphs(part):
                for span in paragraph.spans:
                    if span.html and not span.text:  # a logo
                        lines[span.html.replace(_NO_ALT, 'alt="Word document image"')] = True
                text = " ".join(paragraph.listed.split())
                if any(span.text.strip(" \t-\u2013") and span.font != _PAGE for span in paragraph.spans):  # not just a page number
                    lines[escape(text, quote=False)] = True
        self.quiet = False
        return list(lines)

    def comment_lines(self):
        """Comments with the text they refer to and their author."""
        size, tag = (20, 16) if self.old else (30, 26)
        _, entries = _plc(self.part("comments"), size)
        positions, base = _plc(self.part("comment text"), 0)[0], self.stories["comments"][0]
        authors, data, place = [], self.part("authors"), 0
        while place + 2 <= len(data):
            size, place = (data[place], place + 1) if self.old else (2 * _u16(data, place), place + 2)
            authors.append(data[place:place + size].decode(self.codec if self.old else "utf-16-le", "replace"))
            place += size
        marks = {extra[2:6]: index for index, (_, extra) in enumerate(_strings(self.part("comment marks"), False, 10))}
        starts, links = _plc(self.part("comment starts"), 4)
        ends = _plc(self.part("comment ends"), 0)[0]
        self.quiet, lines = True, []
        for index, entry in enumerate(entries):
            if index + 1 >= len(positions):
                break
            text = " ".join(" ".join(paragraph.listed.split())
                            for paragraph in all_paragraphs(self.story(base + positions[index], base + positions[index + 1]))).strip()
            if not text:
                continue
            author = _u16(entry, tag - 6)
            author = authors[author] if author < len(authors) else ""
            mark, anchor = marks.get(entry[tag:tag + 4]), ""
            if mark is not None and mark < len(links) and (last := _u16(links[mark], 0)) < len(ends):
                first, last = max(0, starts[mark]), min(ends[last], self.stories["text"][1])
                self.quoted += max(0, last - first)
                if self.quoted <= 2 * len(self.text):  # thousands of comments on the whole text would take hours
                    anchor = self.plain(first, last)
            lines.append((f'On "{escape(anchor, quote=False)}" ' if anchor else "")
                         + (f"({escape(author, quote=False)})" if author else "") + ": " + escape(text, quote=False))
        return [line.removeprefix(": ") for line in lines]

    def plain(self, cp, end):
        """The visible text of a range."""
        paragraph, self.fields = Paragraph(), []
        self.read_runs(paragraph, cp, end, self.field_marks(cp, end))
        return " ".join(paragraph.text.split())


def all_paragraphs(blocks):
    """All paragraphs in tables, cells and boxes, in order."""
    for block in blocks:
        if isinstance(block, Paragraph):
            yield block
            yield from all_paragraphs(block.after)
        elif isinstance(block, Table):
            for _, cells in block.rows:
                for cell in cells:
                    yield from all_paragraphs(cell)


def without_empty_paragraphs(cells):
    """Cells without their empty paragraphs."""
    return [[block for block in cell if not isinstance(block, Paragraph) or block.text.strip() or block.after
             or any(span.html for span in block.spans)] for cell in cells]


def _shows(html):
    return "<img" in html or bool(re.sub("<[^>]*>", "", html).strip())


def _settle(spans):
    """Emphasis that Markdown can show: not on punctuation alone, nor ending in it right before a letter."""
    for name in ("strong", "em", "strike"):
        groups = [list(group) for _, group in groupby(spans, key=attrgetter(name))]
        for index, group in enumerate(groups):
            if not getattr(group[0], name):
                continue
            if not any(char.isalnum() for span in group for char in span.text):
                groups[index] = [span._replace(**{name: False}) for span in group]
                continue
            before = groups[index - 1][-1].text[-1:] if index else ""
            after = groups[index + 1][0].text[:1] if index + 1 < len(groups) else ""
            head, tail = [], []
            while before.isalnum() and (mark := re.match(r"(?:[^\w\s]|_)+", group[0].text)):
                _split(group, 0, mark.end(), head, name)
            while after.isalnum() and (mark := re.search(r"(?:[^\w\s]|_)+$", group[-1].text)):
                _split(group, -1, mark.start(), tail, name)
            groups[index] = head + group + tail[::-1]
        spans = [span for group in groups for span in group]
    return spans


def _split(group, end, position, moved, name):
    """Take the characters before (after, for the last span) a position out of a group."""
    span = group.pop(end)
    parts = [span._replace(text=text, html=escape(text, quote=False)) for text in (span.text[:position], span.text[position:])]
    moved.append(parts[end]._replace(**{name: False}))
    if parts[end + 1].text:
        group.insert(len(group) if end else 0, parts[end + 1])


def _nest(spans):
    """Spans as HTML; neighbours with the same format share one element."""
    parts = []
    for link, group in groupby(spans, key=attrgetter("link")):
        inner = _nest_formats(_settle(list(group)), ("strong", "em", "script", "strike", "code"))
        parts.append(f'<a href="{escape(link)}">{inner}</a>' if link and inner.strip() else inner)
    return "".join(parts)


def _nest_formats(spans, names):
    parts, position = [], 0
    while position < len(spans):
        # The format that goes on longest is the outer one: Markdown cannot show overlapping marks.
        outer, end = "", position + 1
        for name in names:
            value = getattr(spans[position], name)
            if value:
                stop = next((index for index in range(position, len(spans)) if getattr(spans[index], name) != value), len(spans))
                if not outer or stop > end:
                    outer, end = name, stop
        if outer:
            tag = {"script": spans[position].script, "strike": "s"}.get(outer, outer)
            inner = _nest_formats(spans[position:end], tuple(name for name in names if name != outer))
            parts.append(f"<{tag}>{inner}</{tag}>" if inner.strip() else inner)
        else:
            parts.append(spans[position].html)
        position = end
    return "".join(parts)


def list_to_html(items):
    """Nested lists; labels that Markdown cannot count stand as text, as in docx_structure.restore_structure."""
    root, stack = [], []
    for kind, label, level, number, text in items:
        if kind == "more":  # another paragraph of the item before it
            while stack and stack[-1][0] > level:
                stack.pop()
            (stack[-1][2] if stack else root).append(f"<p>{text}</p>")
            continue
        native = kind == "ordered" and MARKDOWN_NUMBER_PATTERN.fullmatch(label)
        custom = kind != "bullet" and not native
        while stack and (stack[-1][0] >= level or custom and stack[-1][1] != number):
            stack.pop()
        if native:
            tag, count = "ol", int(label[:-1])
        else:
            tag, count = "ul", 0
            text = (escape(label, quote=False) + " " if label else "") + text
        if custom and not stack:
            root.append(f"<p>{text}</p>")
            continue
        items_here = stack[-1][2] if stack else root
        last = items_here[-1] if items_here else None
        entry = [text]
        if isinstance(last, tuple) and last[0] == tag and (tag == "ul" or last[1] + len(last[2]) == count):
            last[2].append(entry)
        else:
            items_here.append((tag, count, [entry]))
        stack.append((level, number, entry))

    def render(parts):
        return "".join(part if isinstance(part, str) else
                       f"<{part[0]}{f' start={chr(34)}{part[1]}{chr(34)}' if part[0] == 'ol' and part[1] != 1 else ''}>"
                       + "".join(f"<li>{render(entry)}</li>" for entry in part[2]) + f"</{part[0]}>" for part in parts)
    return render(root)


def _link_target(code):
    """Address and anchor of a HYPERLINK field."""
    match = LINK_FIELD_PATTERN.match(code)
    if match is None:
        return ""
    url = anchor = last = ""
    for quoted, word in FIELD_ARGUMENT_PATTERN.findall(match[1]):
        if word.startswith("\\"):
            last = word.lower()
            continue
        if last == "\\l":
            anchor = quoted or word
        elif last not in {"\\o", "\\t"}:
            url = url or quoted or word
        last = ""
    return url.replace("\\\\", "\\") + (f"#{anchor}" if anchor else "")  # a backslash is doubled in a field code


def symbol_character(font, code):
    """The Unicode character of a symbol font's character."""
    from mammoth.docx.dingbats import dingbats
    known = dingbats.get((font, code)) or dingbats.get((font, code & 0xFF)) if code >= 0xF000 or code < 0x100 else None
    return chr(known) if known else chr(code) if code >= 32 and not 0xE000 <= code < 0xF900 else ""


class OleObjects:
    """The embedded objects of a file, by their number."""

    def __init__(self, data, container):
        self.data, self.container = data, container
        self.names = {"/".join(entry) for entry in container.listdir()} if container else set()

    @staticmethod
    def place(number):
        """The folder of an object in the file."""
        return f"ObjectPool/_{number}/"

    def read(self, number, name):
        name = self.place(number) + name
        return self.container.openstream(name).read() if name in self.names else b""

    def preview(self, number):
        """The picture Word 6 shows for an object: a WMF after its size in hundredths of a millimetre."""
        picture = self.read(number, "\x03META")
        if len(picture) < 26:
            return b""
        return with_wmf_size_header(picture[8:], *(size * 144 // 254 for size in struct.unpack_from("<HH", picture, 2)))

    def file(self, number):
        """(name, bytes, shown as an icon) of the file in an object, or None."""
        place = self.place(number)
        icon = bool(int.from_bytes(self.read(number, "\x03ObjInfo")[:1]) & 0x40)
        packed, package = self.read(number, "\x01Ole10Native"), self.read(number, "Package")
        match = re.match(rb"....\x02\0([^\0]*)\0([^\0]*)\0\0\0\x03\0(....)", packed, re.S)
        if match:  # any file, dropped into the document
            start = match.end() + int.from_bytes(match[3], "little") + 4
            size = int.from_bytes(packed[start - 4:start], "little")
            return re.split(r"[\\/]", (match[1] or match[2]).decode("cp1252", "replace"))[-1], packed[start:start + size], True
        if package:
            suffixes = {b"word/": ".docx", b"ppt/": ".pptx", b"xl/": ".xlsx"}
            suffix = next((suffix for part, suffix in suffixes.items() if part in package), "")
            return ("object" + suffix, package, icon) if suffix else None
        suffix = next((suffix for part, suffix in (("Workbook", ".xls"), ("Book", ".xls"), ("WordDocument", ".doc"),
                                                   ("PowerPoint Document", ".ppt")) if place + part in self.names), None)
        if suffix is None or not place:
            return suffix and ("object" + suffix, self.data, icon)
        # A copy of the whole container with the object's folder as its root.
        copy, folder = bytearray(self.data), self.container.direntries[self.container._find(place[:-1])]
        struct.pack_into("<I", copy, self.container.sector_size * (self.container.first_dir_sector + 1) + 76, folder.sid_child)
        return "object" + suffix, bytes(copy), icon


def _macintosh(data):
    """A Word 4 or 5 file of the Macintosh as one of Word 2: its text is all that is read."""
    start, end = struct.unpack_from(">II", data, 0x14)
    text = data[start:end]
    head = bytearray(512)
    struct.pack_into("<H", head, 0x14, 256)
    struct.pack_into("<I", head, 0x18, 512)
    struct.pack_into("<I", head, 0x34, len(text))
    return bytes(head) + text


def doc_to_html(source, folder, options, password=None):
    data = source.read_bytes()
    try:
        if data[:2] in {b"\x9b\xa5", b"\xdb\xa5", b"\xdc\xa5"}:
            document = DocumentWriter(data, b"", b"", folder, options, OleObjects(data, None))
        elif data[:3] == b"\xfe\x37\0":
            document = DocumentWriter(_macintosh(data), b"", b"", folder, options, OleObjects(data, None))
        elif not data.startswith(olefile.MAGIC):
            raise UnsupportedSource(DAMAGED_MESSAGE)
        else:
            container = open_compound_file(data)

            def stream(name):
                return container.openstream(name).read() if container.exists(name) else b""
            main = stream("WordDocument")
            if len(main) < 512:
                raise UnsupportedSource(DAMAGED_MESSAGE)
            streams = main, stream("1Table" if _u16(main, 10) & 0x200 else "0Table"), stream("Data")
            if _u16(main, 10) & 0x100:
                streams = decrypt_word_streams(*streams, password)
            document = DocumentWriter(*streams, folder, options, OleObjects(data, container))
        blocks = document.convert()
    except (OSError, struct.error, IndexError) as exc:
        raise UnsupportedSource(DAMAGED_MESSAGE) from exc
    return write_html_page("", blocks, folder), list(dict.fromkeys(document.warnings)), document.parts
