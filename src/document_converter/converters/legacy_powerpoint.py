"""Read PowerPoint 97-2003 presentations (.ppt, .pps) as one local HTML page, and the text of PowerPoint 95 files.

The page then goes through HtmlConverter. Order, wording and warnings follow SlideWriter of pptx_reader, so a
presentation reads the same in both formats. The records of the file are described in [MS-PPT], those of its
drawings in [MS-ODRAW]; comments give the names that these specifications use.
"""
from bisect import bisect_left, bisect_right
from dataclasses import dataclass, field, replace
from functools import cached_property
from html import escape
from io import BytesIO
from pathlib import PureWindowsPath
import re
import struct
from typing import NamedTuple
import zlib

import olefile

from ..core import progress
from ..core.models import UnsupportedSource
from ..core.markdown_escaping import description_without_path
from ..embedded_media.picture_formats import convert_to_png
from .docx_structure import CODE_FONTS, symbol_text
from .embedded_files import convert_embedded_file, new_placeholder_block
from .office_crypto import rc4_cipher, rc4_key_function
from .office_package import DAMAGED_MESSAGE, open_compound_file
from .cell_format import BUILTIN_NUMBER_FORMATS, format_number
from .epub_reader import write_html_page
from .pptx_reader import (HIDDEN_SLIDES_WARNING, join_inline_pieces, list_number_text, safe_web_address,
                          shapes_in_reading_order)

# Types of the records that hold something a reader of the slides sees, or that lead to it, grouped by subject.
# How the file is built: each save, the place of each object, and the encryption
RECORD_USER_EDIT, RECORD_PERSIST_DIRECTORY, RECORD_ENCRYPTION = 0xFF5, 0x1772, 0x2F14
# The document, its pages, and the lists that give the pages their order
RECORD_DOCUMENT, RECORD_SLIDE, RECORD_NOTES, RECORD_MAIN_MASTER = 0x3E8, 0x3EE, 0x3F0, 0x3F8
RECORD_SLIDE_LIST, RECORD_SLIDE_LIST_ENTRY = 0xFF0, 0x3F3  # SlideListWithText, SlidePersistAtom
RECORD_SLIDE_SETTINGS, RECORD_SLIDE_SHOW_SETTINGS = 0x3EF, 0x3F9  # SlideAtom, SlideShowSlideInfoAtom
RECORD_HEADERS_FOOTERS, RECORD_HEADERS_FOOTERS_FLAGS = 0xFD9, 0xFDA
# Text and its formats
RECORD_TEXT_HEADER = 0xF9F  # begins a text and gives its kind
RECORD_TEXT_UTF16, RECORD_TEXT_LATIN1 = 0xFA0, 0xFA8  # TextCharsAtom, TextBytesAtom
RECORD_TEXT_FORMATS, RECORD_MASTER_TEXT_FORMATS = 0xFA1, 0xFA3  # StyleTextPropAtom, TextMasterStyleAtom
RECORD_TEXT_NUMBERING = 0xFAC  # StyleTextProp9Atom
RECORD_OUTLINE_REFERENCE = 0xF9E  # the text of a shape stands in the list of slides, under this index
RECORD_ENVIRONMENT, RECORD_FONT_LIST, RECORD_FONT = 0x3F2, 0x7D5, 0xFB7
RECORD_STRING = 0xFBA
# Characters of a text that stand for the number of the slide, a date, a header or a footer
RECORD_SLIDE_NUMBER_FIELD = 0xFD8
FIELD_RECORDS = {RECORD_SLIDE_NUMBER_FIELD, 0xFF7, 0xFF8, 0xFF9, 0xFFA, 0x1015}
# What a click does, and the addresses of hyperlinks
RECORD_ACTION, RECORD_ACTION_SETTINGS = 0xFF2, 0xFF3  # InteractiveInfo
RECORD_LINKED_TEXT_RANGE = 0xFDF  # the characters to which the action before it belongs
RECORD_HYPERLINK, RECORD_HYPERLINK_ID = 0xFD7, 0xFD3
# Objects of other programs, and sound and film
RECORD_EXTERNAL_OBJECTS = 0x409  # the list of them, which has the hyperlinks too
RECORD_OLE_OBJECT_SETTINGS, RECORD_OLE_OBJECT_DATA = 0xFC3, 0x1011
RECORD_MEDIA_SETTINGS, RECORD_VIDEO = 0x1004, 0x1005
MEDIA_RECORDS = {RECORD_VIDEO, 0x1006, 0x1007, 0x100D, 0x100E, 0x100F, 0x1010}  # film, sound, disc
# What PowerPoint adds to a shape of a drawing
RECORD_SHARED_DRAWING_DATA, RECORD_DRAWING = 0x40B, 0x40C  # for all pages (with the pictures), and of one page
RECORD_OBJECT_REFERENCE = 0xBC1  # the shape shows an object of another program, sound or film
RECORD_PLACEHOLDER, RECORD_PLACEHOLDER_2007 = 0xBC3, 0x420  # the second is written by PowerPoint 2007 and later
# Data of later versions, stored under a name that tells the version, and comments among them
RECORD_PROGRAM_TAGS, RECORD_PROGRAM_TAG, RECORD_PROGRAM_TAG_DATA = 0x1388, 0x138A, 0x138B
RECORD_COMMENT = 0x2EE0
PROGRAM_TAG_POWERPOINT_2000, PROGRAM_TAG_POWERPOINT_2002 = "___PPT9", "___PPT10"

# Types of OfficeArt records ([MS-ODRAW])
ART_ALL_PICTURES, ART_PICTURE_STORE, ART_STORED_PICTURE = 0xF000, 0xF001, 0xF007
ART_DRAWING, ART_SHAPE_GROUP, ART_SHAPE = 0xF002, 0xF003, 0xF004
ART_GROUP_COORDINATES = 0xF009  # the rectangle in which the members of a group give their positions
ART_SHAPE_ID = 0xF00A  # type, number and flags of a shape
ART_TEXT_BOX, ART_SHAPE_DATA = 0xF00D, 0xF011  # both hold records of PowerPoint
ART_POSITION_IN_GROUP, ART_POSITION = 0xF00F, 0xF010
ART_PROPERTY_RECORDS = {0xF00B, 0xF121, 0xF122}
ART_FIRST_PICTURE, ART_LAST_PICTURE = 0xF01A, 0xF02A
ART_METAFILES = {0xF01A, 0xF01B, 0xF01C}  # EMF, WMF and PICT
METAFILE_HEADER_SIZE = 34  # bytes before a metafile; before other pictures stands one byte

# Properties of a shape, by their number in its property table
SHAPE_WORDART_TEXT, SHAPE_PICTURE, SHAPE_PICTURE_NAME = 0xC0, 0x104, 0x105
SHAPE_NAME, SHAPE_DESCRIPTION = 0x380, 0x381
SHAPE_FILL_KIND, SHAPE_FILL_PICTURE, SHAPE_FILL_FLAGS = 0x180, 0x186, 0x1BF
SHAPE_TABLE_FLAGS, SHAPE_VISIBILITY_FLAGS = 0x39F, 0x3BF
FILL_IS_STRETCHED_PICTURE = 3  # a kind of fill
FLAG_IS_FILLED, FLAG_IS_TABLE = 0x10, 1
FLAGS_HIDDEN = 0x20002  # hidden, and the bit that says this setting counts
FLAG_DELETED_SHAPE = 8  # in ART_SHAPE_ID
PROPERTY_HAS_DATA = 0x8000  # the value is the size of data behind the table of properties
PROPERTY_NUMBER_BITS = 0x3FFF
ARRAY_PROPERTIES = {0x145, 0x146, 0x151, 0x152, 0x155, 0x156, 0x157, 0x197, 0x1CF, 0x383, 0x3A0}
LINE_SHAPE = 20  # the type of a shape that is a line

# Offsets of numbers in the body of a record. The Current User stream is read with the 8 bytes of its record header.
CURRENT_USER_TOKEN, CURRENT_USER_LAST_EDIT = 12, 16
EDIT_PREVIOUS_EDIT, EDIT_DIRECTORY, EDIT_DOCUMENT_ID, EDIT_ENCRYPTION_ID = 8, 12, 16, 28
SLIDE_MASTER_ID, SLIDE_NOTES_ID, SLIDE_FLAGS = 12, 16, 20
SLIDE_SHOW_FLAGS, LIST_ENTRY_PAGE_ID = 10, 12
OLE_OBJECT_ID, OLE_OBJECT_PERSIST_ID, STORED_PICTURE_OFFSET = 8, 16, 28
ENCRYPTED_FILE_TOKEN = 0xF3D1C4DF
FLAG_SHOWS_MASTER_SHAPES = 1  # in SLIDE_FLAGS
FLAG_HIDDEN_SLIDE = 4  # in SLIDE_SHOW_FLAGS
ACTION_OPEN_HYPERLINK = 4

# Instance numbers, which tell records of the same type apart
LIST_OF_SLIDES, LIST_OF_MASTERS, LIST_OF_NOTES = 0, 1, 2
HEADERS_OF_SLIDES, HEADERS_OF_NOTES = 3, 4
STRING_DATE, STRING_HEADER, STRING_FOOTER = 0, 1, 2  # in RECORD_HEADERS_FOOTERS
FLAG_DATE, FLAG_HEADER, FLAG_FOOTER = 4, 16, 32  # which of these strings the page shows
STRING_LINK_ADDRESS, STRING_LINK_PLACE = 1, 3  # in RECORD_HYPERLINK
STRING_OBJECT_LABEL, STRING_OBJECT_PROGRAM = 1, 2
STRING_COMMENT_AUTHOR, STRING_COMMENT_TEXT = 0, 1
COMPRESSED_OBJECT = 1  # of RECORD_OLE_OBJECT_DATA

# Kinds of text
TEXT_TITLE, TEXT_BODY, TEXT_OTHER, TEXT_CENTERED_BODY, TEXT_CENTERED_TITLE = 0, 1, 4, 5, 6
TEXT_HALF_BODY, TEXT_QUARTER_BODY = 7, 8  # one of two or four body texts on a slide
TITLE_TEXTS = {TEXT_TITLE, TEXT_CENTERED_TITLE}
# A kind of text takes what its own format in the master leaves open from that of a more general kind.
BASE_TEXT_KIND = {TEXT_CENTERED_BODY: TEXT_BODY, TEXT_CENTERED_TITLE: TEXT_TITLE,
                  TEXT_HALF_BODY: TEXT_BODY, TEXT_QUARTER_BODY: TEXT_BODY}
MAX_TEXT_LEVELS = 5
# Placeholders: what a shape is for in the layout of the page
TITLE_PLACEHOLDERS = {13, 15, 17}  # a title, a centered and a vertical one
FOOTER_PLACEHOLDER = 9
HEADER_FOOTER_PLACEHOLDERS = {7, FOOTER_PLACEHOLDER, 10}  # the date, the footer and the header

# The first 32 bits of a format tell which fields follow.
# Paragraph format (TextPFException): (bits, size of the field) in the order of the fields
PARAGRAPH_HAS_BULLET, PARAGRAPH_BULLET_FLAGS, PARAGRAPH_TAB_STOPS = 1, 0xF, 1 << 20
PARAGRAPH_FIELDS_BEFORE_TAB_STOPS = (
    (1 << 7, 2), (1 << 4, 2), (1 << 6, 2), (1 << 5, 4),  # character, font, size and color of the bullet
    (1 << 11, 2), (1 << 12, 2), (1 << 13, 2), (1 << 14, 2),  # alignment, line spacing, space before and after
    (1 << 8, 2), (1 << 10, 2), (1 << 15, 2),  # left margin, indent, distance of default tab stops
)
PARAGRAPH_FIELDS_AFTER_TAB_STOPS = (
    (1 << 16, 2), (0b111 << 17, 2), (1 << 21, 2),  # alignment of the font, line breaking, direction of the text
)
# Format of characters (TextCFException)
CHARACTER_STYLE, CHARACTER_FONT, CHARACTER_SIZE, CHARACTER_COLOR = 0xFFFF, 1 << 16, 1 << 17, 1 << 18
CHARACTER_VERTICAL_OFFSET, CHARACTER_EAST_ASIAN_FONT, CHARACTER_ANSI_FONT = 1 << 19, 1 << 21, 1 << 22
CHARACTER_SYMBOL_FONT = 1 << 23
STYLE_BOLD, STYLE_ITALIC, STYLE_NUMBERING_INDEX = 1, 2, 0x3C00  # bits of the style field
# Automatic numbers, which PowerPoint 2000 added (StyleTextProp9): bits of its paragraph, character and language part
NUMBERING_BULLET_PICTURE, NUMBERING_SCHEME, NUMBERING_IS_AUTOMATIC = 1 << 23, 1 << 24, 1 << 25
NUMBERING_CHARACTER_RUN_ID = 1 << 20
LANGUAGE_SHORT_FIELDS, LANGUAGE_RUN_ID, LANGUAGE_TEXT_DIRECTION, LANGUAGE_SMART_TAGS = 0b111, 1 << 5, 1 << 6, 1 << 9
DEFAULT_NUMBERING = 3, 1  # the scheme "1.", from 1 on

SIMPLE_BULLET = "bullet"  # a bullet without a number
# The names that a .pptx file uses for the numbering schemes, by their number in a .ppt file
NUMBERING_SCHEMES = (
    "alphaLcPeriod", "alphaUcPeriod", "arabicParenR", "arabicPeriod", "romanLcParenBoth", "romanLcParenR",
    "romanLcPeriod", "romanUcPeriod", "alphaLcParenBoth", "alphaLcParenR", "alphaUcParenBoth", "alphaUcParenR",
    "arabicParenBoth", "arabicPlain", "romanUcParenBoth", "romanUcParenR", "arabicPeriod", "arabicPeriod",
    "circleNumDbPlain", "circleNumWdWhitePlain", "circleNumWdBlackPlain")

EMU_PER_MASTER_UNIT = 1587.5  # positions are in 1/576 inch
MAX_GROUP_DEPTH = 30
MAX_TABLE_CELLS = 6000  # PowerPoint stops at 75 rows and columns
ADDRESS_LENGTH_LIMIT = 4096
OBJECTS_WARNING = "Embedded objects such as Excel sheets were not converted."
# Programs whose objects are nothing but a picture
PICTURE_PROGRAMS = {"Paint.Picture", "PBrush", "MSPhotoEd.3", "MSImager.1",
                    "MS_ClipArt_Gallery", "MS_ClipArt_Gallery.2", "MS_ClipArt_Gallery.5"}

# Microsoft Graph: version and type at the start of its workbooks, and the records of a chart ([MS-OGRAPH])
GRAPH_WORKBOOK_TYPES = {b"\x80\6\5\0", b"\x80\5\5\0"}
GRAPH_NUMBER_CELL, GRAPH_TEXT_CELL, GRAPH_NUMBER_FORMAT = 3, 4, 0x41E
GRAPH_CHART_TEXT, GRAPH_TEXT_OWNER = 0x100D, 0x1027  # the second tells what the text before it belongs to
GRAPH_OWNER_IS_TITLE = b"\1\0"

# PowerPoint 95
TITLE_PLACEHOLDERS_95, NOTES_PLACEHOLDER_95 = {12, 15}, 14
RECORD_ROOT_95, RECORD_LIST_95 = 3, 0x7D0
RECORD_POSITION_95, RECORD_PLACEHOLDER_95 = 0xBC1, 0xBC3
RECORD_STRING_95, SHAPE_TEXT_INSTANCE_95 = 0x7EE, 0x35
CONTAINER_RECORDS_95 = {0xBC0, 0xBB8, 0xBC2, 0xFA1, 0xFA2, 0xFE0}  # records on the way to a text
POWERPOINT_95_WARNING = ("This file was saved by PowerPoint 95. "
                         "Its text was read; pictures, tables and formatting were left out.")

# What replaces a character that Markdown cannot hold, by its code; None drops it. 0x80 to 0x9F are letters of code
# page 1252 that some programs stored without converting them.
CHARACTER_REPLACEMENTS = {
    code: None for code in (*range(9), 12, 14, 15, *range(16, 32), 127, *range(0xF000, 0xF020))}
CHARACTER_REPLACEMENTS.update({code: bytes([code]).decode("cp1252", "ignore") for code in range(0x80, 0xA0)})
CHARACTER_REPLACEMENTS.update({10: "\v", 13: "\v", 0xFFFE: None, 0xFFFF: None})


class _Record:
    """The type and the body of one record; looping over it gives the records inside the body.

    A record without a type is empty and false: it stands for one that is missing or damaged.
    """

    __slots__ = "data", "kind", "instance", "start", "end"

    def __init__(self, data=b"", kind=0, instance=0, start=0, end=0):
        self.data, self.kind, self.instance, self.start, self.end = data, kind, instance, start, end

    def __iter__(self):
        offset = self.start
        while offset + 8 <= self.end:
            version_and_instance, kind, size = struct.unpack_from("<HHI", self.data, offset)
            offset += 8
            yield _Record(self.data, kind, version_and_instance >> 4, offset, min(offset + size, self.end))
            offset += size

    def __len__(self):
        """The size of the body in bytes."""
        return self.end - self.start

    def __bool__(self):
        return self.kind != 0

    def find(self, *path):
        """The first record at the end of a path of types, or an empty one."""
        record = self
        for kind in path:
            record = next((child for child in record if child.kind == kind), _Record())
        return record

    def read_number(self, offset=0, number_format="<I"):
        """A number in the body, 0 where a damaged record ends too early."""
        offset += self.start
        is_complete = offset + struct.calcsize(number_format) <= self.end
        return struct.unpack_from(number_format, self.data, offset)[0] if is_complete else 0

    def body(self):
        return self.data[self.start:self.end]

    def text(self):
        """One character per 16-bit unit, because formats count those."""
        if self.kind == RECORD_TEXT_LATIN1:
            return self.body().decode("latin-1")
        return "".join(map(chr, struct.unpack_from(f"<{len(self) // 2}H", self.data, self.start)))


def _read_record(data, offset=0):
    """The record at an offset, or an empty one."""
    return next(iter(_Record(data, start=offset, end=len(data))), _Record())


def _clean_text(text):
    """Text as Markdown can hold it; a line break inside a paragraph stays as a vertical tab."""
    if any("\ud800" <= char <= "\udfff" for char in text):  # join the two halves of a character above U+FFFF
        text = text.encode("utf-16-le", "surrogatepass").decode("utf-16-le", "replace")
    return text.translate(CHARACTER_REPLACEMENTS)


def _decode_string(data):
    """A UTF-16 text that ends at its first NUL."""
    even_size = len(data) // 2 * 2
    return _clean_text(data[:even_size].decode("utf-16-le", "replace").split("\0")[0]).strip()


def _read_paragraph_format(record, offset):
    """(has_bullet, offset behind the format) of a TextPFException; has_bullet is None when the master decides."""
    mask, has_bullet = record.read_number(offset), None
    offset += 4
    if mask & PARAGRAPH_BULLET_FLAGS:
        if mask & PARAGRAPH_HAS_BULLET:
            has_bullet = bool(record.read_number(offset, "<H") & PARAGRAPH_HAS_BULLET)
        offset += 2
    offset += sum(size for bits, size in PARAGRAPH_FIELDS_BEFORE_TAB_STOPS if mask & bits)
    if mask & PARAGRAPH_TAB_STOPS:
        tab_stop_count = record.read_number(offset, "<H")
        offset += 2 + 4 * tab_stop_count
    offset += sum(size for bits, size in PARAGRAPH_FIELDS_AFTER_TAB_STOPS if mask & bits)
    return has_bullet, offset


class _CharacterFormat(NamedTuple):
    """The look of some characters; the defaults hold for characters without a format of their own."""
    is_bold: bool = False
    is_italic: bool = False
    numbering_index: int = 0  # of the automatic number, in _TextBody.numbering
    font: int | None = None  # index in the list of fonts
    vertical_offset: int = 0  # above 0 raised, below 0 lowered
    symbol_font: int | None = None  # index in the list of fonts


DEFAULT_CHARACTER_FORMAT = _CharacterFormat()


def _read_character_format(record, offset):
    """(format, offset behind it) of a TextCFException."""
    mask = record.read_number(offset)
    style, font, vertical_offset, symbol_font = 0, None, 0, None
    offset += 4
    if mask & CHARACTER_STYLE:
        style = record.read_number(offset, "<H")
        offset += 2
    if mask & CHARACTER_FONT:
        font = record.read_number(offset, "<H")
        offset += 2
    if mask & CHARACTER_EAST_ASIAN_FONT:
        offset += 2
    if mask & CHARACTER_ANSI_FONT:
        offset += 2
    if mask & CHARACTER_SYMBOL_FONT:
        symbol_font = record.read_number(offset, "<H")
        offset += 2
    if mask & CHARACTER_SIZE:
        offset += 2
    if mask & CHARACTER_COLOR:
        offset += 4
    if mask & CHARACTER_VERTICAL_OFFSET:
        vertical_offset = record.read_number(offset, "<h")
        offset += 2
    character_format = _CharacterFormat(
        is_bold=bool(style & mask & STYLE_BOLD), is_italic=bool(style & mask & STYLE_ITALIC),
        numbering_index=(style & STYLE_NUMBERING_INDEX) >> 10,
        font=font, vertical_offset=vertical_offset, symbol_font=symbol_font)
    return character_format, offset


def _read_numbering_runs(record):
    """(number of the scheme, first number) for each entry of a StyleTextProp9Atom, None for one without numbers."""
    runs, offset = [], 0
    while offset + 12 <= len(record):
        # The part for paragraphs
        mask, is_automatic, numbering = record.read_number(offset), 0, DEFAULT_NUMBERING
        offset += 4
        if mask & NUMBERING_BULLET_PICTURE:
            offset += 2
        if mask & NUMBERING_IS_AUTOMATIC:
            is_automatic = record.read_number(offset, "<H")
            offset += 2
        if mask & NUMBERING_SCHEME:
            numbering = record.read_number(offset, "<H"), record.read_number(offset + 2, "<H")
            offset += 4
        # The part for characters
        mask = record.read_number(offset)
        offset += 8 if mask & NUMBERING_CHARACTER_RUN_ID else 4
        # The part for languages
        mask = record.read_number(offset)
        offset += 4 + 2 * (mask & LANGUAGE_SHORT_FIELDS).bit_count()
        if mask & LANGUAGE_TEXT_DIRECTION:
            offset += 2
        if mask & LANGUAGE_RUN_ID:
            offset += 4
        if mask & LANGUAGE_SMART_TAGS:
            smart_tag_count = record.read_number(offset)
            offset += 4 + 4 * smart_tag_count
        runs.append(numbering if is_automatic else None)
    return runs


def _find_format(formats, position, default):
    """The format of the character at a position, from a list of (first character, format)."""
    index = bisect_right(formats, position, key=lambda entry: entry[0]) - 1
    return formats[index][1] if index >= 0 else default


@dataclass(eq=False)
class _TextBody:
    """The text of one shape: its characters, and what belongs to some of them.

    Both lists of formats have entries (first character, format); a format holds until the next entry begins.
    """
    kind: int = TEXT_OTHER
    text: str = ""
    paragraph_formats: list = field(default_factory=list)  # the format is (level, has_bullet)
    character_formats: list = field(default_factory=list)  # the format is a _CharacterFormat
    links: list = field(default_factory=list)  # (first character, end, hyperlink id)
    field_by_position: dict = field(default_factory=dict)  # one of FIELD_RECORDS for the character that it replaces
    numbering: list = field(default_factory=list)  # the result of _read_numbering_runs
    shape_link_id: int | None = None  # the hyperlink of the whole shape

    @cached_property
    def format_boundaries(self):
        """Every position where the look of a character may change, in order."""
        positions = {start for start, _ in self.character_formats}
        for position in self.field_by_position:
            positions |= {position, position + 1}
        for start, end, _ in self.links:
            positions |= {start, end}
        return sorted(positions)

    def find_format_changes(self, start, end):
        """The start of a range and the boundaries inside it."""
        first = bisect_right(self.format_boundaries, start)
        last = bisect_left(self.format_boundaries, end)
        return [start, *self.format_boundaries[first:last]]

    def find_link_id(self, position):
        """The hyperlink of the character at a position."""
        index = bisect_right(self.links, (position, float("inf"))) - 1
        if index >= 0:
            _, end, link_id = self.links[index]
            if position < end:
                return link_id
        return self.shape_link_id

    def read_formats(self, record):
        """Take the formats of the paragraphs, then those of the characters, from a StyleTextPropAtom."""
        length = len(self.text) + 1  # with the end of the last paragraph
        offset, position = 0, 0
        while position < length and offset + 10 <= len(record):
            count, level = record.read_number(offset), record.read_number(offset + 4, "<H")
            has_bullet, offset = _read_paragraph_format(record, offset + 6)
            self.paragraph_formats.append((position, (min(level, MAX_TEXT_LEVELS - 1), has_bullet)))
            position += count
        position = 0
        while position < length and offset + 8 <= len(record):
            count = record.read_number(offset)
            character_format, offset = _read_character_format(record, offset + 4)
            self.character_formats.append((position, character_format))
            position += count


def _read_hyperlink_id(action):
    """The hyperlink that a mouse click opens; None for other actions, and for the mouse passing over."""
    settings = action.find(RECORD_ACTION_SETTINGS)
    is_click = action.instance == 0
    opens_hyperlink = settings.read_number(8, "<B") == ACTION_OPEN_HYPERLINK
    return settings.read_number(4) if is_click and opens_hyperlink else None


def _read_text_bodies(records):
    """The texts in a row of records. Each begins with a header, which the first one may lack."""
    text_bodies, link_id = [], None
    for record in records:
        has_characters = record.kind in {RECORD_TEXT_UTF16, RECORD_TEXT_LATIN1}
        if record.kind == RECORD_TEXT_HEADER:
            text_bodies.append(_TextBody(record.read_number()))
        elif has_characters and not text_bodies:
            text_bodies.append(_TextBody())
        if not text_bodies:
            continue
        text_body = text_bodies[-1]
        if has_characters:
            text_body.text = record.text()
        elif record.kind == RECORD_TEXT_FORMATS:
            text_body.read_formats(record)
        elif record.kind in FIELD_RECORDS:
            text_body.field_by_position[record.read_number()] = record.kind
        elif record.kind == RECORD_ACTION:
            link_id = _read_hyperlink_id(record)
        elif record.kind == RECORD_LINKED_TEXT_RANGE:
            if link_id:
                text_body.links.append((record.read_number(), record.read_number(4), link_id))
            link_id = None
    for text_body in text_bodies:
        text_body.links.sort()
    return text_bodies


def _remove_bold_around_all(content):
    """The HTML of a header cell without bold when all of it is bold: a header is emphasized already."""
    bold = re.search("<strong>(.*?)</strong>", content)
    is_all_bold = bold and re.sub("<[^>]*>", "", bold[1]).strip() == re.sub("<[^>]*>", "", content).strip()
    return re.sub("</?strong>", "", content) if is_all_bold else content


def _numbering_scheme_name(scheme):
    return NUMBERING_SCHEMES[scheme] if scheme < len(NUMBERING_SCHEMES) else "arabicPeriod"


def _read_program_tag(record, name):
    """The records that a later version of PowerPoint stored under its name inside this record."""
    for tag in record.find(RECORD_PROGRAM_TAGS):
        if tag.kind == RECORD_PROGRAM_TAG and tag.find(RECORD_STRING).text() == name:
            yield from tag.find(RECORD_PROGRAM_TAG_DATA)


def _read_shape_properties(record):
    """{property number: (value, data)} of a table of properties; the data of all of them stands behind the table."""
    properties, count = {}, min(record.instance, len(record) // 6)
    data_offset = 6 * count
    for index in range(count):
        number, value = record.read_number(6 * index, "<H"), record.read_number(6 * index + 2)
        data = b""
        if number & PROPERTY_HAS_DATA:
            size = value
            if number & PROPERTY_NUMBER_BITS in ARRAY_PROPERTIES and size:
                element_count = record.read_number(data_offset, "<H")
                element_size = record.read_number(data_offset + 4, "<H")
                element_size = 4 if element_size == 0xFFF0 else element_size
                if element_count * element_size == size:  # some programs do not count the 6 bytes before the elements
                    size += 6
            start = record.start + data_offset
            data = record.data[start:min(start + size, record.end)]
            data_offset += size
        properties[number & PROPERTY_NUMBER_BITS] = value, data
    return properties


class _GroupSpace(NamedTuple):
    """Turns a position inside a group into EMU on the slide: left + x * x_scale, top + y * y_scale."""
    left: float = 0
    x_scale: float = EMU_PER_MASTER_UNIT
    top: float = 0
    y_scale: float = EMU_PER_MASTER_UNIT


def _read_group_space(record, group):
    """The space in which the members of a group give their positions; None when its rectangle is empty."""
    left, top, right, bottom = (record.read_number(offset, "<i") for offset in (0, 4, 8, 12))
    if right <= left or bottom <= top:
        return None
    x_scale, y_scale = (group.right - group.left) / (right - left), (group.bottom - group.top) / (bottom - top)
    return _GroupSpace(group.left - left * x_scale, x_scale, group.top - top * y_scale, y_scale)


@dataclass(eq=False)
class _Shape:
    """A shape on a page: a text box, a picture, a drawing, a table cell, or a group of shapes."""
    kind: int = 0  # the type of the shape, such as LINE_SHAPE
    left: float = 0  # these four in EMU on the slide, as shapes_in_reading_order compares them
    top: float = 0
    right: float = 0
    bottom: float = 0
    placeholder: int = 0  # 0: not one
    link_id: int | None = None  # the hyperlink that a click opens
    object_id: int = 0  # of an object of another program, sound or film
    text_body: _TextBody | None = None
    properties: dict = field(default_factory=dict)  # the result of _read_shape_properties
    children: list | None = None  # the members of a group

    def text_property(self, number):
        return _decode_string(self.properties.get(number, (0, b""))[1])

    def number_property(self, number, default=0):
        return self.properties.get(number, (default,))[0]

    def has_flags(self, number, flags):
        return self.number_property(number) & flags == flags

    def picture_number(self):
        """The number of the picture that the shape shows, 0 for none."""
        number = self.number_property(SHAPE_PICTURE)
        # A fill may be a picture stretched over the shape. One that is repeated as tiles is only a pattern.
        has_picture_fill = self.number_property(SHAPE_FILL_KIND) == FILL_IS_STRETCHED_PICTURE
        if not number and has_picture_fill and self.number_property(SHAPE_FILL_FLAGS, FLAG_IS_FILLED) & FLAG_IS_FILLED:
            number = self.number_property(SHAPE_FILL_PICTURE)
        return number


class _PresentationConverter:
    """Turns one presentation into HTML.

    PowerPoint appends what changed to the file each time it saves. Every larger part, such as a slide or an embedded
    object, is a "persist object" with a number, its persist id; a directory tells where its newest version starts.
    """

    def __init__(self, streams, folder, options, password=None):
        self.folder, self.options = folder, options
        self.main_stream, self.picture_stream = streams["PowerPoint Document"], streams["Pictures"]
        current_user = _Record(streams["Current User"], end=len(streams["Current User"]))
        last_edit_offset = current_user.read_number(CURRENT_USER_LAST_EDIT)
        self.offset_by_persist_id, document_id = self.read_persist_directory(last_edit_offset)
        self.key_function = None  # gives the key for a number, in an encrypted file
        if current_user.read_number(CURRENT_USER_TOKEN) == ENCRYPTED_FILE_TOKEN:
            encryption_id = _read_record(self.main_stream, last_edit_offset).read_number(EDIT_ENCRYPTION_ID)
            encryption = self.read_persist_object(encryption_id, RECORD_ENCRYPTION)
            self.key_function = rc4_key_function(encryption.body(), password)
            # In an intact file no two records overlap, so all of them together are not longer than the file.
            self.bytes_left_to_decrypt = len(self.main_stream) + len(self.picture_stream)
        self.document = self.read_persist_object(document_id, RECORD_DOCUMENT)
        if not self.document:
            raise UnsupportedSource(DAMAGED_MESSAGE)

        environment = self.document.find(RECORD_ENVIRONMENT)
        self.font_names = [_decode_string(font.body()[:64]).lower() for font in environment.find(RECORD_FONT_LIST)
                           if font.kind == RECORD_FONT]
        self.default_bullets = self.read_bullets_by_text_kind(environment)
        # A comprehension, because list() would take len(), the size in bytes, for the number of records.
        self.picture_entries = [entry for entry in self.document.find(
            RECORD_SHARED_DRAWING_DATA, ART_ALL_PICTURES, ART_PICTURE_STORE)]
        self.headers_by_page_kind = {record.instance: record for record in self.document
                                     if record.kind == RECORD_HEADERS_FOOTERS}

        external_objects = self.document.find(RECORD_EXTERNAL_OBJECTS)
        hyperlinks = (self.read_hyperlink(record) for record in external_objects)
        self.address_by_link_id = dict(hyperlink for hyperlink in hyperlinks if hyperlink)
        self.object_by_id = {record.find(RECORD_OLE_OBJECT_SETTINGS).read_number(OLE_OBJECT_ID): record
                             for record in external_objects if record.find(RECORD_OLE_OBJECT_SETTINGS)}
        self.media_ids = self.read_media_ids(external_objects)

        pages_by_list = {record.instance: list(self.read_slide_list(record)) for record in self.document
                         if record.kind == RECORD_SLIDE_LIST}
        self.slides = pages_by_list.get(LIST_OF_SLIDES, [])
        self.master_by_id = {page_id: self.read_persist_object(persist_id, RECORD_MAIN_MASTER, RECORD_SLIDE)
                             for persist_id, page_id, _ in pages_by_list.get(LIST_OF_MASTERS, [])}
        self.notes_persist_id_by_page_id = {
            page_id: persist_id for persist_id, page_id, _ in pages_by_list.get(LIST_OF_NOTES, [])}

        # Limits: what pictures may still take in the Markdown, and compressed data in memory
        self.picture_bytes_left = min(options.max_uncompressed_bytes, options.max_output_bytes // 2)
        self.unpacked_bytes_left = options.max_uncompressed_bytes

        # Results, and what was read or written already
        self.markdown_by_token = {}  # finished Markdown, which takes the place of its token in the end
        self.warnings, self.headers_and_footers, self.comments = [], [], []
        self.bullets_by_master_id, self.footer_by_master, self.masters_listed = {}, {}, set()
        self.converted_object_offsets, self.saved_picture_by_offset = set(), {}
        # The slide that is being written: its number, and the bullets of its master by kind of text
        self.slide_number, self.master_bullets = 0, {}

    def warn(self, message):
        if message not in self.warnings:
            self.warnings.append(message)

    # The file ----------------------------------------------------------------------

    def read_persist_object(self, persist_id, *kinds):
        """The newest version of a persist object, or an empty record when it is missing or not of these types."""
        if persist_id not in self.offset_by_persist_id:
            return _Record()
        offset = self.offset_by_persist_id[persist_id]
        if self.key_function:
            record = self.decrypt_record(self.main_stream, offset, persist_id)
        else:
            record = _read_record(self.main_stream, offset)
        return record if record.kind in kinds else _Record()

    def decrypt_record(self, stream, offset, key_number, is_picture=False):
        """The record at an offset of an encrypted file, or an empty one.

        A record is encrypted in one piece, but a picture in parts that each begin with the key anew: the header, each
        digest, what stands before the content, and the content.
        """
        key = self.key_function(key_number)
        header = rc4_cipher(key, stream[offset:offset + 8])
        if len(header) < 8:
            return _Record()
        version_and_instance, kind, size = struct.unpack("<HHI", header)
        data = stream[offset:offset + 8 + size]
        if len(data) > self.bytes_left_to_decrypt:
            return _Record()
        self.bytes_left_to_decrypt -= len(data)
        part_starts = [0]
        if is_picture:
            has_second_digest = version_and_instance >> 4 & 1
            digest_ends = [24, 40] if has_second_digest else [24]
            content_start = digest_ends[-1] + (METAFILE_HEADER_SIZE if kind in ART_METAFILES else 1)
            part_starts += [8, *digest_ends, content_start]
        part_ends = [*part_starts[1:], len(data)]
        return _read_record(b"".join(rc4_cipher(key, data[start:end]) for start, end in zip(part_starts, part_ends)))

    def unpack(self, data):
        """Unpacked data, empty where it is damaged or the file unpacks to more than the app allows."""
        if self.unpacked_bytes_left <= 0:
            return b""
        try:
            data = zlib.decompressobj().decompress(data, self.unpacked_bytes_left)
        except zlib.error:
            return b""
        self.unpacked_bytes_left -= len(data)
        return data

    def read_persist_directory(self, edit_offset):
        """({persist id: offset}, persist id of the document) from the chain of edits, which starts at the newest."""
        offset_by_persist_id, document_id, seen_offsets = {}, 0, set()
        while edit_offset and edit_offset not in seen_offsets:
            seen_offsets.add(edit_offset)
            edit = _read_record(self.main_stream, edit_offset)
            if edit.kind != RECORD_USER_EDIT:
                break
            document_id = document_id or edit.read_number(EDIT_DOCUMENT_ID)
            directory = _read_record(self.main_stream, edit.read_number(EDIT_DIRECTORY))
            for persist_id, offset in self.read_directory_entries(directory):
                offset_by_persist_id.setdefault(persist_id, offset)
            edit_offset = edit.read_number(EDIT_PREVIOUS_EDIT)
        is_chain_damaged = edit_offset or document_id not in offset_by_persist_id
        if is_chain_damaged:  # read all directories of the file: edits are appended, so the last one is the newest
            found = {}
            for record in _Record(self.main_stream, end=len(self.main_stream)):
                found.update(self.read_directory_entries(record))
                if not document_id and record.kind == RECORD_USER_EDIT:
                    document_id = record.read_number(EDIT_DOCUMENT_ID)
            offset_by_persist_id = found | offset_by_persist_id
        return offset_by_persist_id, document_id

    @staticmethod
    def read_directory_entries(directory):
        """(persist id, offset) of each object in a directory; objects with ids in a row stand in one block."""
        offset = 0
        while directory.kind == RECORD_PERSIST_DIRECTORY and offset + 4 <= len(directory):
            block = directory.read_number(offset)
            first_id = block & 0xFFFFF
            count = min(block >> 20, (len(directory) - offset - 4) // 4)
            for index in range(count):
                yield first_id + index, directory.read_number(offset + 4 + 4 * index)
            offset += 4 + 4 * count

    def read_slide_list(self, record):
        """(persist id, page id, records with its text in the outline) of each page in a list, each page once."""
        entries, seen_offsets = [], set()
        for part in record:
            if part.kind == RECORD_SLIDE_LIST_ENTRY:
                entries.append((part.read_number(), part.read_number(LIST_ENTRY_PAGE_ID), []))
            elif entries:
                _, _, outline_records = entries[-1]
                outline_records.append(part)
        for persist_id, page_id, outline_records in entries:
            offset = self.offset_by_persist_id.get(persist_id, f"missing {persist_id}")
            if offset not in seen_offsets:
                seen_offsets.add(offset)
                yield persist_id, page_id, outline_records

    @staticmethod
    def read_hyperlink(record):
        """(hyperlink id, address) of an entry in the list of external objects; None for other entries."""
        strings = {part.instance: _clean_text(part.text()).strip("\0 ") for part in record
                   if part.kind == RECORD_STRING}
        address, place = strings.get(STRING_LINK_ADDRESS), strings.get(STRING_LINK_PLACE)
        if record.kind != RECORD_HYPERLINK or not address:  # without an address it leads to a place in this file
            return None
        if place and "#" not in address:
            address += "#" + place
        if len(address) >= ADDRESS_LENGTH_LIMIT:
            return None
        return record.find(RECORD_HYPERLINK_ID).read_number(), address

    @staticmethod
    def read_media_ids(external_objects):
        """The object ids of sound and film."""
        media_ids = set()
        for record in external_objects:
            if record.kind in MEDIA_RECORDS:
                # Some kinds of film keep the settings one level deeper.
                for settings in (record.find(RECORD_MEDIA_SETTINGS), record.find(RECORD_VIDEO, RECORD_MEDIA_SETTINGS)):
                    if settings:
                        media_ids.add(settings.read_number())
        return media_ids

    @staticmethod
    def read_bullets_by_text_kind(record):
        """{kind of text: [has_bullet of each level]} from the text formats in a master or in the document."""
        bullets_by_text_kind = {}
        for formats in record:
            if formats.kind != RECORD_MASTER_TEXT_FORMATS:
                continue
            text_kind, level_count = formats.instance, min(formats.read_number(0, "<H"), MAX_TEXT_LEVELS)
            offset, has_bullet, bullets = 2, None, []
            for _ in range(level_count):
                if text_kind >= TEXT_CENTERED_BODY:
                    offset += 2  # the number of the level, which only these kinds have
                own_bullet, offset = _read_paragraph_format(formats, offset)
                _, offset = _read_character_format(formats, offset)
                if own_bullet is not None:  # else as in the level above
                    has_bullet = own_bullet
                bullets.append(has_bullet)
            bullets_by_text_kind[text_kind] = bullets
        return bullets_by_text_kind

    def find_master_bullets(self, page):
        """{kind of text: [has_bullet of each level]} of the page's master; a title master uses its main master."""
        master_id = page.find(RECORD_SLIDE_SETTINGS).read_number(SLIDE_MASTER_ID)
        master = self.master_by_id.get(master_id, _Record())
        is_title_master = master.kind == RECORD_SLIDE
        if is_title_master:
            master_id = master.find(RECORD_SLIDE_SETTINGS).read_number(SLIDE_MASTER_ID)
            master = self.master_by_id.get(master_id, _Record())
        if master_id not in self.bullets_by_master_id:
            self.bullets_by_master_id[master_id] = self.read_bullets_by_text_kind(master)
        return self.bullets_by_master_id[master_id]

    # Shapes -------------------------------------------------------------------------

    def read_shapes(self, page, outline_texts):
        """The shapes on a slide, notes page or master; groups have their members as children."""
        root = page.find(RECORD_DRAWING, ART_DRAWING, ART_SHAPE_GROUP)
        return self.read_group(root, None, outline_texts, depth=0).children if root else []

    def read_group(self, record, space, outline_texts, depth):
        """A group as a shape with children. ``space`` is the _GroupSpace of the group around it, if there is one."""
        group, inner_space = _Shape(children=[]), None
        for index, part in enumerate(record):
            if index == 0:  # describes the group itself
                group = self.read_shape(part, space, outline_texts) or group
                group.children = []
                if depth:
                    inner_space = _read_group_space(part.find(ART_GROUP_COORDINATES), group)
                continue
            member = None
            if part.kind == ART_SHAPE:
                member = self.read_shape(part, inner_space, outline_texts)
            elif part.kind == ART_SHAPE_GROUP and depth < MAX_GROUP_DEPTH:
                member = self.read_group(part, inner_space, outline_texts, depth + 1)
            elif part.kind == ART_SHAPE_GROUP:
                self.warn("Shapes in too many nested groups were left out.")
            if member is not None:
                group.children.append(member)
        return group

    def read_shape(self, record, space, outline_texts):
        """One shape, or None when it is marked as deleted. A text that it takes from the outline is removed there."""
        shape, numbering = _Shape(), []
        for part in record:
            if part.kind == ART_SHAPE_ID:
                shape.kind = part.instance
                if part.read_number(4) & FLAG_DELETED_SHAPE:
                    return None
            elif part.kind in ART_PROPERTY_RECORDS:
                shape.properties.update(_read_shape_properties(part))
            elif part.kind == ART_POSITION:
                number_format, size = ("<h", 2) if len(part) < 16 else ("<i", 4)
                shape.top, shape.left, shape.right, shape.bottom = (
                    part.read_number(size * index, number_format) * EMU_PER_MASTER_UNIT for index in range(4))
            elif part.kind == ART_POSITION_IN_GROUP:
                group_space = space or _GroupSpace()
                left, top, right, bottom = (part.read_number(offset, "<i") for offset in (0, 4, 8, 12))
                shape.left = group_space.left + left * group_space.x_scale
                shape.right = group_space.left + right * group_space.x_scale
                shape.top = group_space.top + top * group_space.y_scale
                shape.bottom = group_space.top + bottom * group_space.y_scale
            elif part.kind == ART_TEXT_BOX:
                outline_reference = part.find(RECORD_OUTLINE_REFERENCE)
                if outline_reference:
                    texts, index = outline_texts, outline_reference.read_number()
                else:
                    texts, index = _read_text_bodies(part), 0
                if index < len(texts):
                    shape.text_body, texts[index] = texts[index], None  # a text belongs to one shape only
            elif part.kind == ART_SHAPE_DATA:
                self.read_shape_data(part, shape)
                tagged_records = _read_program_tag(part, PROGRAM_TAG_POWERPOINT_2000)
                numbering = next((_read_numbering_runs(tagged) for tagged in tagged_records
                                  if tagged.kind == RECORD_TEXT_NUMBERING), [])
        if shape.text_body is not None:
            shape.text_body.numbering, shape.text_body.shape_link_id = numbering, shape.link_id
        return shape

    @staticmethod
    def read_shape_data(record, shape):
        """Take what PowerPoint adds to a shape: its placeholder, object and hyperlink."""
        for part in record:
            if part.kind == RECORD_PLACEHOLDER:
                shape.placeholder = part.read_number(4, "<B")
            elif part.kind == RECORD_PLACEHOLDER_2007:
                shape.placeholder = part.read_number(0, "<B")
            elif part.kind == RECORD_OBJECT_REFERENCE:
                shape.object_id = part.read_number()
            elif part.kind == RECORD_ACTION:
                shape.link_id = _read_hyperlink_id(part) or shape.link_id

    # Text ---------------------------------------------------------------------------

    def inline_html(self, text_body, start, end, is_plain=False):
        """HTML of the characters of one paragraph; ``is_plain`` leaves out bold and italic, for titles and code."""
        points = [*text_body.find_format_changes(start, end), end]
        pieces = []
        for piece_start, piece_end in zip(points, points[1:]):
            look = _find_format(text_body.character_formats, piece_start, DEFAULT_CHARACTER_FORMAT)
            if piece_start in text_body.field_by_position and text_body.text[piece_start] == "*":
                is_slide_number = text_body.field_by_position[piece_start] == RECORD_SLIDE_NUMBER_FIELD
                content = str(self.slide_number) if is_slide_number else ""
            else:
                content = _clean_text(text_body.text[piece_start:piece_end])
                font_names = (self.font_names[font] for font in (look.symbol_font, look.font)
                              if font is not None and font < len(self.font_names))
                content = symbol_text(content, *font_names)
            tags = []
            if look.vertical_offset and content.strip():
                tags.append("sup" if look.vertical_offset > 0 else "sub")
            if look.is_bold and not is_plain:
                tags.append("strong")
            if look.is_italic and not is_plain:
                tags.append("em")
            address = self.address_by_link_id.get(text_body.find_link_id(piece_start))
            pieces.append((tags, address, escape(content, quote=False).replace("\v", "<br>")))
        return join_inline_pieces(pieces)

    def find_paragraphs(self, text_body):
        """(first character, end, level, bullet) of each paragraph with something in it.

        The bullet is None, SIMPLE_BULLET or (number of the scheme, first number).
        """
        inherited_bullets = [None] * MAX_TEXT_LEVELS
        for bullets in (self.default_bullets.get(TEXT_OTHER),
                        self.master_bullets.get(BASE_TEXT_KIND.get(text_body.kind)),
                        self.master_bullets.get(text_body.kind)):
            for level, has_bullet in enumerate(bullets or ()):
                if has_bullet is not None:
                    inherited_bullets[level] = has_bullet
        start = 0
        for line in text_body.text.split("\r"):
            level, has_bullet = _find_format(text_body.paragraph_formats, start, (0, None))
            if has_bullet is None:
                has_bullet = inherited_bullets[level]
            bullet = SIMPLE_BULLET if has_bullet else None
            if bullet and text_body.numbering:
                look = _find_format(text_body.character_formats, start, DEFAULT_CHARACTER_FORMAT)
                if look.numbering_index < len(text_body.numbering):
                    bullet = text_body.numbering[look.numbering_index] or bullet
            if _clean_text(line).strip():
                yield start, start + len(line), level, bullet
            start += len(line) + 1

    def text_html(self, text_body):
        """Paragraphs, nested lists and code of one text, in the same form as pptx_reader writes them."""
        output = []
        open_lists = []  # (level, tag) of each list that is not closed yet
        item_count_by_level, bullet_by_level = {}, {}

        def close_lists(above_level=-1):
            while open_lists and open_lists[-1][0] > above_level:
                _, open_tag = open_lists.pop()
                output.append(f"</li></{open_tag}>")

        for start, end, level, bullet in self.find_paragraphs(text_body):
            content = self.inline_html(text_body, start, end)
            if not re.sub(r"<[^>]*>|\s", "", content):
                continue
            if bullet is None:
                close_lists()
                if self.is_code(text_body, start, end):
                    line = self.inline_html(text_body, start, end, is_plain=True)
                    if output and output[-1] == "</pre>":
                        output[-1:] = ["\n", line, "</pre>"]
                    else:
                        output += ["<pre>", line, "</pre>"]
                else:
                    output.append(f"<p>{content}</p>")
                continue

            # A list in Markdown has only numbers such as "1."; letters and Roman numerals become part of the text.
            scheme_name, first_number, list_tag, label = "", 0, "ul", ""
            if bullet != SIMPLE_BULLET:
                scheme, first_number = bullet
                scheme_name = _numbering_scheme_name(scheme)
                list_tag = "ol" if scheme_name.startswith("arabic") else "ul"
            close_lists(level)
            if open_lists and open_lists[-1][0] == level:
                output.append("</li>")
                if bullet_by_level[level] != bullet:  # another scheme, or another first number: a new list
                    _, open_tag = open_lists.pop()
                    output.append(f"</{open_tag}>")
            if not open_lists or open_lists[-1][0] < level:
                output.append(f'<ol start="{first_number}">' if list_tag == "ol" else "<ul>")
                open_lists.append((level, list_tag))
                item_count_by_level[level] = 0
            bullet_by_level[level] = bullet
            if scheme_name and list_tag == "ul":
                label = list_number_text(scheme_name, first_number + item_count_by_level[level])
                item_count_by_level[level] += 1
            output.append(f"<li>{label}{content}")
        close_lists()
        return "".join(output)

    def is_code(self, text_body, start, end):
        """Whether all characters of a paragraph have a font that is used for program code."""
        fonts = {_find_format(text_body.character_formats, position, DEFAULT_CHARACTER_FORMAT).font
                 for position in text_body.find_format_changes(start, end)}
        return all(font is not None and font < len(self.font_names) and self.font_names[font] in CODE_FONTS
                   for font in fonts)

    def single_line_html(self, text_body):
        """A whole text on one line, without bold and italic."""
        lines = [self.inline_html(text_body, start, end, is_plain=True)
                 for start, end, *_ in self.find_paragraphs(text_body)]
        return " ".join(line.replace("<br>", " ") for line in lines).strip()

    # What a shape shows ---------------------------------------------------------------

    def is_hidden(self, shape):
        return shape.has_flags(SHAPE_VISIBILITY_FLAGS, FLAGS_HIDDEN) and not self.options.include_hidden

    def shape_html(self, shape):
        """The HTML of one shape that is not a title."""
        if self.is_hidden(shape):
            self.warn("Hidden slide objects were skipped.")
            return ""
        if shape.children is not None:
            if shape.has_flags(SHAPE_TABLE_FLAGS, FLAG_IS_TABLE):
                return self.table_html(shape)
            members = "".join(self.shape_html(child) for child in shapes_in_reading_order(shape.children))
            return self.description_html(shape) + members + self.link_html(shape)
        output, picture_number = "", shape.picture_number()
        if shape.object_id in self.object_by_id:
            output = self.embedded_object_html(shape, picture_number)
        elif picture_number:
            output = f"<p>{self.picture_html(picture_number, shape)}</p>"
        if shape.object_id in self.media_ids:
            self.warn("Embedded audio and video were left out.")

        text_body = shape.text_body
        if text_body is None or not text_body.text.strip():
            wordart_text = shape.text_property(SHAPE_WORDART_TEXT)
            if not output and not wordart_text.strip():
                return self.description_html(shape) + self.link_html(shape)
            wordart_lines = re.split(r"[\r\n\v]+", wordart_text)
            return output + "".join(f"<p>{escape(line)}</p>" for line in wordart_lines if line.strip())
        if shape.placeholder in HEADER_FOOTER_PLACEHOLDERS:
            line = " ".join(self.single_line_html(text_body).split())
            if line:
                self.headers_and_footers.append(line)
            return output
        has_only_slide_number_fields = set(text_body.field_by_position.values()) == {RECORD_SLIDE_NUMBER_FIELD}
        if has_only_slide_number_fields and re.fullmatch(r"\W*\d*\W*", _clean_text(text_body.text)):
            return output  # the comment before each slide already has the number
        return output + self.text_html(text_body)

    def table_html(self, group):
        """A table, which is a group in the file: a shape for each cell, and lines for the borders."""
        cells = [shape for shape in group.children if shape.kind != LINE_SHAPE and shape.children is None]
        row_tops = sorted({round(cell.top) for cell in cells})
        column_lefts = sorted({round(cell.left) for cell in cells})
        if max(len(cells), len(row_tops) * len(column_lefts)) > MAX_TABLE_CELLS:
            return "".join(self.shape_html(cell) for cell in shapes_in_reading_order(cells))
        row_by_top = {top: row for row, top in enumerate(row_tops)}
        column_by_left = {left: column for column, left in enumerate(column_lefts)}
        cell_by_place = {}  # (row span, column span, content) by (row, column)
        covered_places = set()  # where a merged cell goes on
        for cell in cells:
            row, column = row_by_top[round(cell.top)], column_by_left[round(cell.left)]
            row_span = max(1, bisect_right(row_tops, round(cell.bottom) - 1) - row)
            column_span = max(1, bisect_right(column_lefts, round(cell.right) - 1) - column)
            _, _, content_before = cell_by_place.get((row, column), (1, 1, ""))
            content = content_before + self.table_cell_html(cell.text_body)
            cell_by_place[row, column] = row_span, column_span, content
            covered_places |= {(row + y, column + x) for y in range(row_span) for x in range(column_span)}
        covered_places -= cell_by_place.keys()  # where cells start; those that overlap keep their text
        if not cells:
            return ""
        rows = _table_rows_html(cell_by_place, covered_places, len(row_tops), len(column_lefts))
        return f'<table role="table">{rows}</table>'

    def table_cell_html(self, text_body):
        """The paragraphs of a cell. Numbers become part of the text, because a cell in Markdown cannot hold a list."""
        if text_body is None:
            return ""
        output, item_counts = "", {}
        for start, end, level, bullet in self.find_paragraphs(text_body):
            line = self.inline_html(text_body, start, end)
            if bullet not in {None, SIMPLE_BULLET}:
                scheme, first_number = bullet
                item_count = item_counts.get((level, bullet), 0)
                line = list_number_text(_numbering_scheme_name(scheme), first_number + item_count) + line
                item_counts[level, bullet] = item_count + 1
            output += f"<p>{line}</p>"
        return output

    def link_html(self, shape):
        """The address that a click on a shape without text opens."""
        address = self.address_by_link_id.get(shape.link_id)
        return safe_web_address(address) if address else ""

    @staticmethod
    def description_html(shape):
        """The alternative text that a person wrote for a drawing."""
        text = " ".join(description_without_path(_clean_text(shape.text_property(SHAPE_DESCRIPTION))).split())
        return f"<p>{escape(f'[Alternative text: {text}]', quote=False)}</p>" if text else ""

    def embedded_object_html(self, shape, picture_number):
        """An object of another program: its own content, else its picture, else its name."""
        record = self.object_by_id[shape.object_id]
        strings = {part.instance: _decode_string(part.body()) for part in record if part.kind == RECORD_STRING}
        program = strings.get(STRING_OBJECT_PROGRAM, "")
        label = strings.get(STRING_OBJECT_LABEL) or program or "object"
        persist_id = record.find(RECORD_OLE_OBJECT_SETTINGS).read_number(OLE_OBJECT_PERSIST_ID)
        offset = self.offset_by_persist_id.get(persist_id)
        is_chart, content = False, ""
        if offset not in self.converted_object_offsets:  # a copy on another slide is shown as its picture
            self.converted_object_offsets.add(offset)
            stored_object = self.read_persist_object(persist_id, RECORD_OLE_OBJECT_DATA)
            is_chart, content = self.convert_embedded_object(stored_object, label, program)
        if content and not (is_chart and picture_number):
            return content
        if not content and program not in PICTURE_PROGRAMS:
            self.warn(OBJECTS_WARNING)
        if picture_number:
            return f"<p>{self.picture_html(picture_number, shape, label)}</p>" + content
        return f"<p>{escape(f'[Embedded object: {label}]')}</p>"

    def convert_embedded_object(self, record, label, program):
        """(is_chart, HTML) of a stored object; no HTML for a program whose files the app cannot read."""
        data = record.body()
        if record.instance == COMPRESSED_OBJECT:
            data = self.unpack(data[4:])  # the size of the unpacked data stands before it
        try:
            with open_compound_file(BytesIO(data)) as container:
                workbook = _read_stream(container, "Workbook", "Book")
                package = _read_stream(container, "Package")  # a file of Office 2007 or later
                attachment = _read_stream(container, "\x01Ole10Native")
                if workbook:
                    suffix = ".xls"
                elif container.exists("WordDocument"):
                    suffix = ".doc"
                elif container.exists("PowerPoint Document"):
                    suffix = ".ppt"
                else:
                    suffix = ""
        except Exception:  # olefile has no common error for damaged files
            return False, ""
        if program.startswith("MSGraph") or workbook[4:8] in GRAPH_WORKBOOK_TYPES:
            return True, graph_chart_to_html(workbook)

        is_attached_file = not package and not suffix
        if package:
            data, name = package, label + {"Word": ".docx", "Powe": ".pptx"}.get(program[:4], ".xlsx")
        elif suffix:
            name = label + suffix
        elif program == "Package":
            name, data = _read_attached_file(attachment)
        else:
            return False, ""
        # A slide shows the results of a sheet, never its formulas.
        markdown, warnings = convert_embedded_file(data, name, replace(self.options, spreadsheet_view="cached"))
        for warning in warnings:
            self.warn(warning)
        if not markdown:
            return False, f"<p>{escape(f'[Embedded object: {name}]')}</p>" if is_attached_file and data else ""
        if name.endswith((".ppt", ".pptx")):  # its slides are not slides of this presentation
            markdown = re.sub(r"^<!-- Slide number: \d+ -->\n*", "", markdown, flags=re.M)
        token = new_placeholder_block()
        self.markdown_by_token[token] = markdown
        return "Chart" in program, f"<div>{token}</div>"

    # Pictures -----------------------------------------------------------------------

    def picture_html(self, number, shape, name=""):
        """An <img> for a picture of the presentation by its number, or its name where it cannot be shown."""
        label = self.picture_label(shape, name)
        entry = self.picture_entries[number - 1] if number <= len(self.picture_entries) else _Record()
        # By the offset of its data, because some programs list a picture once for each use
        offset = entry.read_number(STORED_PICTURE_OFFSET) if entry.kind == ART_STORED_PICTURE else None
        is_first_use = offset not in self.saved_picture_by_offset
        if is_first_use:
            self.saved_picture_by_offset[offset] = self.save_picture(number, offset)
        file_name, size = self.saved_picture_by_offset[offset]
        # A copy may take only half of what is left, so that new pictures go first.
        size_limit = self.picture_bytes_left if is_first_use else self.picture_bytes_left // 2
        if not file_name or size > size_limit:
            self.warn("Some pictures were left out because the Markdown would become too large." if file_name else
                      "Some pictures are missing or in a format Markdown viewers cannot show.")
            return escape(f"[Picture not included: {label}]")
        self.picture_bytes_left -= size
        image = f'<img src="{file_name}" alt="{escape(label)}">'
        address = self.address_by_link_id.get(shape.link_id)
        return f'<a href="{escape(address)}">{image}</a>' if address else image

    @staticmethod
    def picture_label(shape, name):
        """The alternative text of a picture: its description, the given name, or what the file calls it."""
        label = (shape.text_property(SHAPE_DESCRIPTION) or name or shape.text_property(SHAPE_PICTURE_NAME)
                 or shape.text_property(SHAPE_NAME) or "Picture")
        if re.match(r"[A-Za-z]:\\|\\\\", label):  # the path on the author's computer
            label = PureWindowsPath(label).name or "Picture"
        return re.split(r"\s+[0-9A-F]{8}\S", label)[0]  # Macs wrote the disk behind the file name

    def save_picture(self, number, offset):
        """(file name, size in bytes) of a picture that is written beside the page, ("", 0) if it cannot be shown."""
        data, suffix = self.read_picture(offset)
        if not data:
            return "", 0
        file_name = f"image{number}{suffix}"
        (self.folder / file_name).write_bytes(data)
        return file_name, len(data)

    def read_picture(self, offset):
        """(data, suffix) of the picture at an offset of the picture stream, without data if it cannot be shown."""
        if offset is None:
            return None, ""
        if self.key_function:
            record = self.decrypt_record(self.picture_stream, offset, 0, is_picture=True)
        else:
            record = _read_record(self.picture_stream, offset)
        if not ART_FIRST_PICTURE <= record.kind <= ART_LAST_PICTURE:
            return None, ""
        has_second_digest = record.instance & 1
        start = record.start + (32 if has_second_digest else 16)
        if record.kind in ART_METAFILES:
            is_compressed = record.data[start + 32:start + 33] == b"\0"
            data = record.data[start + METAFILE_HEADER_SIZE:record.end]
            if is_compressed:
                data = self.unpack(data)
        else:
            data = record.data[start + 1:record.end]
        for signature, suffix in ((b"\x89PNG", ".png"), (b"\xff\xd8", ".jpg"), (b"GIF8", ".gif")):
            if data.startswith(signature):
                return data, suffix
        return convert_to_png(data), ".png"

    # Pages --------------------------------------------------------------------------

    def slide_html(self, page, outline_texts):
        """One slide as HTML: title, shapes from top to bottom, notes."""
        settings = page.find(RECORD_SLIDE_SETTINGS)
        self.master_bullets = self.find_master_bullets(page)
        shapes = shapes_in_reading_order(self.read_shapes(page, outline_texts))
        visible_texts = [shape for shape in shapes if shape.text_body is not None and not self.is_hidden(shape)]
        titles = [shape for shape in visible_texts if shape.placeholder in TITLE_PLACEHOLDERS]
        if not titles:  # a title that lost its placeholder keeps its kind of text
            title_texts = [shape for shape in visible_texts if shape.text_body.kind in TITLE_TEXTS]
            titles = title_texts if len(title_texts) == 1 else []
        headings = [self.single_line_html(shape.text_body) for shape in titles]
        output = "".join(f"<h1>{heading}</h1>" for heading in headings if heading)
        output += "".join(self.shape_html(shape) for shape in shapes if shape not in titles)
        self.collect_master_text(page)
        self.collect_headers_and_footers(
            page.find(RECORD_HEADERS_FOOTERS) or self.headers_by_page_kind.get(HEADERS_OF_SLIDES, _Record()),
            self.master_by_id.get(settings.read_number(SLIDE_MASTER_ID)))

        notes_id = self.notes_persist_id_by_page_id.pop(settings.read_number(SLIDE_NOTES_ID), None)
        notes_page = self.read_persist_object(notes_id, RECORD_NOTES)
        if not notes_page:
            return output
        self.collect_headers_and_footers(
            notes_page.find(RECORD_HEADERS_FOOTERS) or self.headers_by_page_kind.get(HEADERS_OF_NOTES, _Record()))
        notes_shapes = shapes_in_reading_order(self.read_shapes(notes_page, []))
        notes = "".join(self.shape_html(shape) for shape in notes_shapes)
        return output + ("<h3>Notes:</h3>" + notes if notes else "")

    def collect_master_text(self, page):
        """Add text that the masters put on every slide, such as "Confidential", to the headers and footers."""
        for _ in range(2):  # a title master shows what is on its main master
            settings = page.find(RECORD_SLIDE_SETTINGS)
            page = self.master_by_id.get(settings.read_number(SLIDE_MASTER_ID))
            if not page or not settings.read_number(SLIDE_FLAGS, "<H") & FLAG_SHOWS_MASTER_SHAPES:
                return
            if page not in self.masters_listed:
                self.masters_listed.add(page)
                self.collect_text_of_shapes(shapes_in_reading_order(self.read_shapes(page, [])))

    def collect_text_of_shapes(self, shapes):
        """Add the text of a master's shapes, without placeholders and the number of the slide."""
        for shape in shapes:
            if self.is_hidden(shape) or shape.placeholder:
                continue
            self.collect_text_of_shapes(shapes_in_reading_order(shape.children or ()))
            if shape.text_body:
                text, field_by_position = shape.text_body.text, shape.text_body.field_by_position
            else:
                text, field_by_position = shape.text_property(SHAPE_WORDART_TEXT), {}
            text = "".join(char for position, char in enumerate(text) if position not in field_by_position)
            text = " ".join(_clean_text(text).split())
            has_slide_number = RECORD_SLIDE_NUMBER_FIELD in field_by_position.values()
            is_slide_number = has_slide_number and re.fullmatch(r"\W*\w*\W*", text)  # alone, or as in "Page 3"
            if re.search(r"\w", text) and not is_slide_number:
                self.headers_and_footers.append(escape(text, quote=False))

    def collect_headers_and_footers(self, headers, master=None):
        """Add header, footer and fixed date of a page; a footer without a text of its own shows the master's."""
        flags = headers.find(RECORD_HEADERS_FOOTERS_FLAGS).read_number(2, "<H")
        strings = {part.instance: _clean_text(part.text()) for part in headers if part.kind == RECORD_STRING}
        if master and flags & FLAG_FOOTER and not strings.get(STRING_FOOTER):
            if master not in self.footer_by_master:
                self.footer_by_master[master] = self.read_master_footer(master)
            strings[STRING_FOOTER] = self.footer_by_master[master]
        for instance, flag in ((STRING_DATE, FLAG_DATE), (STRING_HEADER, FLAG_HEADER), (STRING_FOOTER, FLAG_FOOTER)):
            text = " ".join(strings.get(instance, "").split())
            if text and flags & flag:
                self.headers_and_footers.append(escape(text, quote=False))

    def read_master_footer(self, master):
        """The text in the footer of a master, empty where it only stands for the footer of each slide."""
        for shape in self.read_shapes(master, []):
            text_body = shape.text_body
            if shape.placeholder == FOOTER_PLACEHOLDER and text_body is not None and not text_body.field_by_position:
                return _clean_text(text_body.text)
        return ""

    def collect_comments(self, page):
        """Add the comments on the current slide to the list of comments."""
        for record in _read_program_tag(page, PROGRAM_TAG_POWERPOINT_2002):
            strings = {part.instance: " ".join(_clean_text(part.text()).split()) for part in record
                       if part.kind == RECORD_STRING}
            author, text = strings.get(STRING_COMMENT_AUTHOR), strings.get(STRING_COMMENT_TEXT)
            if record.kind == RECORD_COMMENT and text:
                author_note = f" ({author})" if author else ""
                self.comments.append(escape(f"Slide {self.slide_number}{author_note}: {text}", quote=False))

    def convert(self):
        """The HTML blocks of the whole presentation."""
        blocks, hidden_slide_numbers = [], []
        for slide_number, (persist_id, _, outline_records) in enumerate(self.slides, 1):
            token = new_placeholder_block()
            self.markdown_by_token[token] = f"<!-- Slide number: {slide_number} -->"
            blocks.append(f"<div>{token}</div>")
            page, self.slide_number = self.read_persist_object(persist_id, RECORD_SLIDE), slide_number
            is_hidden = page.find(RECORD_SLIDE_SHOW_SETTINGS).read_number(SLIDE_SHOW_FLAGS, "<H") & FLAG_HIDDEN_SLIDE
            if is_hidden and not self.options.include_hidden:
                hidden_slide_numbers.append(slide_number)
            elif page:
                blocks.append(self.slide_html(page, _read_text_bodies(outline_records)))
                self.collect_comments(page)
            else:
                blocks += self.outline_html(outline_records)
                self.warn("Some slides are damaged; at most their outline could be read.")
            progress.report(slide_number, len(self.slides))
        if hidden_slide_numbers:
            self.warnings.insert(0, HIDDEN_SLIDES_WARNING.format(", ".join(map(str, hidden_slide_numbers))))
        return blocks + self.closing_lists_html()

    def outline_html(self, outline_records):
        """The blocks of a slide that is damaged, from its text in the list of slides."""
        self.master_bullets = {}
        return [f"<h1>{self.single_line_html(text_body)}</h1>" if text_body.kind in TITLE_TEXTS
                else self.text_html(text_body) for text_body in _read_text_bodies(outline_records)]

    def closing_lists_html(self):
        """The blocks behind the last slide: headers and footers, and comments, each text once."""
        output = ""
        for title, items, warning in (
            ("Headers and footers", self.headers_and_footers,
             "Slide headers, footers and dates are listed at the end."),
            ("Comments", self.comments, "Slide comments are listed at the end."),
        ):
            if items:
                list_items = "".join(f"<li>{item}</li>" for item in dict.fromkeys(items))
                output += f"<h2>{title}</h2><ul>{list_items}</ul>"
                self.warn(warning)
        return ["<hr>", output] if output else []


def _table_rows_html(cell_by_place, covered_places, row_count, column_count):
    """The rows of a table. One with merged cells stays HTML in the Markdown: each row on a line, no header cells."""
    has_merged_cells = bool(covered_places)
    output = ""
    for row in range(row_count):
        output += "<tr>"
        for column in range(column_count):
            if (row, column) in covered_places:
                continue
            row_span, column_span, content = cell_by_place.get((row, column), (1, 1, ""))
            if row == 0 and not has_merged_cells:
                output += f"<th>{_remove_bold_around_all(content)}</th>"
                continue
            spans = f' colspan="{column_span}"' if column_span > 1 else ""
            spans += f' rowspan="{row_span}"' if row_span > 1 else ""
            output += f"<td{spans}>{content}</td>"
        output += "</tr>\n" if has_merged_cells else "</tr>"
    return output


def graph_chart_to_html(data):
    """The title and data sheet of a Microsoft Graph chart; its records follow [MS-OGRAPH]."""
    workbook = _GraphWorkbook(data)
    text_by_place = {}  # by (row, column)
    title, last_text, number_formats = "", "", dict(BUILTIN_NUMBER_FORMATS)
    for kind, body in workbook:
        if kind in {GRAPH_NUMBER_CELL, GRAPH_TEXT_CELL} and len(body) >= 8:
            place = struct.unpack_from("<HH", body)
            if kind == GRAPH_TEXT_CELL:
                text_by_place[place] = workbook.read_string(body, 7)
            elif len(body) >= 15:
                value = struct.unpack_from("<d", body, 7)[0]
                number_format = number_formats.get(int.from_bytes(body[5:7], "little"))
                text_by_place[place] = format_number(value, number_format)
        elif kind == GRAPH_NUMBER_FORMAT:
            number_formats[int.from_bytes(body[:2], "little")] = workbook.read_string(body, 2)
        elif kind == GRAPH_CHART_TEXT:
            last_text = workbook.read_string(body, 2)
        elif kind == GRAPH_TEXT_OWNER and body[:2] == GRAPH_OWNER_IS_TITLE:
            title = " ".join(last_text.split())
    text_by_place = {place: text.strip() for place, text in text_by_place.items() if text.strip()}
    rows = sorted({row for row, _ in text_by_place})
    columns = sorted({column for _, column in text_by_place})
    is_nearly_empty = len(rows) * len(columns) > 10_000 + 4 * len(text_by_place)
    if not text_by_place or is_nearly_empty:
        return ""
    lines = ("".join(f"<td>{escape(text_by_place.get((row, column), ''), quote=False)}</td>" for column in columns)
             for row in rows)
    header_line = next(lines).replace("td>", "th>")
    heading = "Chart: " + escape(title, quote=False) if title else "Chart"
    return (f"<h3>{heading}</h3><table><tr>{header_line}</tr>"
            + "".join(f"<tr>{line}</tr>" for line in lines) + "</table>")


class _GraphWorkbook:
    """The workbook stream of a Microsoft Graph chart; looping over it gives (type, body) of its records."""

    def __init__(self, data):
        self.data = data
        # In the newer version a byte before each string tells whether its characters take two bytes.
        self.has_string_flags = data[5:6] == b"\6"

    def __iter__(self):
        offset = 0
        while offset + 4 <= len(self.data):
            kind, size = struct.unpack_from("<HH", self.data, offset)
            yield kind, self.data[offset + 4:offset + 4 + size]
            offset += 4 + size

    def read_string(self, body, offset):
        """The string at an offset, where its length stands in one byte."""
        length = body[offset] if offset < len(body) else 0
        offset += 1
        is_utf16 = self.has_string_flags and body[offset:offset + 1] == b"\1"
        if self.has_string_flags:
            offset += 1
        data = body[offset:offset + length * (2 if is_utf16 else 1)]
        return _clean_text(data.decode("utf-16-le" if is_utf16 else "cp1252", "replace"))


def _read_attached_file(data):
    """(name, content) of a file that was dropped on a slide, from the stream Ole10Native."""
    name, _, rest = data[6:].partition(b"\0")
    _, _, rest = rest.partition(b"\0")  # its path on the author's computer
    second_path_size = int.from_bytes(rest[4:8], "little")
    content_offset = 12 + second_path_size
    content_size = int.from_bytes(rest[content_offset - 4:content_offset], "little")
    file_name = PureWindowsPath(_clean_text(name.decode("cp1252", "replace"))).name or "file"
    return file_name, rest[content_offset:content_offset + content_size]


class _Record95(_Record):
    """A record of PowerPoint 95, whose header is twice as long."""

    __slots__ = ()

    def __iter__(self):
        offset = self.start
        while offset + 16 <= self.end:
            kind, _, size, instance = struct.unpack_from("<IIII", self.data, offset)
            offset += 16
            yield _Record95(self.data, kind, instance, offset, min(offset + size, self.end))
            offset += size


def _convert_powerpoint_95(data):
    """(HTML blocks, {token: Markdown}) with the text of a PowerPoint 95 presentation, slide by slide."""
    document = _Record95(data, end=len(data)).find(RECORD_ROOT_95, RECORD_DOCUMENT)
    slides = [slide for part in document if part.kind == RECORD_LIST_95
              for slide in part if slide.kind == RECORD_SLIDE]
    blocks, markdown_by_token = [], {}
    for slide_number, slide in enumerate(slides, 1):
        token = new_placeholder_block()
        markdown_by_token[token] = f"<!-- Slide number: {slide_number} -->"
        blocks.append(f"<div>{token}</div>")
        titles_first = sorted(_read_texts_95(slide), key=lambda text: text[0] not in TITLE_PLACEHOLDERS_95)
        for placeholder, lines in titles_first:
            if placeholder in TITLE_PLACEHOLDERS_95:
                blocks.append(f"<h1>{' '.join(lines)}</h1>")
            else:
                blocks += [f"<p>{line}</p>" for line in lines]
        notes = [f"<p>{line}</p>" for placeholder, lines in _read_texts_95(slide.find(RECORD_NOTES))
                 if placeholder == NOTES_PLACEHOLDER_95 for line in lines]
        if notes:
            blocks += ["<h3>Notes:</h3>", *notes]
        progress.report(slide_number, len(slides))
    return blocks, markdown_by_token


def _read_texts_95(page):
    """(placeholder, lines as HTML) of each text on a page, from top to bottom."""
    shapes, lines_by_shape = [], {}

    def collect(record, shape):
        for part in record:
            if part.kind == RECORD_POSITION_95:
                shape = replace(shape, left=part.read_number(16, "<i") * EMU_PER_MASTER_UNIT,
                                top=part.read_number(20, "<i") * EMU_PER_MASTER_UNIT)
            elif part.kind == RECORD_PLACEHOLDER_95:
                shape = _Shape(placeholder=part.read_number(0, "<B"))
            elif part.kind == RECORD_STRING_95 and part.instance == SHAPE_TEXT_INSTANCE_95:
                lines = _clean_text(part.body().decode("cp1252", "replace")).split("\v")
                lines_by_shape[shape] = [escape(line, quote=False) for line in lines if line.strip()]
                shapes.append(shape)
            elif part.kind in CONTAINER_RECORDS_95:
                collect(part, shape)

    collect(page, _Shape())
    return [(shape.placeholder, lines_by_shape[shape]) for shape in shapes_in_reading_order(shapes)
            if lines_by_shape[shape]]


def _read_stream(container, *names):
    """The content of the first stream that the OLE file has under one of these names, empty if it has none."""
    return next((container.openstream(name).read() for name in names
                 if container.get_type(name) == olefile.STGTY_STREAM), b"")


def _read_streams(source):
    """{name: content} of the streams a presentation needs, empty where one is missing."""
    names = "PowerPoint Document", "Pictures", "Current User", "Header", "PP40"
    try:
        with open_compound_file(str(source)) as container:
            # A file for both versions has the newer presentation in this folder, beside a copy for PowerPoint 95.
            folder = "PP97_DUALSTORAGE/" if container.exists("PP97_DUALSTORAGE") else ""
            return {name: _read_stream(container, folder + name) for name in names}
    except Exception as exc:  # olefile has no common error for damaged files
        raise UnsupportedSource(DAMAGED_MESSAGE) from exc


def ppt_to_html(source, folder, options, password=None):
    """(page, warnings, {token: Markdown}) of a presentation; the page and its pictures are written to ``folder``.

    The Markdown takes the place of its token once the page has been converted.
    """
    streams = _read_streams(source)
    if streams["PP40"]:
        raise UnsupportedSource("This file was saved by PowerPoint 4 or older. "
                                "Open it in a newer PowerPoint, save it as .pptx, and convert again.")
    if streams["Header"]:
        blocks, markdown_by_token = _convert_powerpoint_95(streams["PowerPoint Document"])
        if not blocks:
            raise UnsupportedSource(DAMAGED_MESSAGE)
        return write_html_page("", blocks, folder), [POWERPOINT_95_WARNING], markdown_by_token
    converter = _PresentationConverter(streams, folder, options, password)
    blocks = converter.convert()
    return write_html_page("", blocks, folder), converter.warnings, converter.markdown_by_token
