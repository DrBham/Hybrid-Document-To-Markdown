"""Read Word 97-2003 documents (.doc), and their forerunners, into one local HTML page.

``doc_to_html`` is the entry for a file. The format is Microsoft's [MS-DOC]; its codes stand in doc_format. Text is
addressed by character position, counted in UTF-16 units over all pieces of the text. Formats are addressed by the
byte offset of the character in the file.

``DocumentWriter`` holds the paragraphs, tables, notes and fields of a document and writes them as HTML. The reader
of Rich Text Format uses it too.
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
from . import doc_format as codes, embedded_files
from .doc_format import read_art_records, read_position_table, read_string_table, read_u16, read_u32
from .docx_drawings import CAPTION_PATTERN, meaningful_alt_text
from .docx_fields import (FIELD_ARGUMENT_PATTERN, GENERATED_FIELDS, LINK_FIELD_PATTERN, generated_field_text,
                          text_with_address)
from .docx_numbering import ListLevel, ListNumbering, format_list_number
from .docx_structure import (CODE_FONTS, CODE_LINE_PATTERN, CODE_STYLE_PATTERN, COURIER_FONTS, MARKDOWN_NUMBER_PATTERN,
                             NUMERIC_LABEL_PATTERN, PAGE_NUMBER_PATTERN, SECTION_NAME_PATTERN, SECTION_TITLE_PATTERN)
from .drawing_text import read_drawing
from .embedded_files import convert_embedded_file, new_placeholder_block
from .html_converter import url_scheme, write_html_page
from .office_package import DAMAGED_MESSAGE, PASSWORD_NEEDED_MESSAGE, open_compound_file

# Number formats (nfc) under the names of WordprocessingML.
LIST_NUMBER_FORMATS = (
    "decimal upperRoman lowerRoman upperLetter lowerLetter ordinal cardinalText ordinalText hex chicago "
    "ideographDigital japaneseCounting aiueo iroha decimalFullWidth decimalHalfWidth japaneseLegal "
    "japaneseDigitalTenThousand decimalEnclosedCircle decimalFullWidth2 aiueoFullWidth irohaFullWidth decimalZero "
    "bullet").split()
_NO_LIST_LABEL = 255  # a number format
# The code page of a font's character set
WINDOWS_CHARSETS = {
    77: "mac_roman", 128: "cp932", 129: "cp949", 134: "gbk", 136: "cp950", 161: "cp1253", 162: "cp1254",
    177: "cp1255", 178: "cp1256", 186: "cp1257", 204: "cp1251", 222: "cp874", 238: "cp1250"}

_TEXT_BREAK_PATTERN = re.compile("[\r\x07\x0c]")
CONTROL_CHARACTERS = re.compile("[\x00-\x08\x0a-\x1f\x7f-\x9f\xad]")
# Before Word 97: the characters from 0x80 on are letters in some code pages.
_OLD_CONTROL_CHARACTERS = re.compile("[\x00-\x08\x0a-\x1f\x7f]")
_SURROGATE_OR_PRIVATE_PATTERN = re.compile("[\ud800-\udfff\ue000-\uf8ff\ufffe\uffff]")
_FIELD_MARK_PATTERN = re.compile("[\x13-\x15]")
_STRONG_TAG_PATTERN = re.compile("</?strong>")
_WHOLE_PARAGRAPH_PATTERN = re.compile("^<p>(.*)</p>$", re.S)
_LIST_BULLET, _LIST_AUTOMATIC, _LIST_CONTENTS = "bullet", "automatic", "contents"

_MISSING_ALT = 'alt="\0"'  # stands in an <img> until a caption describes the picture
_DEFAULT_ALT = 'alt="Word document image"'
_CODE_STYLE_NAME = "\0code"  # the style name of a paragraph that was recognized as code
_PAGE_NUMBER_FONT = "\0page"  # the font name of text that comes from a page number field
# A value of DocumentWriter.side_text: no notes and no embedded files, but the pictures count.
HEADER_OR_FOOTER = "edge"

_PAGE_FIELDS = {"PAGE", "NUMPAGES", "SECTIONPAGES", "SECTION"}
_HIDDEN_RESULT_FIELDS = {"ASK", "SET", "XE", "TC", "TA", "RD", "PRIVATE"}  # Word never shows their result
DELETIONS_WARNING = "Tracked deletions were left out; the text is shown with all changes accepted."
HIDDEN_TEXT_WARNING = "Hidden Word text was skipped."
_DAMAGED_PARTS_WARNING = "Parts of this document are damaged and were left out; compare it with the original."

_TWIPS_PER_INCH = 1440
_SAME_EDGE_TWIPS = 60  # cell edges this close, a few points, are one column to the eye
_MOVED_ROW_TWIPS = 400  # 7 mm: a row that starts less than this further right is moved, not in another column
_EMU_PER_TWIP = 635
_MAX_PICTURE_EMU = 914400 * 22  # 22 inches
_MAX_OBJECTS = 50
MAX_NESTED_FIELDS = 50  # inside each other
_MAX_NESTED_TABLES = 20
_MAX_NESTED_BOXES = 5
_MAX_NESTED_SHAPE_GROUPS = 20
_MAX_STYLE_PARENTS = 50
_CAPTION_SEARCH_BLOCKS = 20  # before and after a picture
_FORMAT_PAGE_BYTES, _MAX_RUNS_IN_FORMAT_PAGE = 512, 101
_PAGE_NUMBER_BITS = 0x3FFFFF  # of an entry that points to such a page

_DESCRIPTION_BY_SUFFIX = {
    ".xls": "Excel sheet", ".xlsx": "Excel sheet", ".xlsm": "Excel sheet", ".xlsb": "Excel sheet",
    ".doc": "Word document", ".docx": "Word document", ".docm": "Word document",
    ".ppt": "PowerPoint presentation", ".pptx": "PowerPoint presentation", ".pptm": "PowerPoint presentation",
    ".odt": "text document", ".ods": "spreadsheet", ".odp": "presentation"}


def with_wmf_size_header(picture, width, height):
    """A WMF picture with the header that says its size in twips."""
    header = struct.pack("<IHhhhhHI", 0x9AC6CDD7, 0, 0, 0, min(width, 32767), min(height, 32767), _TWIPS_PER_INCH, 0)
    checksum = 0
    for word in struct.unpack("<10H", header):
        checksum ^= word
    return header + struct.pack("<H", checksum) + picture


def _single_spaced(text):
    return " ".join(text.split())


def _shape_string(properties, number):
    """A text property of a shape up to its first NUL, or an empty text."""
    value = properties.get(number)
    return value.decode("utf-16-le", "replace").split("\0")[0] if isinstance(value, bytes) else ""


# A part of the text that was saved on its own: characters start to end, at a byte offset, with 1 or 2 bytes each,
# and a modifier that applies to all of it.
Piece = namedtuple("Piece", "start end offset width modifier")
_StyleDefinition = namedtuple(
    "_StyleDefinition", "built_in_number name parent kind paragraph_modifiers character_modifiers")
# Text with one format. ``strong`` is the bold that the style of the paragraph does not say already, ``shown_bold``
# is any bold. ``script`` is "sup", "sub" or "". ``html`` and ``text`` hold the same content in both forms.
Span = namedtuple("Span", "link strong em script strike code font shown_bold html text")


@dataclass
class _Style:
    """A style with everything that it inherits."""
    name: str = ""
    paragraph: dict = field(default_factory=dict)
    character: dict = field(default_factory=dict)


@dataclass
class Paragraph:
    style: int = 0
    style_name: str = ""
    properties: dict = field(default_factory=dict)  # see doc_format.PARAGRAPH_PROPERTIES
    spans: list = field(default_factory=list)
    blocks_after: list = field(default_factory=list)  # text boxes and embedded files that are anchored in it
    list_item: tuple | None = None  # (kind, label, level, list) as in docx_structure
    place: str = ""  # "cell", "box" or "note" when it does not stand in the text itself
    text_range: tuple = (0, 0)
    anchors: list = field(default_factory=list)  # bookmarks that links in the text jump to
    has_sequence_field: bool = False  # a number that counts pictures or tables, so it is a caption

    @property
    def text(self):
        return "".join(span.text for span in self.spans)

    @property
    def text_with_addresses(self):
        """Its text for a plain list, where the address of a link stands behind its words."""
        return "".join(text_with_address("".join(span.text for span in spans), link)
                       for link, spans in groupby(self.spans, lambda span: span.link))


@dataclass
class Table:
    rows: list = field(default_factory=list)  # (properties of the row, blocks of each cell)
    cells: list = field(default_factory=list)  # of the row that is being read
    blocks: list = field(default_factory=list)  # of the cell that is being read


@dataclass
class Field:
    """A field whose end has not been read yet."""
    has_result: bool
    code: str = ""
    kind: str = ""  # the first word of the code
    link: str = ""
    in_result: bool = False  # past the separator, where the text that Word shows stands
    hides_result: bool = False
    shown: bool = False  # its result has text or a picture
    code_formatting: dict | None = None  # of the last run of the code
    form_data: int | None = None  # where the Data stream describes the form field
    object_program: str = ""  # the program of an embedded object that has not been converted


class DocumentWriter:
    """The text of one document with its formats, and the HTML made of it.

    ``formatting`` is everywhere the dict that describes a run of characters, with the names of
    doc_format.CHARACTER_PROPERTIES. "heavy" is added for any bold, and "coded" for a character style for code.
    """

    def __init__(self, main, table, data, folder, options, objects):
        """Read a .doc file from its three streams: the text, the tables, and the pictures."""
        self.main, self.table, self.data = main, table, data
        self.prepare_writer(folder, options, objects)
        version, language, flags = (
            read_u16(main, offset) for offset in (codes.HEADER_VERSION, codes.HEADER_LANGUAGE, codes.HEADER_FLAGS))
        self.is_before_word_97 = version < codes.VERSION_WORD_97
        # Word 95 for East Asia already writes UTF-16.
        self.has_byte_text = self.is_before_word_97 and not flags & codes.FLAG_UTF16_TEXT
        self.control_characters = _OLD_CONTROL_CHARACTERS if self.is_before_word_97 else CONTROL_CHARACTERS
        is_macintosh = read_u16(main, codes.HEADER_CHARACTER_SET) == codes.CHARACTER_SET_MACINTOSH
        self.codec = "mac_roman" if is_macintosh else codes.CODEC_BY_LANGUAGE.get(language & 0x3FF, "cp1252")
        if flags & codes.FLAG_ENCRYPTED:
            raise UnsupportedSource(PASSWORD_NEEDED_MESSAGE)
        if self.is_before_word_97:
            self.table = self.data = main
            story_lengths = struct.unpack_from("<8i", main, codes.HEADER_STORY_LENGTHS_OLD)
        else:
            long_count_offset = codes.HEADER_SHORT_COUNT + 2 + 2 * read_u16(main, codes.HEADER_SHORT_COUNT)
            table_count_offset = long_count_offset + 2 + 4 * read_u16(main, long_count_offset)
            story_lengths = struct.unpack_from("<8i", main, long_count_offset + 14)
            self.table_count, self.table_list_offset = read_u16(main, table_count_offset), table_count_offset + 2
        story_starts = [0, *accumulate(max(0, length) for length in story_lengths)]
        self.story_ranges = dict(zip(codes.STORIES, zip(story_starts, story_starts[1:])))
        self.pieces, self.text = self.read_text(story_starts[-1])
        self.piece_starts = [piece.start for piece in self.pieces]
        self.character_formats = self.read_or_default(lambda: self.read_formats("characters"), [[], [], []])
        self.paragraph_formats = self.read_or_default(lambda: self.read_formats("paragraphs"), [[], [], []])
        self.section_ends = set(read_position_table(self.read_table("sections"), 12)[0][1:])
        self.note_by_position = {
            position: (kind, index) for kind in ("footnote", "endnote")
            for index, position in enumerate(read_position_table(self.read_table(kind + "s"), 2)[0][:-1])}
        self.note_positions = sorted(self.note_by_position)
        self.fonts = self.read_or_default(self.read_fonts, [])
        self.style_definitions = self.read_or_default(self.read_styles, {})
        self.numbering = self.read_or_default(self.read_lists, ListNumbering(None))
        self.shapes_by_id = self.read_or_default(self.read_shapes, {})
        self.picture_records = self.read_or_default(self.read_picture_records, [])

    def prepare_writer(self, folder, options, objects):
        """Set what writing needs; the reader of Rich Text Format calls this instead of __init__."""
        self.folder, self.options, self.objects = folder, options, objects
        self.warnings = []
        self.markdown_by_token = {}  # finished Markdown or HTML that the router puts in the place of its token
        self.notes = []  # (kind, index) in the order in which the text refers to them
        self.fields = []  # those that are open, the innermost last
        self.place = ""  # where the text that is read stands, see Paragraph.place
        # False in the text itself. Text beside it has no notes and no embedded files: HEADER_OR_FOOTER, or True
        # where only the words count, as in a comment.
        self.side_text = False
        self.format_cache = {}
        self.name_by_picture_hash, self.inline_pictures = {}, {}
        self.words_by_picture_name = {}  # of Windows drawings
        self.target_by_bookmark = {}
        self.embedded_file_blocks = []
        self.automatic_counts = None  # of the lists without a list table, see number_without_list_table
        self.cell_count = self.converted_object_count = self.open_box_count = 0
        self.picture_bytes = self.commented_text_length = 0

    def read_or_default(self, read, default):
        """The result of ``read``. Damage costs the part that is read, not the document."""
        try:
            return read()
        except (struct.error, IndexError, ValueError, KeyError, OverflowError, RecursionError):
            self.warnings.append(_DAMAGED_PARTS_WARNING)
            return default

    def locate_table(self, name):
        """Offset and length of a table of the file."""
        index, old_offset = codes.TABLES[name]
        if self.is_before_word_97:
            # Word 2 keeps its tables elsewhere.
            if old_offset is None or read_u16(self.main, codes.HEADER_VERSION) < codes.VERSION_WORD_6:
                return 0, 0
            return struct.unpack_from("<Ii", self.main, old_offset)
        if index >= self.table_count:
            return 0, 0
        return struct.unpack_from("<Ii", self.main, self.table_list_offset + 8 * index)

    def read_table(self, name):
        start, size = self.locate_table(name)
        return self.table[start:start + max(0, size)]

    # Text and formats ---------------------------------------------------------------------------------------

    def read_text(self, text_length):
        """([Piece], text) of all stories. Also keeps the modifiers that pieces refer to."""
        data, position, self.piece_modifiers = self.read_table("pieces"), 0, []
        while data[position:position + 1] == b"\1":
            size = read_u16(data, position + 1)
            self.piece_modifiers.append(data[position + 3:position + 3 + size])
            position += 3 + size
        if data[position:position + 1] == b"\2":
            table_size = read_u32(data, position + 1)
            positions, entries = read_position_table(data[position + 5:position + 5 + table_size], 8)
        else:  # the text stands in one piece
            positions = 0, text_length
            entries = [struct.pack("<HIH", 0, read_u32(self.main, codes.HEADER_TEXT_OFFSET), 0)]
        pieces, texts, remaining_length = [], [], len(self.main)
        for start, end, entry in zip(positions, positions[1:], entries):
            _, offset, modifier = struct.unpack("<HIH", entry)
            width = 1 if self.has_byte_text else 2
            if not self.is_before_word_97 and offset & 0x40000000:  # cp1252, and the offset is doubled
                offset, width = (offset & 0x3FFFFFFF) // 2, 1
            if start != (pieces[-1].end if pieces else 0) or end <= start:
                break  # damaged
            remaining_length -= end - start
            if remaining_length < 0:
                break  # made to unpack without end
            data = self.main[offset:offset + width * (end - start)]
            if width == 1:
                text = data.decode("latin-1" if self.is_before_word_97 else "cp1252", "replace")
            else:
                text = "".join(map(chr, struct.unpack(f"<{len(data) // 2}H", data[:len(data) // 2 * 2])))
            pieces.append(Piece(start, end, offset, width, modifier))
            texts.append(text.ljust(end - start, "\0"))
        if not pieces:
            raise UnsupportedSource(DAMAGED_MESSAGE)
        return pieces, "".join(texts)

    def read_formats(self, name):
        """(starts, ends, property bytes) of the runs in the 512-byte pages that a table points to."""
        data, number_size, runs = self.read_table(name), 2 if self.is_before_word_97 else 4, []
        page_count = max(0, (len(data) - 4) // (4 + number_size))
        number_format = f"<{page_count}{'H' if self.is_before_word_97 else 'I'}"
        page_numbers = struct.unpack_from(number_format, data, 4 * (page_count + 1)) if page_count else ()
        for page_number in dict.fromkeys(page_numbers):
            page_start = _FORMAT_PAGE_BYTES * (page_number & _PAGE_NUMBER_BITS)
            page = self.main[page_start:page_start + _FORMAT_PAGE_BYTES]
            if len(page) < _FORMAT_PAGE_BYTES or not 0 < page[-1] <= _MAX_RUNS_IN_FORMAT_PAGE:
                continue
            run_count = page[-1]
            offsets = struct.unpack_from(f"<{run_count + 1}I", page)
            entries_start = 4 * (run_count + 1)
            for index, (start, end) in enumerate(zip(offsets, offsets[1:])):
                # An entry points to the properties in the page, and these begin with their size.
                if name == "characters":
                    place = 2 * page[entries_start + index]
                    properties = page[place + 1:place + 1 + page[place]] if place else b""
                else:
                    place = 2 * page[entries_start + index * (7 if self.is_before_word_97 else 13)]
                    size, place = 2 * page[place] - 1, place + 1
                    if size < 0:
                        size, place = 2 * page[place], place + 1
                    properties = page[place:place + size]
                if start < end:
                    runs.append((start, end, properties))
        runs.sort(key=itemgetter(0))
        return [list(column) for column in zip(*runs)] or [[], [], []]

    def locate_character(self, position):
        """The piece of a character and its byte offset."""
        piece = self.pieces[max(0, bisect_right(self.piece_starts, position) - 1)]
        return piece, piece.offset + (position - piece.start) * piece.width

    def read_modifiers(self, data, depth=0):
        """(code, operand) of each property modifier."""
        if self.is_before_word_97:
            yield from self.read_old_modifiers(data)
            return
        position = 0
        while position + 2 <= len(data):
            code = read_u16(data, position)
            position += 2
            size = codes.OPERAND_SIZES[code >> 13]
            if size is None and code in {codes.MODIFIER_TABLE_CELLS_OLD, codes.MODIFIER_TABLE_CELLS}:
                size = int.from_bytes(data[position:position + 2], "little") - 1
                position += 2
            elif size is None:
                size = data[position] if position < len(data) else 0
                position += 1
                if code == codes.MODIFIER_TAB_STOPS and size == 255:  # too long for its size byte
                    deleted_size = 4 * int.from_bytes(data[position:position + 1])
                    added_count = int.from_bytes(data[position + 1 + deleted_size:position + 2 + deleted_size])
                    size = 2 + deleted_size + 3 * added_count
            operand = data[position:position + size]
            position += max(0, size)
            if code in codes.MODIFIERS_IN_DATA_STREAM and depth < 2:
                start = int.from_bytes(operand, "little")
                size = int.from_bytes(self.data[start:start + 2], "little")
                yield from self.read_modifiers(self.data[start + 2:start + 2 + size], depth + 1)
            else:
                yield code, operand

    @staticmethod
    def read_old_modifiers(data):
        """The same for Word 6 and 95, under the codes of Word 97."""
        position = 0
        while position < len(data):
            code = data[position]
            size, position = codes.OLD_OPERAND_SIZES.get(code, 1), position + 1
            if size == codes.SIZE_IN_FIRST_TWO_BYTES:
                size, position = int.from_bytes(data[position:position + 2], "little") - 1, position + 2
            elif size == codes.SIZE_IN_FIRST_BYTE:
                size, position = int.from_bytes(data[position:position + 1]), position + 1
            operand = data[position:position + max(0, size)]
            position += len(operand)
            if len(operand) < size:
                return
            if code == codes.OLD_MODIFIER_SYMBOL:
                operand = operand[:3] + b"\0"  # its character takes one byte, later two
            yield 0 if code == codes.PIECE_MODIFIER_OUTLINE else codes.NEW_CODE_BY_OLD_CODE.get(code, 0), operand

    def read_piece_modifiers(self, modifier):
        """The modifiers that a fast save put on a whole piece: a list of them, or a single one with its value."""
        if modifier & 1:
            index = modifier >> 1
            if index < len(self.piece_modifiers):
                yield from self.read_modifiers(self.piece_modifiers[index])
        elif modifier:
            old_code = modifier >> 1 & 0x7F
            is_list_level = old_code == codes.PIECE_MODIFIER_LIST_LEVEL
            code = codes.MODIFIER_LIST_LEVEL if is_list_level else codes.NEW_CODE_BY_OLD_CODE.get(old_code, 0)
            yield code, bytes([modifier >> 8])

    @staticmethod
    def apply_modifiers(modifiers, property_names, properties, inherited):
        """Set the properties that the modifiers name; a toggle may refer to the inherited value."""
        for code, operand in modifiers:
            if code == codes.MODIFIER_RESET_CHARACTERS:
                properties.clear()
            name = property_names.get(code)
            if name is None:
                continue
            value = operand if code in codes.MODIFIERS_WITH_BYTES else int.from_bytes(operand, "little")
            if code in codes.TOGGLE_MODIFIERS and value & codes.TOGGLE_FROM_STYLE:
                value = inherited.get(name, 0) ^ (value & 1)
            properties[name] = value
        return properties

    def resolve_style(self, index):
        """A style with everything that it inherits."""
        if index not in self.format_cache:
            chain, number = [], index
            while number in self.style_definitions and number not in chain and len(chain) < _MAX_STYLE_PARENTS:
                chain.append(number)
                number = self.style_definitions[number].parent
            style = _Style()
            for number in reversed(chain):
                definition = self.style_definitions[number]
                style.name = codes.STYLE_NAMES.get(definition.built_in_number) or definition.name.lower()
                if definition.built_in_number in codes.HEADING_STYLES:
                    style.paragraph["outline"] = definition.built_in_number - 1
                self.apply_modifiers(self.read_modifiers(definition.paragraph_modifiers),
                                     codes.PARAGRAPH_PROPERTIES, style.paragraph, {})
                self.apply_modifiers(self.read_modifiers(definition.character_modifiers),
                                     codes.CHARACTER_PROPERTIES, style.character, style.character)
            self.format_cache[index] = style
        return self.format_cache[index]

    def paragraph_format(self, mark_position):
        """(style number, properties) of the paragraph whose mark stands at this position."""
        piece, offset = self.locate_character(mark_position)
        starts, ends, formats = self.paragraph_formats
        index = bisect_right(starts, offset) - 1
        data = formats[index] if index >= 0 and offset < ends[index] else b""
        key = data, piece.modifier
        if key not in self.format_cache:
            style = int.from_bytes(data[:2], "little")
            properties = dict(self.resolve_style(style).paragraph)
            properties.pop("style", None)
            self.apply_modifiers(self.read_modifiers(data[2:]), codes.PARAGRAPH_PROPERTIES, properties, {})
            self.apply_modifiers(self.read_piece_modifiers(piece.modifier), codes.PARAGRAPH_PROPERTIES, properties, {})
            self.format_cache[key] = properties.get("style", style), properties
        return self.format_cache[key]

    def character_format(self, position, end, paragraph_style):
        """(where the run at this position ends, its formatting)"""
        piece, offset = self.locate_character(position)
        starts, ends, formats = self.character_formats
        index = bisect_right(starts, offset) - 1
        if index >= 0 and offset < ends[index]:
            data, end_offset = formats[index], ends[index]
        else:  # no format of its own up to the next run
            data = b""
            end_offset = starts[index + 1] if index + 1 < len(starts) else offset + (end - position) * piece.width
        key = paragraph_style, data, piece.modifier
        if key not in self.format_cache:
            self.format_cache[key] = self.combine_formatting(*key)
        character_count = -(-(end_offset - offset) // piece.width)  # rounded up
        return min(end, piece.end, position + max(1, character_count)), self.format_cache[key]

    def combine_formatting(self, paragraph_style, data, piece_modifier):
        """The formatting of a run from the style of its paragraph, its character style and its own modifiers."""
        inherited = self.resolve_style(paragraph_style).character
        direct = self.apply_modifiers(self.read_modifiers(data), codes.CHARACTER_PROPERTIES, {}, inherited)
        self.apply_modifiers(
            self.read_piece_modifiers(piece_modifier), codes.CHARACTER_PROPERTIES, direct, inherited)
        character_style = self.resolve_style(direct["style"]) if direct.get("style") else _Style()
        from_style = character_style.character
        formatting = {**inherited, **from_style, **direct}
        formatting["heavy"] = bool(formatting.get("bold"))
        # Bold and italic of the paragraph style are no emphasis.
        formatting["bold"] = bool(direct.get("bold", from_style.get("bold")))
        formatting["italic"] = bool(direct.get("italic", from_style.get("italic")))
        formatting["coded"] = bool(CODE_STYLE_PATTERN.fullmatch(character_style.name))
        return formatting

    def read_styles(self):
        """{style number: _StyleDefinition}"""
        data, definitions = self.read_table("styles"), {}
        if not data:
            return definitions
        position, count, fixed_size = 2 + read_u16(data, 0), read_u16(data, 2), read_u16(data, 4)
        for index in range(count):
            if position + 2 > len(data):
                break
            size = read_u16(data, position)
            entry, position = data[position + 2:position + 2 + size], position + 2 + size
            if len(entry) >= fixed_size and fixed_size:
                definitions[index] = self.parse_style(entry, fixed_size)
        return definitions

    def parse_style(self, entry, fixed_size):
        """One style: numbers of a fixed size, its name, and the modifiers for paragraphs and for characters."""
        built_in_number, kind_and_parent, modifier_list_count = (read_u16(entry, offset) for offset in (0, 2, 4))
        if self.is_before_word_97:
            position = fixed_size + 2 + entry[fixed_size]
            name = entry[fixed_size + 1:position - 1].decode(self.codec, "replace")
        else:
            position = fixed_size + 4 + 2 * read_u16(entry, fixed_size)
            name = entry[fixed_size + 2:position - 2].decode("utf-16-le", "replace")
        modifier_lists = []
        for _ in range(modifier_list_count & 15):
            position += position & 1
            size = int.from_bytes(entry[position:position + 2], "little")
            modifier_lists.append(entry[position + 2:position + 2 + size])
            position += 2 + size
        kind, paragraph_modifiers, character_modifiers = kind_and_parent & 15, b"", b""
        if kind == codes.STYLE_KIND_PARAGRAPH and modifier_lists:
            paragraph_modifiers = modifier_lists[0][2:]  # behind the number of the style
            character_modifiers = b"".join(modifier_lists[1:2])
        elif kind == codes.STYLE_KIND_CHARACTER:
            character_modifiers = b"".join(modifier_lists[:1])
        return _StyleDefinition(built_in_number & 0xFFF, name.split(",")[0], kind_and_parent >> 4, kind,
                                paragraph_modifiers, character_modifiers)

    def read_fonts(self):
        """[(name, character set)] of the fonts."""
        data, fonts, position = self.read_table("fonts"), [], 2 if self.is_before_word_97 else 4
        while position < len(data):
            entry = data[position + 1:position + 1 + data[position]]
            position += 1 + data[position]
            if self.is_before_word_97:
                name = entry[5:].split(b"\0")[0].decode("cp1252", "replace")
            else:
                name = entry[39:].decode("utf-16-le", "replace").split("\0")[0]
            fonts.append((name, entry[3] if len(entry) > 3 else 0))
        return fonts

    def read_lists(self):
        """Word's list tables as the numbering of docx_numbering."""
        numbering = ListNumbering(None)
        start, size = self.locate_table("lists")
        if not size:
            return numbering
        levels_by_list_id = self.read_list_definitions(start)
        start, size = self.locate_table("list overrides")
        if size:
            self.read_list_overrides(start, levels_by_list_id, numbering)
        return numbering

    def read_list_definitions(self, start):
        """{list id: {level number: ListLevel}}; the levels of all lists stand behind the list of the ids."""
        levels_by_list_id, count = {}, read_u16(self.table, start)
        position = start + 2 + 28 * count
        for index in range(count):
            entry = start + 2 + 28 * index
            levels = levels_by_list_id[read_u32(self.table, entry)] = {}
            has_one_level = self.table[entry + 26] & 1
            for level_number in range(1 if has_one_level else 9):
                levels[level_number], position = self.read_list_level(position)
        return levels_by_list_id

    def read_list_overrides(self, start, levels_by_list_id, numbering):
        """Add the lists that paragraphs refer to: each is a definition, maybe with changed levels or other starts."""
        table, count = self.table, read_u32(self.table, start)
        position = start + 4 + 16 * count
        for index in range(count):
            entry = start + 4 + 16 * index
            list_id = read_u32(table, entry)
            levels, starts = dict(levels_by_list_id.get(list_id, {})), {}
            position += 4
            for _ in range(table[entry + 12]):
                first_number, flags = struct.unpack_from("<iI", table, position)
                position += 8
                level_number, changes_start, changes_format = flags & 15, flags & 0x10, flags & 0x20
                if changes_format:
                    levels[level_number], position = self.read_list_level(position)
                    first_number = levels[level_number].start
                if changes_start:
                    starts[level_number] = first_number if 0 <= first_number < 0x8000 else 0
            numbering.lists_by_id[index + 1] = list_id, levels, starts

    def read_list_level(self, position):
        """(ListLevel, position behind it)"""
        table = self.table
        start, number_format, flags = struct.unpack_from("<iBB", table, position)
        character_size, paragraph_size, restart_level = table[position + 24:position + 27]
        text_start = position + 28 + character_size + paragraph_size
        text_end = text_start + 2 + 2 * read_u16(table, text_start)
        # A character below 9 stands for the number of that level: %1, %2 in WordprocessingML.
        text = "".join(f"%{ord(char) + 1}" if char < "\t" else char
                       for char in table[text_start + 2:text_end].decode("utf-16-le", "replace"))
        if number_format == _NO_LIST_LABEL:
            format_name = "none"
        elif number_format < len(LIST_NUMBER_FORMATS):
            format_name = LIST_NUMBER_FORMATS[number_format]
        else:
            format_name = str(number_format)
        has_own_restart, is_legal = flags & 8, bool(flags & 4)
        level = ListLevel(start if 0 <= start < 0x8000 else 0, format_name, text,
                          restart_level if has_own_restart else None, is_legal)
        return level, text_end

    # Drawings -----------------------------------------------------------------------------------------------

    def read_shapes(self):
        """{shape id: [(id, properties) of the shape or of each shape in the group]} for all drawings."""
        data, shapes_by_id, position = self.read_table("drawings"), {}, 0
        while position + 8 <= len(data):
            kind, size = struct.unpack_from("<HI", data, position + 2)
            if kind == codes.ART_DRAWING:
                for _, part_kind, start, end in read_art_records(data, position + 8, position + 8 + size):
                    if part_kind == codes.ART_SHAPE_GROUP:
                        for shapes in self.read_shape_group(data, start, end):
                            if shapes:
                                shapes_by_id[shapes[0][0]] = shapes
            position += 8 + size + 1  # a byte that says which story the next drawing belongs to
        return shapes_by_id

    def read_shape_group(self, data, position, end, depth=0):
        """The shapes of each member of a group: one for a shape, all that it holds for a group inside."""
        for _, kind, start, member_end in read_art_records(data, position, end):
            if kind == codes.ART_SHAPE:
                yield [self.parse_shape(data, start, member_end)]
            elif kind == codes.ART_SHAPE_GROUP and depth < _MAX_NESTED_SHAPE_GROUPS:
                members = self.read_shape_group(data, start, member_end, depth + 1)
                yield [shape for shapes in members for shape in shapes]

    @staticmethod
    def parse_shape(data, position, end):
        """(id, {property: number or bytes}) of a shape container."""
        shape_id, properties = 0, {}
        for property_count, kind, start, record_end in read_art_records(data, position, end):
            if kind == codes.ART_SHAPE_ID:
                shape_id = read_u32(data, start)
            elif kind in codes.ART_PROPERTY_RECORDS:
                data_start = start + 6 * property_count  # of the properties that are more than a number
                for index in range(min(property_count, (record_end - start) // 6)):
                    code, value = struct.unpack_from("<HI", data, start + 6 * index)
                    if code & codes.PROPERTY_HAS_DATA:
                        data_end = data_start + value
                        value = data[data_start:min(data_end, record_end)]
                        data_start = data_end
                    properties[code & codes.PROPERTY_NUMBER_BITS] = value
        return shape_id, properties

    def read_picture_records(self):
        """[(data, start, end)] of the pictures of floating shapes, which name them by their place in this list."""
        data, records = self.read_table("drawings"), []
        _, kind, start, end = next(read_art_records(data, 0, len(data)), (0, 0, 0, 0))  # the drawings follow it
        if kind != codes.ART_ALL_PICTURES:
            return records
        stores = [(store_start, store_end) for _, kind, store_start, store_end in read_art_records(data, start, end)
                  if kind == codes.ART_PICTURE_STORE]
        for store_start, store_end in stores:
            for _, kind, start, end in read_art_records(data, store_start, store_end):
                if kind != codes.ART_STORED_PICTURE:
                    records.append((data, start - 8, end))
                elif start + 36 <= end:
                    # The picture follows the entry and its name, or stands at an offset in the main stream.
                    offset, own_start = read_u32(data, start + 28), start + 36 + data[start + 33]
                    is_here = own_start + 8 < end
                    records.append((data, own_start, end) if is_here else (self.main, offset, len(self.main)))
        return records

    def extract_picture(self, data, position, end):
        """Save the picture of an OfficeArt record; its file name, or "" when nothing can be shown."""
        instance, kind, start, record_end = next(read_art_records(data, position, end), (0, 0, 0, 0))
        if not codes.ART_FIRST_PICTURE <= kind <= codes.ART_LAST_PICTURE:
            return ""
        start += 32 if instance & 1 else 16  # one or two checksums
        if kind not in codes.ART_METAFILES:
            return self.save_picture(data[start + 1:record_end])
        width, height, size, is_uncompressed = struct.unpack_from("<iiIB", data, start + 20)
        picture = data[start + 34:min(start + 34 + size, record_end)]
        if not is_uncompressed:
            try:
                picture = zlib.decompressobj().decompress(picture, MAX_UNZIPPED_BYTES)
            except zlib.error:
                return ""
        if kind == codes.ART_WMF and 0 < width < _MAX_PICTURE_EMU and 0 < height < _MAX_PICTURE_EMU:
            picture = with_wmf_size_header(picture, width // _EMU_PER_TWIP, height // _EMU_PER_TWIP)
        return self.save_picture(picture)

    def save_picture(self, picture):
        """Write a picture into the folder and return its name, or "" when it cannot be shown."""
        if not picture:
            return ""
        key = sha256(picture).digest()
        if key not in self.name_by_picture_hash:
            signatures = (b"\x89PNG", ".png"), (b"\xff\xd8\xff", ".jpg"), (b"GIF8", ".gif")
            suffix = next((suffix for signature, suffix in signatures if picture.startswith(signature)), None)
            words = ""
            if suffix is None:
                words = read_drawing(picture, self.options)[1]
                picture, suffix = convert_to_png(picture), ".png"
                if picture is None:
                    return ""
                self.warnings.append("Pictures that browsers cannot show (EMF, WMF, TIFF) were redrawn as PNG.")
                progress.report(len(self.name_by_picture_hash) + 1, len(self.name_by_picture_hash) + 2)
            name = f"image{len(self.name_by_picture_hash) + 1}{suffix}"
            self.name_by_picture_hash[key], self.words_by_picture_name[name] = name, words
            (self.folder / name).write_bytes(picture)
        return self.name_by_picture_hash[key]

    def image(self, name, properties):
        """An <img> with the alternative text of its shape; without one, _MISSING_ALT waits for a caption."""
        alt = _single_spaced(_shape_string(properties, codes.SHAPE_DESCRIPTION))
        if not name:
            self.warnings.append("Some pictures are missing, linked, or in a format that cannot be shown.")
            if not alt:  # the name or path of the file it was made from
                alt = re.split(r"[\\/]", _shape_string(properties, codes.SHAPE_PICTURE_NAME))[-1]
            return escape(f"[Picture not included{': ' + alt if alt else ''}]")
        # One picture can stand in the text any number of times.
        self.picture_bytes += (self.folder / name).stat().st_size
        if self.picture_bytes > min(self.options.max_uncompressed_bytes, self.options.max_output_bytes // 2):
            self.warnings.append("Pictures were left out where the Markdown would have become too large.")
            return "[Picture not included]"
        words = self.words_by_picture_name[name]
        if words:
            alt = f"{alt}: {words}" if meaningful_alt_text(alt) else words
        alt_attribute = f'alt="{escape(alt)}"' if meaningful_alt_text(alt) else _MISSING_ALT
        return f'<img src="{name}" {alt_attribute}>'

    def embedded_object_image(self, number, paragraph, formatting):
        """What stands for an embedded object in Word 6 and 95, where the object's folder holds the picture."""
        if self.embed(paragraph, formatting, number):
            return ""
        return self.image(self.save_picture(self.objects.preview(number)), {})

    def inline_image(self, offset):
        """The picture that a character stands for."""
        if offset not in self.inline_pictures:
            self.inline_pictures[offset] = self.read_inline_picture(offset)
        name, properties = self.inline_pictures[offset]
        return "" if name is None else self.image(name, properties)

    def read_inline_picture(self, offset):
        """Name and shape properties of a picture in the Data stream; the name is None where there is no picture."""
        size, header_size, mapping_mode = struct.unpack_from("<iHH", self.data, offset)
        position, end = offset + header_size, min(offset + size, len(self.data))
        if mapping_mode == 8:  # before Word 97: a bare WMF
            width, height = struct.unpack_from("<HH", self.data, offset + 28)
            return self.save_picture(with_wmf_size_header(self.data[position:end], width, height)), {}
        if mapping_mode == 0x66:  # the name of a linked file comes first
            position += 1 + self.data[position]
        properties, name = {}, ""
        for _, kind, start, record_end in read_art_records(self.data, position, end):
            if kind == codes.ART_SHAPE:
                _, properties = self.parse_shape(self.data, start, record_end)
            elif not name:
                has_entry = kind == codes.ART_STORED_PICTURE and start + 36 <= record_end
                picture_start = start + 36 + self.data[start + 33] if has_entry else start - 8
                name = self.extract_picture(self.data, picture_start, record_end)
        return name if name or codes.SHAPE_PICTURE in properties else None, properties

    # Stories: ranges of the text --------------------------------------------------------------------------------

    def find_paragraph_end(self, position, end):
        for match in _TEXT_BREAK_PATTERN.finditer(self.text, position, end):
            # A page break inside a paragraph has the same character as the end of a section.
            if match[0] != codes.CHAR_PAGE_BREAK or match.end() in self.section_ends:
                return match.end()
        return end

    def read_story(self, start, end):
        """The blocks of a range: paragraphs, and tables of cells that hold blocks."""
        position, end = max(0, start), min(end, len(self.text))
        # A text box in a field has fields of its own.
        outer_fields, self.fields, outer_place = self.fields, [], self.place
        field_marks, unfinished = self.find_field_marks(position, end), None
        tables = [Table()]  # the first is the page itself, then tables in tables
        while position < end:
            paragraph_start, position = position, self.find_paragraph_end(position, end)
            style, properties = self.paragraph_format(position - 1)
            depth = min(max(1, properties.get("depth", 1)), _MAX_NESTED_TABLES) if properties.get("table") else 0
            self.change_table_depth(tables, depth)
            table, mark = tables[-1], self.text[position - 1]
            self.place = "cell" if depth else outer_place
            if properties.get("row end") and depth:
                self.count_cells(len(table.cells))
                table.rows.append((properties, table.cells))
                table.cells, table.blocks, unfinished = [], [], None
                continue
            paragraph = unfinished or Paragraph(place=self.place, text_range=(paragraph_start, position))
            paragraph.style, paragraph.style_name = style, self.resolve_style(style).name
            paragraph.properties, paragraph.text_range = properties, (paragraph.text_range[0], position)
            self.read_runs(paragraph, paragraph_start, position - (mark in "\r\x07\x0c"), field_marks)
            ends_cell = depth and (mark == codes.CHAR_CELL_END if depth == 1 else properties.get("cell end"))
            if mark == codes.CHAR_PARAGRAPH_END and not ends_cell and self.runs_on(paragraph, position):
                unfinished = paragraph
                continue
            unfinished = None
            self.set_list_label(paragraph)
            table.blocks.append(paragraph)
            if ends_cell:
                table.cells.append(table.blocks)
                table.blocks = []
        if unfinished is not None:
            tables[-1].blocks.append(unfinished)
        self.change_table_depth(tables, 0)
        self.fields, self.place = outer_fields, outer_place
        return tables[0].blocks

    def change_table_depth(self, tables, depth):
        """Close the tables that are deeper, or open new ones inside each other."""
        while len(tables) > depth + 1:
            table = self.close_table(tables.pop())
            tables[-1].blocks.append(table)
        while len(tables) < depth + 1:
            tables.append(Table())

    def runs_on(self, paragraph, end):
        """Whether the next paragraph goes on with this one: its mark does not show, or it is a drop cap."""
        _, mark_formatting = self.character_format(end - 1, end, paragraph.style)
        is_mark_hidden = mark_formatting.get("hidden") and not self.options.include_hidden
        is_drop_cap = paragraph.properties.get("drop cap", 0) & 7 and 0 < len(paragraph.text.strip()) < 4
        return mark_formatting.get("deleted") or is_mark_hidden or is_drop_cap

    def count_cells(self, count):
        self.cell_count += count
        if self.cell_count > self.options.max_cells:
            raise UnsupportedSource(
                f"This file has more than {self.options.max_cells:,} table cells. Split it into smaller files.")

    @staticmethod
    def close_table(table):
        if table.blocks or table.cells:  # the file ends inside a row
            table.rows.append(({}, table.cells + ([table.blocks] if table.blocks else [])))
        return table

    def find_field_marks(self, start, end):
        """{position of a mark: (kind, has a result)}; marks without a partner are left out."""
        marks, open_fields = {}, []  # of each open field: where it begins, then where its separators stand
        for match in _FIELD_MARK_PATTERN.finditer(self.text, start, end):
            if match[0] == codes.CHAR_FIELD_BEGIN:
                open_fields.append([match.start()])
            elif open_fields and match[0] == codes.CHAR_FIELD_SEPARATOR:
                open_fields[-1].append(match.start())
            elif open_fields:
                begin, *separators = open_fields.pop()
                if len(open_fields) >= MAX_NESTED_FIELDS:
                    continue
                marks[begin], marks[match.start()] = ("begin", bool(separators)), ("end", bool(separators))
                if separators:
                    marks[separators[0]] = "separator", True
        return marks

    def set_list_label(self, paragraph):
        """Set the list label that Word shows before a paragraph."""
        list_number, level = paragraph.properties.get("list", 0), min(paragraph.properties.get("level", 0), 8)
        list_number = list_number - 0x10000 if list_number > 0x7FFF else list_number
        counts_before, self.automatic_counts = self.automatic_counts, None
        contents = re.fullmatch(r"toc ([1-9])|table of figures", paragraph.style_name)
        if contents and paragraph.text.strip():
            paragraph.list_item = _LIST_BULLET, "", int(contents[1] or 1) - 1, _LIST_CONTENTS
        elif list_number not in {0, -2047} and (label := self.numbering.next_label(abs(list_number), level)):
            # "List Bullet 2" is its own one-level list; the depth is in the style name.
            depth = re.fullmatch(r"list (?:bullet|number) ([2-5])", paragraph.style_name)
            paragraph.list_item = *label, int(depth[1]) - 1 if depth and not level else level, abs(list_number)
        elif kind := paragraph.properties.get("auto level"):
            self.number_without_list_table(paragraph, kind, counts_before)

    def number_without_list_table(self, paragraph, kind, counts_before):
        """The bullets and numbers of Word 6: every paragraph has its own format, the count runs on from its neighbours.

        ``counts_before`` is {level: (format, count, label)} of the paragraph before, or None.
        """
        data = paragraph.properties.get("auto number", b"")
        if kind == 12 or len(data) < 20:  # a paragraph that is passed over
            self.automatic_counts = counts_before
            return
        number_format, prefix_length, suffix_length, flags = data[:4]
        text = data[20:52].decode(self.codec, "replace")
        prefix, suffix = text[:prefix_length], text[prefix_length:prefix_length + suffix_length]
        level = kind - 1 if kind < 10 else 0
        if kind == 11 or number_format >= len(LIST_NUMBER_FORMATS) - 1:
            paragraph.list_item = _LIST_BULLET, "", 0, _LIST_AUTOMATIC
            return
        counts = {key: value for key, value in (counts_before or {}).items() if key <= level}
        last_format, last_count, _ = counts.get(level, (None, 0, ""))
        count = last_count + 1 if last_format == number_format else read_u16(data, 10)
        label = prefix + format_list_number(count, LIST_NUMBER_FORMATS[number_format])
        if flags & 4 and level:  # the label of the level above comes first
            _, _, upper_label = counts.get(level - 1, (0, 0, ""))
            label = upper_label + label
        self.automatic_counts = {**counts, level: (number_format, count, label)}
        paragraph.list_item = "ordered", label + suffix, level, _LIST_AUTOMATIC

    # Runs: text of one paragraph ----------------------------------------------------------------------------------

    def read_runs(self, paragraph, start, end, field_marks):
        """Add the text, pictures, notes and fields of a range to the paragraph."""
        position = start
        while position < end:
            run_end, formatting = self.character_format(position, end, paragraph.style)
            next_note = bisect_right(self.note_positions, position)
            if next_note < len(self.note_positions):  # a note mark is a run of its own
                run_end = min(run_end, self.note_positions[next_note])
            is_deleted = formatting.get("deleted")
            is_left_out = is_deleted or formatting.get("hidden") and not self.options.include_hidden
            text = self.text[position:run_end]
            if is_left_out and text.strip("\r\x07 \x13\x14\x15") and not self.side_text:
                self.warnings.append(DELETIONS_WARNING if is_deleted else HIDDEN_TEXT_WARNING)
            if not is_left_out and position in self.note_by_position:
                reference = self.add_note_reference(*self.note_by_position[position])
                self.add_text(paragraph, {**formatting, "script": 0}, "", reference)
            if formatting.get("symbol") and not is_left_out:
                self.add_symbols(paragraph, formatting, text)
            else:
                self.read_run(paragraph, formatting, text, position, field_marks, is_left_out)
            position = run_end

    def add_symbols(self, paragraph, formatting, text):
        """Add a run that shows one symbol of another font in the place of each character."""
        font, code = struct.unpack("<HH", formatting["symbol"][:4].ljust(4, b"\0"))
        symbols = "".join(symbol_character(self.font(font)[0], code) for char in text if char not in "\r\x07")
        self.add_text(paragraph, formatting, symbols, is_unicode=True)

    def read_run(self, paragraph, formatting, text, start, field_marks, is_left_out):
        """Add the text of a run, and what its control characters stand for. Field marks count in hidden text too."""
        text_start = 0
        for match in self.control_characters.finditer(text):
            if not is_left_out:
                self.add_text(paragraph, formatting, text[text_start:match.start()])
            text_start, position = match.end(), start + match.start()
            if position in field_marks:
                self.handle_field_mark(paragraph, formatting, *field_marks[position], is_left_out)
            elif not is_left_out:
                self.handle_control_character(paragraph, formatting, match[0], position)
        if not is_left_out:
            self.add_text(paragraph, formatting, text[text_start:])

    def handle_control_character(self, paragraph, formatting, char, position):
        location, is_special = formatting.get("location"), formatting.get("special")
        if char in codes.LINE_BREAKS:
            self.add_text(paragraph, formatting, "\n", "<br>")
        elif char == codes.CHAR_NONBREAKING_HYPHEN:
            self.add_text(paragraph, formatting, "\u2011")
        elif char == codes.CHAR_PICTURE and formatting.get("data") and self.fields:
            self.fields[-1].form_data = location
        elif char == codes.CHAR_PICTURE and location is not None and is_special:
            is_object = formatting.get("object")
            if not self.side_text or self.side_text == HEADER_OR_FOOTER and not is_object:
                if self.is_before_word_97 and is_object:
                    image = self.read_or_default(
                        lambda: self.embedded_object_image(location, paragraph, formatting), "")
                else:
                    image = self.read_or_default(lambda: self.inline_image(location), "")
                self.add_text(paragraph, formatting, "", image)
        elif char == codes.CHAR_DRAWING and is_special:
            self.add_floating_shapes(paragraph, formatting, position)

    def font(self, index):
        """(name, character set)"""
        return self.fonts[index] if index < len(self.fonts) else ("", 0)

    def to_unicode(self, text, font_name, charset):
        """Text of a run in Unicode: old files have bytes in it, symbol fonts their own characters."""
        has_symbols = charset == codes.CHARSET_SYMBOLS
        if self.has_byte_text and has_symbols:
            text = "".join(symbol_character(font_name, ord(char)) for char in text)
        elif self.has_byte_text:
            codec = WINDOWS_CHARSETS.get(charset, self.codec)
            text = text.encode("latin-1", "replace").decode(codec, "replace")
        elif has_symbols:
            text = re.sub("[!-\xff]", lambda match: symbol_character(font_name, ord(match[0])), text)
        if _SURROGATE_OR_PRIVATE_PATTERN.search(text):
            text = text.encode("utf-16-le", "surrogatepass").decode("utf-16-le", "replace")
            text = text.replace("\ufffe", "").replace("\uffff", "")
            # Word takes these private characters for symbols in any font.
            fonts = (font_name,) if font_name.startswith("WP ") else (font_name, "Symbol")
            text = re.sub("[\uf000-\uf0ff]", lambda match: next(
                filter(None, (symbol_character(font, ord(match[0])) for font in fonts)), match[0]), text)
        return text

    def add_text(self, paragraph, formatting, text, html=None, is_unicode=False):
        """Add text to the paragraph, or to the code of the field it stands in.

        ``html`` is what stands in the page when that is not simply the text. Text that ``is_unicode`` needs no
        conversion from the characters of its font.
        """
        if not text and not html:
            return
        link, is_page_number = "", False
        for entry in reversed(self.fields):
            if not entry.in_result:
                entry.code += text
                entry.code_formatting = formatting
                return
            if entry.hides_result:
                return
            entry.shown = True
            link, is_page_number = link or entry.link, is_page_number or entry.kind in _PAGE_FIELDS
        has_symbols = text[0] >= "\uf000" if text else False
        font_index = formatting.get("other font" if has_symbols else "font", formatting.get("font", 0))
        font_name, charset = self.font(font_index)
        if html is None and not is_unicode:
            text = self.to_unicode(text, font_name, charset)
        if html and html.startswith("<img"):
            formatting = {**formatting, "bold": 0, "italic": 0, "script": 0, "strike": 0}
        paragraph.spans.append(Span(
            link=link, strong=formatting["bold"], em=formatting["italic"],
            script={1: "sup", 2: "sub"}.get(formatting.get("script"), ""), strike=bool(formatting.get("strike")),
            code=formatting["coded"], font=_PAGE_NUMBER_FONT if is_page_number else font_name.lower(),
            shown_bold=formatting["heavy"], html=escape(text, quote=False) if html is None else html, text=text))

    def add_floating_shapes(self, paragraph, formatting, position):
        """What floats at this place: pictures in the text, text boxes after the paragraph."""
        shape_id_by_position, box_range_by_shape = self.floating
        for shape_id, properties in self.shapes_by_id.get(shape_id_by_position.get(position), ()):
            has_text_box = shape_id in box_range_by_shape
            if has_text_box:
                paragraph.blocks_after += self.read_box(box_range_by_shape.pop(shape_id))
            has_wordart = isinstance(properties.get(codes.SHAPE_WORDART_TEXT), bytes)
            if has_wordart:
                wordart = _single_spaced(_shape_string(properties, codes.SHAPE_WORDART_TEXT))
                self.add_text(paragraph, formatting, wordart)
            picture_number = properties.get(codes.SHAPE_PICTURE, 0)
            if 0 < picture_number <= len(self.picture_records):
                if self.side_text in {False, HEADER_OR_FOOTER}:
                    image = self.read_or_default(lambda: self.image(
                        self.extract_picture(*self.picture_records[picture_number - 1]), properties), "")
                    self.add_text(paragraph, formatting, "", image)
            elif not has_wordart and not has_text_box:
                self.add_text(paragraph, formatting, self.drawing_description(properties), is_unicode=True)

    @staticmethod
    def drawing_description(properties):
        """The alternative text of a drawing of which nothing else can be shown, such as an arrow."""
        alt = _single_spaced(_shape_string(properties, codes.SHAPE_DESCRIPTION))
        return f"[Drawing not included: {description_without_path(alt)}]" if meaningful_alt_text(alt) else ""

    def read_box(self, text_range):
        """The blocks of a text box, which stands outside the line it is anchored in."""
        if self.open_box_count >= _MAX_NESTED_BOXES:
            return []
        outer_place, self.place, self.open_box_count = self.place, self.place or "box", self.open_box_count + 1
        blocks = self.read_story(*text_range)
        self.place, self.open_box_count = outer_place, self.open_box_count - 1
        return blocks

    # Fields and embedded files ------------------------------------------------------------------------------------

    def handle_field_mark(self, paragraph, formatting, kind, has_result, is_left_out):
        """Begin a field, go on to its result, or end it."""
        if kind == "begin":
            self.fields.append(Field(has_result))
        elif self.fields and kind == "separator":
            self.begin_field_result(paragraph, formatting, self.fields[-1], is_left_out)
        elif self.fields:
            entry = self.fields.pop()
            if not is_left_out and not entry.shown:
                self.add_field_without_result(paragraph, formatting, entry)

    def begin_field_result(self, paragraph, formatting, entry, is_left_out):
        """Find out what the field is, now that its code is complete."""
        entry.in_result, entry.kind = True, _field_kind(entry.code)
        entry.link, entry.hides_result = self.link(entry.code), entry.kind in _HIDDEN_RESULT_FIELDS
        paragraph.has_sequence_field = paragraph.has_sequence_field or entry.kind == "SEQ"
        if entry.kind != "EMBED" or is_left_out or self.side_text:
            return
        entry.object_program = (entry.code.split() + [""])[1]
        location = formatting.get("location")
        if location is not None and "chart" not in entry.object_program.lower():
            entry.hides_result = self.read_or_default(lambda: self.embed(paragraph, formatting, location), False)
        is_picture = embedded_files.PICTURE_PROGRAM_PATTERN.search(entry.object_program)
        if not entry.hides_result and not entry.shown and not is_picture:
            self.warnings.append(embedded_files.NOT_CONVERTED_WARNING)

    def add_field_without_result(self, paragraph, formatting, entry):
        """What stands for a field that has nothing to show in the file."""
        kind = _field_kind(entry.code)
        if entry.object_program and not entry.hides_result:
            self.add_text(paragraph, formatting, f"[Embedded object: {entry.object_program}]")
        elif kind in {"FORMCHECKBOX", "FORMDROPDOWN"} and entry.form_data is not None:
            self.add_text(paragraph, formatting, self.read_or_default(lambda: self.form_value(entry.form_data), ""))
        elif kind in {"MACROBUTTON", "GOTOBUTTON"}:  # the name of the macro or place, then the label
            _, _, label = (entry.code.split(None, 2) + ["", "", ""])[:3]
            self.add_text(paragraph, entry.code_formatting or formatting, label.strip())
        elif kind == "SYMBOL":
            words = [quoted or word for quoted, word in FIELD_ARGUMENT_PATTERN.findall(entry.code)]
            font = words[words.index("\\f") + 1] if "\\f" in words[:-1] else ""
            if len(words) > 1 and words[1].isdigit() and int(words[1]) < 0x10000:
                self.add_text(paragraph, formatting, symbol_character(font, int(words[1])), is_unicode=True)
        elif kind in GENERATED_FIELDS:
            self.add_text(paragraph, formatting, generated_field_text(entry.code), is_unicode=True)

    def link(self, code):
        """The target of a HYPERLINK field, unless a click on it would run something."""
        target = _link_target(code)
        if url_scheme(target) in {"", "http", "https", "mailto"}:
            return target
        self.warnings.append("Unsupported link scheme removed.")
        return ""

    def form_value(self, offset):
        """What a check box or a drop-down list shows; its description stands in the Data stream."""
        data = self.data

        def skip_string(position):
            """The position behind a string, which has its length in front and a NUL at its end."""
            return position + 4 + 2 * read_u16(data, position)
        position = offset + read_u16(data, offset + 4)
        bits = read_u16(data, position + 4)
        is_check_box, state = bits & 3 == 1, bits >> 2 & 31
        position = skip_string(position + 10)  # its name
        if state == 25:  # never changed: the default counts
            state = read_u16(data, position)
        if is_check_box:
            return "\u2611" if state else "\u2610"
        position += 2
        for _ in range(5):  # formats and help texts
            position = skip_string(position)
        entries, entry_count = read_string_table(data[position:position + 0x10000]), read_u16(data, position + 2)
        return entries[state][0] if state < min(len(entries), entry_count) else ""

    def embed(self, paragraph, formatting, number):
        """Convert an embedded file; True when its Markdown takes the place of the preview picture."""
        # A file inside a file may hold fewer of them: 50 in each of 50 in each of 50 would never end.
        if self.converted_object_count >= _MAX_OBJECTS // 10 ** embedded_files.nesting_depth:
            return False
        found = self.objects.file(number)
        if found is None:
            return False
        self.converted_object_count += 1
        progress.report(self.converted_object_count, self.converted_object_count + 1)
        name, data, is_icon = found
        suffix = name[name.rfind("."):].lower()
        markdown, warnings = convert_embedded_file(data, name, self.options)
        self.warnings += warnings
        description = _DESCRIPTION_BY_SUFFIX.get(suffix, "file")
        if name == "object" + suffix:
            name = f"{description} {self.converted_object_count}"
        if not markdown:
            if is_icon:
                self.add_text(paragraph, formatting, f"[Embedded file: {name}]")
            return False
        token = new_placeholder_block()
        self.markdown_by_token[token] = markdown
        if is_icon or self.place:
            self.embedded_file_blocks.append(f"<h3>{escape(name)}</h3><div>{token}</div>")
            self.add_text(paragraph, formatting, f"[Embedded file: {name}]")
        else:
            paragraph.blocks_after.append(f"<p><em>Embedded {description}:</em></p><div>{token}</div>")
        return True

    def add_note_reference(self, kind, index):
        """Put a note on the list at the end; returns the token of a reference like those in a .docx file."""
        if self.side_text or (kind, index) in self.notes:
            return ""
        self.notes.append((kind, index))
        token, note_id = new_placeholder_block(), f"{kind}-{index + 1}"
        self.markdown_by_token[token] = (
            f'<sup><a href="#{note_id}" id="{kind}-ref-{index + 1}">[{len(self.notes)}]</a></sup>')
        return token

    def paragraph_html(self, paragraph):
        spans = paragraph.spans
        if any(span.link.startswith("#") for span in spans):
            spans = [span._replace(link=self.target_by_bookmark.get(span.link[1:], ""))
                     if span.link.startswith("#") else span for span in spans]
        return _spans_to_html(spans).replace(_MISSING_ALT, _DEFAULT_ALT)

    # What needs the whole text ------------------------------------------------------------------------------------

    def resolve_links(self, blocks):
        """Point links inside the document at headings, or at an anchor put before their paragraph."""
        paragraphs = list(all_paragraphs(blocks))
        linked_names = {span.link[1:] for paragraph in paragraphs for span in paragraph.spans
                        if span.link.startswith("#")}
        if not linked_names:
            return
        slugs = self.heading_slugs(paragraphs)
        paragraphs.sort(key=lambda paragraph: paragraph.text_range)
        starts = [paragraph.text_range[0] for paragraph in paragraphs]
        for name, position in self.bookmarks():
            index = bisect_right(starts, position) - 1
            if name not in linked_names or index < 0 or position >= paragraphs[index].text_range[1]:
                continue
            paragraph = paragraphs[index]
            slug, has_text = slugs.get(id(paragraph)), paragraph.text.strip()
            if not slug and has_text:
                paragraph.anchors.append(name)
            self.target_by_bookmark[name] = "#" + (slug or name) if slug or has_text else ""

    def heading_slugs(self, paragraphs):
        """{id of a heading: the anchor that Markdown viewers give it}"""
        slugs, count_by_slug = {}, {}
        for paragraph in paragraphs:
            if self.heading(paragraph):
                title = self.label(paragraph) + _single_spaced(paragraph.text)
                slug = re.sub(r"[^\w\- ]", "", title.lower()).replace(" ", "-")
                count = count_by_slug[slug] = count_by_slug.get(slug, -1) + 1
                slugs[id(paragraph)] = f"{slug}-{count}" if count else slug
        return slugs

    def bookmarks(self):
        """[(name, position)] of the bookmarks."""
        names = read_string_table(self.read_table("bookmark names"), self.is_before_word_97)
        positions, _ = read_position_table(self.read_table("bookmark starts"), 4)
        return [(name, position) for (name, _), position in zip(names, positions)]

    def mark_code(self, blocks):
        """Recognize code by style or by font, under the rules of docx_structure._mark_code."""
        paragraphs = [paragraph for paragraph in all_paragraphs(blocks) if paragraph.text.strip()]
        monospaced = {id(paragraph) for paragraph in paragraphs
                      if all(span.font in CODE_FONTS for span in paragraph.spans if span.text.strip())}
        font_means_code = 2 * len(monospaced) <= len(paragraphs)  # a document typed in Courier is not all code
        for group in self.group_possible_code(blocks, monospaced if font_means_code else set()):
            # Courier and pasted web text are also used for prose.
            is_doubtful = any(
                "preformatted" in block.style_name or any(span.font in COURIER_FONTS for span in block.spans)
                for block in group)
            lines = [line for block in group for line in block.text.split("\n")]
            if not is_doubtful or max(map(len, lines)) <= 120 and any(map(CODE_LINE_PATTERN.search, lines)):
                for block in group:
                    block.style_name = _CODE_STYLE_NAME
        for paragraph in paragraphs:
            has_code_words = font_means_code and id(paragraph) not in monospaced
            paragraph.spans = [
                span._replace(code=True, strong=False, em=False, script="", strike=False)
                if span.text.strip() and (
                    span.code or has_code_words and span.font in CODE_FONTS and len(span.text) <= 120)
                else span._replace(code=False) for span in paragraph.spans]

    @staticmethod
    def group_possible_code(blocks, monospaced):
        """Lists of neighbouring paragraphs that may be code; those with a style for code are marked at once."""
        groups = [[]]
        for block in blocks:
            if not isinstance(block, Paragraph) or block.list_item or not block.text.strip() or \
                    block.style_name.startswith(("heading", "title", "toc")):
                groups.append([])
            elif CODE_STYLE_PATTERN.fullmatch(block.style_name) and "preformatted" not in block.style_name:
                block.style_name = _CODE_STYLE_NAME
            elif "preformatted" in block.style_name or id(block) in monospaced:
                groups[-1].append(block)
            else:
                groups.append([])
        return groups

    @staticmethod
    def add_captions(blocks):
        """Describe each picture without an alternative text with the caption near it."""
        for index, block in enumerate(blocks):
            if not isinstance(block, Paragraph) or not any(_MISSING_ALT in span.html for span in block.spans):
                continue
            blocks_after = blocks[index + 1:index + _CAPTION_SEARCH_BLOCKS]
            blocks_before = blocks[max(0, index - _CAPTION_SEARCH_BLOCKS):index][::-1]
            candidates = [block]
            for side in (blocks_after, blocks_before):  # the two nearest paragraphs with text, not past a table
                near = takewhile(lambda other: isinstance(other, Paragraph), side)
                candidates += [other for other in near if other.text.strip()][:2]
            for other in candidates:
                text = _single_spaced(other.text)
                is_caption = "caption" in other.style_name or other.has_sequence_field or CAPTION_PATTERN.match(text)
                if text and is_caption:
                    alt = f'alt="{escape(text[:250])}"'
                    block.spans = [span._replace(html=span.html.replace(_MISSING_ALT, alt)) for span in block.spans]
                    break

    @staticmethod
    def label(paragraph):
        """The list label as text in front of the paragraph."""
        if not paragraph.list_item:
            return ""
        kind, label, _, list_id = paragraph.list_item
        return label + " " if label and kind != "bullet" and list_id != _LIST_CONTENTS else ""

    def anchor_tags(self, paragraph):
        """The tokens of the anchors that links in the text jump to."""
        tokens = {new_placeholder_block(): f'<a id="{escape(name)}"></a>' for name in paragraph.anchors}
        self.markdown_by_token.update(tokens)
        return "".join(tokens)

    # HTML ---------------------------------------------------------------------------------------------------------

    def write_blocks(self, blocks, in_cell=False):
        """HTML of each block."""
        output, position = [], 0
        self.add_captions(blocks)
        while position < len(blocks):
            block = blocks[position]
            if not isinstance(block, Paragraph):  # finished HTML or a table
                output.append(block if isinstance(block, str) else self.write_table(block, in_cell))
                position += 1
            elif block.style_name == _CODE_STYLE_NAME and not in_cell:
                lines = list(takewhile(lambda other: isinstance(other, Paragraph)
                                       and other.style_name == _CODE_STYLE_NAME, blocks[position:]))
                code = "\n".join(line.text for line in lines)
                output.append(f"<pre>{escape(code)}</pre>")
                output += [html for line in lines for html in self.write_blocks(line.blocks_after)]
                position += len(lines)
            elif block.list_item and not in_cell and not self.heading(block):
                list_html, blocks_after, position = self.write_list(blocks, position)
                output.append(list_html)
                output += self.write_blocks(blocks_after, in_cell)
            else:
                output.append(self.write_paragraph(block, in_cell))
                output += self.write_blocks(block.blocks_after, in_cell)
                position += 1
        return [html for html in output if html]

    def write_list(self, blocks, position):
        """(HTML of the list that begins at this position, blocks that stand after it, position behind it)"""
        items, blocks_after = [], []
        while position < len(blocks) and not blocks_after:
            paragraph = blocks[position]
            if not isinstance(paragraph, Paragraph) or not paragraph.list_item:
                break
            if self.heading(paragraph):
                blocks_after = paragraph.blocks_after  # they stand before the heading, and again behind it
                break
            kind, label, level, list_id = paragraph.list_item
            is_contents = list_id == _LIST_CONTENTS
            content = self.contents_entry(paragraph) if is_contents else self.paragraph_html(paragraph)
            text = self.anchor_tags(paragraph) + content
            if _has_content(text) or kind != "bullet":
                items.append((kind, label, level, list_id, text))
            position += 1
            blocks_after = paragraph.blocks_after
        return list_to_html(items), blocks_after, position

    def write_paragraph(self, paragraph, in_cell):
        text, level = self.paragraph_html(paragraph), self.heading(paragraph)
        label = self.label(paragraph)
        is_numbered_section = level and SECTION_NAME_PATTERN.fullmatch(label.strip())  # "Chapter 1" without a title
        if not _has_content(text) and not is_numbered_section:
            return ""
        text, label = self.anchor_tags(paragraph) + text, escape(label)
        if level:
            return f"<h{level}>{label}{_STRONG_TAG_PATTERN.sub('', text)}</h{level}>"
        if paragraph.list_item and paragraph.list_item[0] == "bullet":
            label = "• "
        check_box = re.match("[\u2610\u2611](?=.*\\w)", text, re.S)
        if check_box and not in_cell and not label:  # a task, as the .docx path writes it
            token = new_placeholder_block()
            self.markdown_by_token[token] = "- [x]" if check_box[0] == "\u2611" else "- [ ]"
            text = token + " " + text[1:].lstrip()
        if not in_cell and paragraph.style_name in {"quote", "intense quote"}:
            return f"<blockquote><p>{text}</p></blockquote>"
        return f"<p>{label}{text}</p>"

    def contents_entry(self, paragraph):
        """An entry of a table of contents without its page number."""
        spans = paragraph.spans
        tab_index = max((index for index, span in enumerate(spans) if "\t" in span.text), default=None)
        if tab_index is not None:
            before_tab, _, after_tab = spans[tab_index].text.rpartition("\t")
            page_number = after_tab + "".join(span.text for span in spans[tab_index + 1:])
            if PAGE_NUMBER_PATTERN.fullmatch(page_number.strip()):
                self.warnings.append(
                    "Page numbers in the table of contents were left out; entries link to their headings.")
                last_span = spans[tab_index]._replace(html=escape(before_tab, quote=False), text=before_tab)
                spans = [*spans[:tab_index], last_span]
        return self.paragraph_html(Paragraph(spans=spans))

    def heading(self, paragraph):
        """The heading level of a paragraph or None; inferred as in docx_structure when its style names none."""
        style_heading = re.fullmatch(r"heading ([1-6])", paragraph.style_name)
        if style_heading and paragraph.place != "cell":
            return int(style_heading[1])
        text = _single_spaced(paragraph.text)
        is_centered = paragraph.properties.get("align") == 1
        if is_centered and not paragraph.place:
            labelled_text = f"{self.label(paragraph).strip()} {text}".strip()
            if SECTION_NAME_PATTERN.fullmatch(labelled_text) or SECTION_TITLE_PATTERN.fullmatch(labelled_text):
                return 2
        kind, label, _, list_id = paragraph.list_item or ("", "", 0, None)
        if not text or paragraph.place or paragraph.style_name == _CODE_STYLE_NAME or list_id == _LIST_CONTENTS:
            return None
        outline_level = paragraph.properties.get("outline", 9)
        if outline_level < 9:
            return min(outline_level + 1, 6)
        if len(text) > 120 or len(text.split()) > 12 or text.endswith((".", ":", ";", ",")):
            return None
        is_title = paragraph.style_name == "title"
        is_bold = is_title or all(span.shown_bold for span in paragraph.spans if span.text.strip())
        label = label if kind == "ordered" else ""
        if label and NUMERIC_LABEL_PATTERN.fullmatch(label) and is_bold:
            depth = len(label.rstrip(".").split("."))
            return min(depth + 1, 6) if depth > 1 or text.isupper() or is_title else None
        if label:
            return None
        if is_title:
            return 1
        return 2 if is_bold and text.isupper() and len(text.split()) <= 8 else None

    def write_table(self, table, is_inner=False):
        rows = [(properties.get("header"), self.row_cells(properties, cells)) for properties, cells in table.rows]
        rows = [(is_header, cells) for is_header, cells in rows if cells]
        if not any(blocks for _, cells in rows for blocks, *_ in cells):
            return ""
        grid = _build_grid(rows)
        has_spans = any(width > 1 or height > 1 for _, line in grid for _, width, height in line)
        has_tables = any(isinstance(block, Table) for _, line in grid for blocks, *_ in line for block in blocks)
        is_simple = not has_spans and not has_tables  # Markdown can show it
        head_rows, body_rows = [], []
        for index, (is_header, line) in enumerate(grid):
            tag = "th" if is_header or index == 0 and is_simple and not is_inner else "td"
            is_in_head = is_header and len(head_rows) == index
            (head_rows if is_in_head else body_rows).append(self.write_row(line, tag, is_simple))
        _, first_line = grid[0]
        is_one_cell = len(grid) == 1 and len(first_line) == 1
        # The page converter takes some tables for page layout; this mark says that it is one with data.
        opening = "<table>" if is_one_cell and len(first_line[0][0]) > 1 else '<table role="table">'
        head, body = "".join(head_rows), "".join(body_rows)
        if head and not is_simple:
            head, body = f"<thead>{head}</thead>", f"<tbody>{body}</tbody>"
        return f"{opening}{head}{body}</table>"

    def write_row(self, line, tag, is_simple):
        """One row of a grid as HTML. A paragraph alone in its cell needs no <p>, nor any in a simple table."""
        cells_html = []
        for blocks, width, height in line:
            content = self.write_blocks(blocks, in_cell=True)
            if len(blocks) == 1 or is_simple:
                content = [_WHOLE_PARAGRAPH_PATTERN.sub(r"\1", html) for html in content]
            if len(content) == 1:
                content = [_WHOLE_PARAGRAPH_PATTERN.sub(r"\1", content[0])]
            spans = (f' colspan="{width}"' if width > 1 else "") + (f' rowspan="{height}"' if height > 1 else "")
            cells_html.append(f"<{tag}{spans}>{('<br>' if is_simple else '').join(content)}</{tag}>")
        return f"<tr>{''.join(cells_html)}</tr>"

    def row_cells(self, properties, cells):
        """[(blocks, left edge, right edge, vertical merge)]: 0 none, 1 goes on from above, 3 starts."""
        data = properties.get("cells", b"")
        count = data[0] if data else 0
        cells = without_empty_paragraphs(cells)
        descriptions_start = 1 + 2 * (count + 1)
        if not count or len(data) < descriptions_start:
            return [(blocks, index * 1000, (index + 1) * 1000, 0) for index, blocks in enumerate(cells)]
        edges = struct.unpack_from(f"<{count + 1}h", data, 1)
        description_size, found = 10 if self.is_before_word_97 else 20, []
        for index, blocks in enumerate(cells[:count]):
            flags_offset = descriptions_start + description_size * index
            flags = read_u16(data, flags_offset) if flags_offset + 2 <= len(data) else 0
            is_merged_to_left, vertical_merge = flags & 2, flags >> 5 & 3
            if is_merged_to_left and found:
                left_blocks, left, _, left_vertical_merge = found[-1]
                found[-1] = left_blocks + blocks, left, edges[index + 1], left_vertical_merge
            else:
                found.append((blocks, edges[index], edges[index + 1], vertical_merge))
        extra_cells = [blocks for blocks in cells[count:] if blocks]  # the row holds more cells than it declares
        if extra_cells:
            self.warnings.append("Parts of this document are damaged; compare its tables with the original.")
        return found + [(blocks, edges[-1] + 1000 * index, edges[-1] + 1000 * (index + 1), 0)
                        for index, blocks in enumerate(extra_cells)]

    def convert(self):
        """The HTML blocks of the document."""
        self.floating = self.read_or_default(lambda: self.read_floating("shapes", "boxes"), ({}, {}))
        blocks = self.read_story(*self.story_ranges["text"])
        _, box_range_by_shape = self.floating
        for text_range in list(box_range_by_shape.values()):  # boxes whose place in the text was not found
            blocks += self.read_box(text_range)
        return self.write_document(blocks)

    def write_document(self, blocks):
        """The text, then its notes, headers, comments and embedded files."""
        self.read_or_default(lambda: self.resolve_links(blocks), None)
        self.mark_code(blocks)
        output = self.write_blocks(blocks)
        if self.notes:
            output.append(f"<div>{self.write_notes()}</div>")
        extras = []
        header_lines = self.read_or_default(self.header_lines, [])
        if header_lines:
            extras.append("<h2>Headers and footers</h2>" + _plain_list(header_lines))
            self.warnings.append("Word headers and footers are listed at the end.")
        comments = self.read_or_default(self.comment_lines, [])
        if comments:
            extras.append("<h2>Comments</h2>" + _plain_list(comments))
            self.warnings.append("Word comments are listed at the end with the text they refer to.")
        if self.embedded_file_blocks:
            extras.append("<h2>Embedded files</h2>" + "".join(self.embedded_file_blocks))
        return output + (["<hr>"] + extras if extras else [])

    def read_floating(self, shapes, boxes):
        """({position in the text: shape id}, {shape id: range of its text}) from these two tables of the file."""
        positions, entries = read_position_table(self.read_table(shapes), 26)
        story_start = self.story_ranges["headers"][0] if shapes == "header shapes" else 0
        shape_id_by_position = {
            story_start + position: read_u32(entry, 0) for position, entry in zip(positions, entries)}
        positions, entries = read_position_table(self.read_table(boxes), 22)
        boxes_start, boxes_end = self.story_ranges[boxes]
        box_range_by_shape = {}
        for start, end, entry in zip(positions, positions[1:], entries):
            is_unused = read_u16(entry, 8)
            if start < end and not is_unused:
                box_range_by_shape[read_u32(entry, 14)] = boxes_start + start, min(boxes_start + end, boxes_end)
        return shape_id_by_position, box_range_by_shape

    def write_notes(self):
        """The token of the list of notes."""
        items, self.place = [], "note"
        for kind, index in self.notes:  # a note may refer to another one, which then joins the list
            paragraphs = all_paragraphs(self.note_blocks(kind, index))
            texts = [text for text in (self.paragraph_html(paragraph).strip() for paragraph in paragraphs) if text]
            back_link = f' <a href="#{kind}-ref-{index + 1}">↑</a>'
            if len(texts) == 1:
                body = f" {texts[0]}{back_link}"
            else:
                last_text = "".join(texts[-1:])
                body = "".join(f"<p>{text}</p>" for text in texts[:-1]) + f"<p>{last_text}{back_link}</p>"
            items.append(f'<li id="{kind}-{index + 1}">{body}</li>')
        self.place = ""
        token = new_placeholder_block()
        html = re.sub('src="(image[^"]+)"', lambda match: f'src="{encode_image_data_uri(self.folder / match[1])}"',
                      "<ol>" + "\n".join(items) + "\n</ol>")
        # References and equations in the notes: the router fills in each token once.
        self.markdown_by_token[token] = re.sub(
            "EMBEDDEDPART[0-9A-F]{32}", lambda match: self.markdown_by_token.get(match[0], ""), html)
        return token

    def note_blocks(self, kind, index):
        positions, _ = read_position_table(self.read_table(kind + " text"), 0)
        if index + 1 >= len(positions):
            return []
        story_start, _ = self.story_ranges[kind + "s"]
        return self.read_story(story_start + positions[index], story_start + positions[index + 1])

    def header_parts(self):
        """The blocks of all headers, then of all footers."""
        positions, _ = read_position_table(self.read_table("headers"), 0)
        story_start, story_end = self.story_ranges["headers"]
        self.floating = self.read_floating("header shapes", "header boxes")
        headers, footers = [], []
        for index, (start, end) in enumerate(zip(positions, positions[1:])):
            # The first six are lines between the text and its notes. Then each section has six: a header for even
            # and one for odd pages, the two footers, and the header and footer of its first page.
            if index > 5 and start < end:
                is_footer = index % 6 in {2, 3, 5}
                (footers if is_footer else headers).append((start, end))
        parts = [self.read_story(story_start + start, min(story_start + end, story_end))
                 for start, end in headers + footers]
        _, box_range_by_shape = self.floating
        return parts + [self.read_box(text_range) for text_range in list(box_range_by_shape.values())]

    def header_lines(self):
        """Lines of headers, then of footers, each once."""
        self.side_text, lines = HEADER_OR_FOOTER, {}
        for blocks in self.header_parts():
            for paragraph in all_paragraphs(blocks):
                for span in paragraph.spans:
                    if span.html and not span.text:  # a logo
                        lines[span.html.replace(_MISSING_ALT, _DEFAULT_ALT)] = True
                has_more_than_page_number = any(
                    span.text.strip(" \t-\u2013") and span.font != _PAGE_NUMBER_FONT for span in paragraph.spans)
                if has_more_than_page_number:
                    lines[escape(_single_spaced(paragraph.text_with_addresses), quote=False)] = True
        self.side_text = False
        return list(lines)

    def comment_lines(self):
        """Comments with the text they refer to and their author."""
        entry_size, tag_offset = (20, 16) if self.is_before_word_97 else (30, 26)
        _, entries = read_position_table(self.read_table("comments"), entry_size)
        positions, _ = read_position_table(self.read_table("comment text"), 0)
        story_start, _ = self.story_ranges["comments"]
        authors, range_by_tag = self.read_comment_authors(), self.read_commented_ranges()
        self.side_text, lines = True, []
        for entry, start, end in zip(entries, positions, positions[1:]):
            paragraphs = all_paragraphs(self.read_story(story_start + start, story_start + end))
            text = " ".join(_single_spaced(paragraph.text_with_addresses) for paragraph in paragraphs).strip()
            if not text:
                continue
            author_index = read_u16(entry, tag_offset - 6)
            author = authors[author_index] if author_index < len(authors) else ""
            commented_range, commented_text = range_by_tag.get(entry[tag_offset:tag_offset + 4]), ""
            if commented_range:
                range_start, range_end = commented_range
                self.commented_text_length += max(0, range_end - range_start)
                # Thousands of comments on the whole text would take hours.
                if self.commented_text_length <= 2 * len(self.text):
                    commented_text = self.read_plain_text(range_start, range_end)
            introduction = f'On "{escape(commented_text, quote=False)}" ' if commented_text else ""
            introduction += f"({escape(author, quote=False)})" if author else ""
            lines.append((introduction + ": " if introduction else "") + escape(text, quote=False))
        return lines

    def read_comment_authors(self):
        data, authors, position = self.read_table("authors"), [], 0
        while position + 2 <= len(data):
            if self.is_before_word_97:
                size, position, codec = data[position], position + 1, self.codec
            else:
                size, position, codec = 2 * read_u16(data, position), position + 2, "utf-16-le"
            authors.append(data[position:position + size].decode(codec, "replace"))
            position += size
        return authors

    def read_commented_ranges(self):
        """{tag of a comment: (start, end) of the text it refers to}"""
        tags = [extra[2:6] for _, extra in read_string_table(self.read_table("comment marks"), extra_size=10)]
        starts, entries = read_position_table(self.read_table("comment starts"), 4)
        ends, _ = read_position_table(self.read_table("comment ends"), 0)
        _, text_end = self.story_ranges["text"]
        range_by_tag = {}
        for index, tag in enumerate(tags):
            range_by_tag[tag] = None
            if index < len(entries):
                end_index = read_u16(entries[index], 0)
                if end_index < len(ends):
                    range_by_tag[tag] = max(0, starts[index]), min(ends[end_index], text_end)
        return range_by_tag

    def read_plain_text(self, start, end):
        """The visible text of a range."""
        paragraph, self.fields = Paragraph(), []
        self.read_runs(paragraph, start, end, self.find_field_marks(start, end))
        return _single_spaced(paragraph.text)


def all_paragraphs(blocks):
    """All paragraphs in tables, cells and boxes, in order."""
    for block in blocks:
        if isinstance(block, Paragraph):
            yield block
            yield from all_paragraphs(block.blocks_after)
        elif isinstance(block, Table):
            for _, cells in block.rows:
                for cell in cells:
                    yield from all_paragraphs(cell)


def without_empty_paragraphs(cells):
    """Cells without their empty paragraphs."""
    return [[block for block in cell if not isinstance(block, Paragraph) or block.text.strip() or block.blocks_after
             or any(span.html for span in block.spans)] for cell in cells]


def _plain_list(lines):
    return "<ul>" + "".join(f"<li>{line}</li>" for line in lines) + "</ul>"


def _has_content(html):
    return "<img" in html or bool(re.sub("<[^>]*>", "", html).strip())


# Tables -----------------------------------------------------------------------------------------------------------


def _number_columns(rows):
    """{cell edge: number of the column that begins there}"""
    edges = sorted({edge for _, cells in rows for _, left, right, _ in cells for edge in (left, right)})
    column_by_edge, column, column_edge = {}, -1, None
    for edge in edges:
        if column_edge is None or edge - column_edge > _SAME_EDGE_TWIPS:
            column, column_edge = column + 1, edge
        column_by_edge[edge] = column
    return column_by_edge


def _build_grid(rows):
    """[(whether it is a header, cells)] of each row, from the edges of the cells.

    A cell is a list of its blocks, the columns and the rows that it takes.
    """
    column_by_edge = _number_columns(rows)
    first_edge = min(column_by_edge)
    has_vertical_merges = any(vertical_merge for _, cells in rows for *_, vertical_merge in cells)
    # Where all rows have the same number of cells, the edges are only for looks.
    is_regular = len({len(cells) for _, cells in rows}) == 1 and not has_vertical_merges
    grid, cell_above = [], {}  # the last cell in each column
    for is_header, cells in rows:
        line = []
        for index, (blocks, left, right, vertical_merge) in enumerate(cells):
            goes_on_from_above = vertical_merge == 1
            column = index if is_regular else column_by_edge[left]
            width = 1 if is_regular else max(1, column_by_edge[right] - column)
            if goes_on_from_above and column in cell_above:
                cell_above[column][2] += 1
                continue
            if index == 0 and column and not goes_on_from_above:  # the row starts further right than others
                if left - first_edge < _MOVED_ROW_TWIPS:
                    width, column = width + column, 0
                line += [[[], 1, 1] for _ in range(column)]
            cell = [blocks, width, 1]
            line.append(cell)
            cell_above[column] = cell
        grid.append((is_header, line))
    return grid


# Spans ------------------------------------------------------------------------------------------------------------


def _trim_emphasis(spans):
    """Emphasis that Markdown can show: not on punctuation alone, nor ending in it right before a letter."""
    for name in ("strong", "em", "strike"):
        groups = [list(group) for _, group in groupby(spans, key=attrgetter(name))]
        for index, group in enumerate(groups):
            if not getattr(group[0], name):
                continue
            if not any(char.isalnum() for span in group for char in span.text):
                groups[index] = [span._replace(**{name: False}) for span in group]
                continue
            char_before = groups[index - 1][-1].text[-1:] if index else ""
            char_after = groups[index + 1][0].text[:1] if index + 1 < len(groups) else ""
            plain_start, plain_end = [], []
            while char_before.isalnum() and (punctuation := re.match(r"(?:[^\w\s]|_)+", group[0].text)):
                plain, emphasized = _split_span(group.pop(0), punctuation.end())
                plain_start.append(plain._replace(**{name: False}))
                if emphasized.text:
                    group.insert(0, emphasized)
            while char_after.isalnum() and (punctuation := re.search(r"(?:[^\w\s]|_)+$", group[-1].text)):
                emphasized, plain = _split_span(group.pop(), punctuation.start())
                plain_end.insert(0, plain._replace(**{name: False}))
                if emphasized.text:
                    group.append(emphasized)
            groups[index] = plain_start + group + plain_end
        spans = [span for group in groups for span in group]
    return spans


def _split_span(span, position):
    """The two spans before and behind a position in the text."""
    return [span._replace(text=text, html=escape(text, quote=False))
            for text in (span.text[:position], span.text[position:])]


def _spans_to_html(spans):
    """Spans as HTML; neighbours with the same format share one element."""
    parts = []
    for link, group in groupby(spans, key=attrgetter("link")):
        inner = _nest_formats(_trim_emphasis(list(group)), ("strong", "em", "script", "strike", "code"))
        parts.append(f'<a href="{escape(link)}">{inner}</a>' if link and inner.strip() else inner)
    return "".join(parts)


def _nest_formats(spans, names):
    """HTML of spans with these formats.

    The format that goes on longest is the outer one, because Markdown cannot show overlapping marks.
    """
    parts, position = [], 0
    while position < len(spans):
        first = spans[position]
        outer, end = "", position + 1
        for name in names:
            value = getattr(first, name)
            if value:
                format_end = next((index for index in range(position, len(spans))
                                   if getattr(spans[index], name) != value), len(spans))
                if not outer or format_end > end:
                    outer, end = name, format_end
        if outer:
            tag = {"script": first.script, "strike": "s"}.get(outer, outer)
            inner = _nest_formats(spans[position:end], tuple(name for name in names if name != outer))
            parts.append(f"<{tag}>{inner}</{tag}>" if inner.strip() else inner)
        else:
            parts.append(first.html)
        position = end
    return "".join(parts)


# Lists ------------------------------------------------------------------------------------------------------------


def list_to_html(items):
    """Nested lists from (kind, label, level, list id, HTML) of each item.

    The kind "more" is another paragraph of the item before it. Labels that Markdown cannot count stand as text, as in
    docx_structure.restore_structure.
    """
    # The content of an item is a list of HTML texts and of lists: (tag, first number, [content of each item]).
    root, open_items = [], []  # of the items around the next one: (level, list id, content)
    for kind, label, level, list_id, text in items:
        if kind == "more":
            while open_items and open_items[-1][0] > level:
                open_items.pop()
            (open_items[-1][2] if open_items else root).append(f"<p>{text}</p>")
            continue
        is_numbered = kind == "ordered" and MARKDOWN_NUMBER_PATTERN.fullmatch(label)
        has_text_label = kind != "bullet" and not is_numbered
        while open_items:
            outer_level, outer_list_id, _ = open_items[-1]
            if outer_level < level and not (has_text_label and outer_list_id != list_id):
                break
            open_items.pop()
        if is_numbered:
            tag, number = "ol", int(label[:-1])
        else:
            tag, number = "ul", 0
            text = (escape(label, quote=False) + " " if label else "") + text
        if has_text_label and not open_items:
            root.append(f"<p>{text}</p>")
            continue
        siblings = open_items[-1][2] if open_items else root
        content = [text]
        if siblings and _continues_list(siblings[-1], tag, number):
            siblings[-1][2].append(content)
        else:
            siblings.append((tag, number, [content]))
        open_items.append((level, list_id, content))
    return _item_content_to_html(root)


def _continues_list(previous, tag, number):
    """Whether an item belongs to the list before it: of the same kind, and with the next number."""
    if isinstance(previous, str):
        return False
    previous_tag, first_number, contents = previous
    return previous_tag == tag and (tag == "ul" or first_number + len(contents) == number)


def _item_content_to_html(content):
    parts = []
    for part in content:
        if isinstance(part, str):
            parts.append(part)
            continue
        tag, first_number, contents = part
        start = f' start="{first_number}"' if tag == "ol" and first_number != 1 else ""
        items = "".join(f"<li>{_item_content_to_html(item)}</li>" for item in contents)
        parts.append(f"<{tag}{start}>{items}</{tag}>")
    return "".join(parts)


# Fields and symbols -----------------------------------------------------------------------------------------------


def _field_kind(code):
    """The first word of a field code, such as HYPERLINK."""
    return (code.split() or [""])[0].upper()


def _link_target(code):
    """Address and anchor of a HYPERLINK field."""
    match = LINK_FIELD_PATTERN.match(code)
    if match is None:
        return ""
    url = anchor = switch = ""
    for quoted, word in FIELD_ARGUMENT_PATTERN.findall(match[1]):
        if word.startswith("\\"):
            switch = word.lower()
            continue
        if switch == "\\l":
            anchor = quoted or word
        elif switch not in {"\\o", "\\t"}:  # the tip and the window
            url = url or quoted or word
        switch = ""
    return url.replace("\\\\", "\\") + (f"#{anchor}" if anchor else "")  # a backslash is doubled in a field code


def symbol_character(font, code):
    """The Unicode character for a character of a symbol font; empty where there is none."""
    from mammoth.docx.dingbats import dingbats
    known = None
    if code >= 0xF000 or code < 0x100:
        known = dingbats.get((font, code)) or dingbats.get((font, code & 0xFF))
    if known:
        return chr(known)
    is_private = 0xE000 <= code < 0xF900
    return chr(code) if code >= 32 and not is_private else ""


# Files ------------------------------------------------------------------------------------------------------------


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
        """The picture that Word 6 shows for an object: a WMF behind its size in hundredths of a millimetre."""
        picture = self.read(number, "\x03META")
        if len(picture) < 26:
            return b""
        width, height = (size * 144 // 254 for size in struct.unpack_from("<HH", picture, 2))  # in twips
        return with_wmf_size_header(picture[8:], width, height)

    def file(self, number):
        """(name, bytes, shown as an icon) of the file in an object, or None."""
        folder = self.place(number)
        is_icon = bool(int.from_bytes(self.read(number, "\x03ObjInfo")[:1]) & 0x40)
        packed_file, package = self.read(number, "\x01Ole10Native"), self.read(number, "Package")
        # Any file that was dropped into the document: its name, its path, then the length of a second path.
        header = re.match(rb"....\x02\0([^\0]*)\0([^\0]*)\0\0\0\x03\0(....)", packed_file, re.S)
        if header:
            start = header.end() + int.from_bytes(header[3], "little") + 4
            size = int.from_bytes(packed_file[start - 4:start], "little")
            path = (header[1] or header[2]).decode("cp1252", "replace")
            return re.split(r"[\\/]", path)[-1], packed_file[start:start + size], True
        if package:
            suffix_by_part = {b"word/": ".docx", b"ppt/": ".pptx", b"xl/": ".xlsx"}
            suffix = next((suffix for part, suffix in suffix_by_part.items() if part in package), "")
            return ("object" + suffix, package, is_icon) if suffix else None
        suffix_by_stream = {
            "Workbook": ".xls", "Book": ".xls", "WordDocument": ".doc", "PowerPoint Document": ".ppt"}
        suffix = next((suffix for name, suffix in suffix_by_stream.items() if folder + name in self.names), None)
        if suffix is None:
            return None
        data = self.copy_with_root(folder[:-1]) if folder else self.data
        return "object" + suffix, data, is_icon

    def copy_with_root(self, folder):
        """A copy of the whole container with this folder as its root."""
        copy, entry = bytearray(self.data), self.container.direntries[self.container._find(folder)]
        root_entry_offset = self.container.sector_size * (self.container.first_dir_sector + 1)
        struct.pack_into("<I", copy, root_entry_offset + 76, entry.sid_child)
        return bytes(copy)


def _convert_macintosh_header(data):
    """A Word 4 or 5 file of the Macintosh as one of Word 2: its text is all that is read."""
    start, end = struct.unpack_from(">II", data, 0x14)
    text = data[start:end]
    header = bytearray(512)
    struct.pack_into("<H", header, codes.HEADER_CHARACTER_SET, codes.CHARACTER_SET_MACINTOSH)
    struct.pack_into("<I", header, codes.HEADER_TEXT_OFFSET, len(header))
    struct.pack_into("<I", header, codes.HEADER_STORY_LENGTHS_OLD, len(text))
    return bytes(header) + text


def _open_document(data, folder, options):
    """The DocumentWriter of a file, whichever version of Word wrote it."""
    if data[:2] in {b"\x9b\xa5", b"\xdb\xa5", b"\xdc\xa5"}:  # Word 1 and 2, and Word 6 without a container
        return DocumentWriter(data, b"", b"", folder, options, OleObjects(data, None))
    if data[:3] == b"\xfe\x37\0":
        return DocumentWriter(_convert_macintosh_header(data), b"", b"", folder, options, OleObjects(data, None))
    if not data.startswith(olefile.MAGIC):
        raise UnsupportedSource(DAMAGED_MESSAGE)
    container = open_compound_file(data)

    def read_stream(name):
        return container.openstream(name).read() if container.exists(name) else b""
    main = read_stream("WordDocument")
    if len(main) < 512:
        raise UnsupportedSource(DAMAGED_MESSAGE)
    flags = read_u16(main, codes.HEADER_FLAGS)
    table = read_stream("1Table" if flags & codes.FLAG_SECOND_TABLE_STREAM else "0Table")
    return DocumentWriter(main, table, read_stream("Data"), folder, options, OleObjects(data, container))


def doc_to_html(source, folder, options):
    """Write the page of a document; return its path, notes for the user and finished Markdown by token."""
    data = source.read_bytes()
    try:
        document = _open_document(data, folder, options)
        blocks = document.convert()
    except (OSError, struct.error, IndexError) as exc:
        raise UnsupportedSource(DAMAGED_MESSAGE) from exc
    return write_html_page("", blocks, folder), list(dict.fromkeys(document.warnings)), document.markdown_by_token
