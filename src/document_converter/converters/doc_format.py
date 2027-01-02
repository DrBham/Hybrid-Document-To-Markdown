"""Codes, tables and basic structures of Word 97-2003 files and their forerunners ([MS-DOC]); used by legacy_word."""
import struct

# Offsets in the header of the file (FIB)
HEADER_VERSION, HEADER_LANGUAGE, HEADER_FLAGS = 2, 6, 10
HEADER_CHARACTER_SET, HEADER_TEXT_OFFSET = 0x14, 0x18
HEADER_SHORT_COUNT = 32  # from Word 97: how many 16-bit numbers follow; behind them come 32-bit numbers and the tables
HEADER_STORY_LENGTHS_OLD = 0x34  # before Word 97
VERSION_WORD_6, VERSION_WORD_97 = 0x65, 0xC1
CHARACTER_SET_MACINTOSH = 256
FLAG_ENCRYPTED, FLAG_SECOND_TABLE_STREAM, FLAG_UTF16_TEXT = 0x100, 0x200, 0x1000

# Tables of the file: their number in the list of Word 97 (FibRgFcLcb97), and the offset of their position in the
# header of Word 6 and 95.
TABLES = {
    "styles": (1, 0x60), "footnotes": (2, 0x68), "footnote text": (3, 0x70), "comments": (4, 0x78),
    "comment text": (5, 0x80), "sections": (6, 0x88), "headers": (11, 0xB0), "characters": (12, 0xB8),
    "paragraphs": (13, 0xC0), "fonts": (15, 0xD0), "bookmark names": (21, 0x100), "bookmark starts": (22, 0x108),
    "pieces": (33, 0x160), "authors": (36, 0x178), "comment marks": (37, 0x180), "shapes": (40, None),
    "header shapes": (41, None), "comment starts": (42, 0x1B2), "comment ends": (43, 0x1BA), "endnotes": (46, 0x1D2),
    "endnote text": (47, 0x1DA), "drawings": (50, None), "boxes": (56, None), "header boxes": (58, None),
    "lists": (73, None), "list overrides": (74, None),
}
# The parts of the text, in the order in which they follow each other
STORIES = ("text", "footnotes", "headers", "macros", "comments", "endnotes", "boxes", "header boxes")

# Names of built-in styles by their number (sti); the file has them in the language of the author's Word.
STYLE_NAMES = {
    **{number: f"heading {number}" for number in range(1, 10)},
    **{number + 18: f"toc {number}" for number in range(1, 10)},
    **{number + 52: f"list bullet {number}" for number in range(2, 6)},
    **{number + 56: f"list number {number}" for number in range(2, 6)},
    29: "footnote text", 34: "caption", 35: "table of figures", 45: "macro text", 48: "list bullet",
    49: "list number", 62: "title", 74: "subtitle", 87: "strong", 98: "html code", 101: "html preformatted",
    180: "quote", 181: "intense quote",
}
HEADING_STYLES = range(1, 10)
STYLE_KIND_PARAGRAPH, STYLE_KIND_CHARACTER = 1, 2

# Property modifiers ("sprms"): each sets one property of a paragraph, a table row or a run of characters. The names
# of the specification stand behind the codes.
MODIFIER_RESET_CHARACTERS = 0x2A33  # sprmCPlain
MODIFIER_TABLE_CELLS, MODIFIER_TABLE_CELLS_OLD = 0xD608, 0xD606  # sprmTDefTable, sprmTDefTable10
MODIFIER_TAB_STOPS = 0xC615  # sprmPChgTabs
MODIFIER_SYMBOL = 0x6A09  # sprmCSymbol
MODIFIER_LIST_LEVEL = 0x260A  # sprmPIlvl
MODIFIER_AUTO_NUMBER = 12  # sprmPAnld of Word 6
# sprmPHugePapx (two codes) and sprmPTableProps: the modifiers themselves stand in the Data stream.
MODIFIERS_IN_DATA_STREAM = {0x6645, 0x6646, 0x646B}
PARAGRAPH_PROPERTIES = {
    0x2461: "align",  # sprmPJc
    0x2403: "align",  # sprmPJc80
    0x4600: "style",  # sprmPIstd
    0x2640: "outline",  # sprmPOutLvl
    MODIFIER_LIST_LEVEL: "level",
    0x460B: "list",  # sprmPIlfo
    0x2416: "table",  # sprmPFInTable: the paragraph stands in a table
    0x2417: "row end",  # sprmPFTtp
    0x6649: "depth",  # sprmPItap: of a table in a table
    0x244B: "cell end",  # sprmPFInnerTableCell
    0x244C: "row end",  # sprmPFInnerTtp
    0x442C: "drop cap",  # sprmPDcs
    MODIFIER_TABLE_CELLS: "cells",
    0x3404: "header",  # sprmTTableHeader
    MODIFIER_AUTO_NUMBER: "auto number",
    13: "auto level",  # sprmPNLvlAnm of Word 6
}
CHARACTER_PROPERTIES = {
    0x0835: "bold",  # sprmCFBold
    0x0836: "italic",  # sprmCFItalic
    0x0837: "strike",  # sprmCFStrike
    0x2A53: "strike",  # sprmCFDStrike: two lines
    0x083C: "hidden",  # sprmCFVanish
    0x0800: "deleted",  # sprmCFRMarkDel
    0x2A48: "script",  # sprmCIss: 1 superscript, 2 subscript
    0x4A30: "style",  # sprmCIstd
    0x4A4F: "font",  # sprmCRgFtc0
    0x4A51: "other font",  # sprmCRgFtc2: for characters outside of ASCII and East Asian text
    0x6A03: "location",  # sprmCPicLocation: the offset of a picture, or the number of an object
    MODIFIER_SYMBOL: "symbol",
    0x0806: "data",  # sprmCFData: the location is that of a form field
    0x080A: "object",  # sprmCFOle2
    0x0855: "special",  # sprmCFSpec: the character stands for something else
    0x0856: "object",  # sprmCFObj
}
# The value of these is kept as bytes, that of the others is a number.
MODIFIERS_WITH_BYTES = {MODIFIER_TABLE_CELLS, MODIFIER_SYMBOL, MODIFIER_AUTO_NUMBER}
TOGGLE_MODIFIERS = {0x0835, 0x0836, 0x0837, 0x083C}  # their value may say "as the style has it" or "the opposite"
TOGGLE_FROM_STYLE = 0x80
OPERAND_SIZES = (1, 1, 2, 4, 2, 2, None, 3)  # by the three highest bits of the code; None: the size comes first

# One-byte modifiers of Word 6, which the pieces of later files use too, and their code from Word 97 on
NEW_CODE_BY_OLD_CODE = {
    2: 0x4600, 5: 0x2403, 12: MODIFIER_AUTO_NUMBER, 13: 13, 24: 0x2416, 25: 0x2417, 46: 0x442C, 65: 0x0800,
    68: 0x6A03, 71: 0x0806, 74: MODIFIER_SYMBOL, 75: 0x080A, 80: 0x4A30, 85: 0x0835, 86: 0x0836, 87: 0x0837,
    92: 0x083C, 93: 0x4A4F, 104: 0x2A48, 117: 0x0855, 118: 0x0856, 120: 0x2640, 186: 0x3404,
    190: MODIFIER_TABLE_CELLS,
}
OLD_MODIFIER_SYMBOL = 74
PIECE_MODIFIER_LIST_LEVEL = 12  # means something else in Word 6
PIECE_MODIFIER_OUTLINE = 120  # means something else in Word 6
# Operand sizes of the modifiers of Word 6 and 95 where it is not 1
SIZE_IN_FIRST_BYTE, SIZE_IN_FIRST_TWO_BYTES = -1, -2
OLD_OPERAND_SIZES = {
    **dict.fromkeys((3, 12, 15, 23, 68, 74, 81, 82, 103, 105, 106, 108, 120, 133, 191), SIZE_IN_FIRST_BYTE),
    188: SIZE_IN_FIRST_TWO_BYTES, 190: SIZE_IN_FIRST_TWO_BYTES, 0: 0, 83: 0,
    **dict.fromkeys((2, 16, 17, 18, 19, 21, 22, 26, 27, 28, *range(30, 37), *range(38, 44), 45, 46, 47, 48, 49, 69,
                     72, 80, 93, 96, 97, 99, 101, 107, 109, 110, *range(121, 125), 140, 141, 144, 145, 148, 149, 154,
                     155, *range(161, 171), 182, 183, 184, 189, 195, 197, 198), 2),
    **dict.fromkeys((73, 95, 136, 137), 3), **dict.fromkeys((20, 70, 192, 194, 196, 200), 4),
    **dict.fromkeys((193, 199), 5), 187: 12,
}

# Before Word 97 a character was one byte: its code page by the primary language of the document
CODEC_BY_LANGUAGE = {
    **dict.fromkeys((0x02, 0x19, 0x22, 0x23, 0x2F), "cp1251"),
    **dict.fromkeys((0x05, 0x0E, 0x15, 0x18, 0x1A, 0x1B, 0x1C, 0x24), "cp1250"),
    0x08: "cp1253", 0x1F: "cp1254", 0x0D: "cp1255", 0x01: "cp1256", 0x25: "cp1257", 0x26: "cp1257", 0x27: "cp1257",
    0x11: "cp932", 0x12: "cp949", 0x04: "gbk", 0x1E: "cp874",
}
CHARSET_SYMBOLS = 2  # the character set of a font that has symbols in the place of letters

# Characters of the text that stand for something else
CHAR_PICTURE, CHAR_DRAWING = "\x01", "\x08"
CHAR_PARAGRAPH_END, CHAR_CELL_END, CHAR_PAGE_BREAK = "\r", "\x07", "\x0c"
LINE_BREAKS = "\x0b\x0c\x0e"  # of a line, a page and a column
CHAR_NONBREAKING_HYPHEN = "\x1e"
CHAR_FIELD_BEGIN, CHAR_FIELD_SEPARATOR, CHAR_FIELD_END = "\x13", "\x14", "\x15"

# Kinds of OfficeArt records ([MS-ODRAW]) and the text and picture properties of a shape
ART_ALL_PICTURES, ART_PICTURE_STORE, ART_STORED_PICTURE = 0xF000, 0xF001, 0xF007
ART_DRAWING, ART_SHAPE_GROUP, ART_SHAPE, ART_SHAPE_ID = 0xF002, 0xF003, 0xF004, 0xF00A
ART_PROPERTY_RECORDS = {0xF00B, 0xF121, 0xF122}
ART_FIRST_PICTURE, ART_LAST_PICTURE = 0xF018, 0xF117
ART_WMF = 0xF01B
ART_METAFILES = {0xF01A, ART_WMF, 0xF01C}  # EMF, WMF and PICT
SHAPE_WORDART_TEXT, SHAPE_PICTURE, SHAPE_PICTURE_NAME, SHAPE_DESCRIPTION = 0x00C0, 0x0104, 0x0105, 0x0381
PROPERTY_HAS_DATA = 0x8000  # the value is the size of data behind the table of properties
PROPERTY_NUMBER_BITS = 0x3FFF


def read_u16(data, offset):
    return struct.unpack_from("<H", data, offset)[0]


def read_u32(data, offset):
    return struct.unpack_from("<I", data, offset)[0]


def read_position_table(data, entry_size):
    """(positions, entries) of a table (PLC) of n + 1 rising positions followed by n entries of ``entry_size`` bytes."""
    count = (len(data) - 4) // (4 + entry_size)
    if count < 0:
        return (), []
    first_entry, positions = 4 * (count + 1), struct.unpack_from(f"<{count + 1}i", data)
    # Damaged from the first position that falls back; ranges that overlap could also repeat a text without end.
    good_count = next((index for index in range(count) if positions[index + 1] < positions[index]), count)
    entries = [data[first_entry + entry_size * index:first_entry + entry_size * (index + 1)]
               for index in range(good_count)]
    return positions[:good_count + 1], entries


def read_string_table(data, is_before_word_97=False, extra_size=None):
    """[(string, extra bytes)] of a string table (STTB); the table says how many extra bytes follow each string."""
    strings = []
    is_utf16 = not is_before_word_97 and data[:2] == b"\xff\xff"
    position = 2 if is_before_word_97 else 6 if is_utf16 else 4
    if extra_size is None:
        has_extra_size = not is_before_word_97 and len(data) >= position
        extra_size = read_u16(data, position - 2) if has_extra_size else 0
    while position + 1 + is_utf16 <= len(data):
        size = read_u16(data, position) * 2 if is_utf16 else data[position]
        position += 1 + is_utf16
        text = data[position:position + size].decode("utf-16-le" if is_utf16 else "cp1252", "replace")
        strings.append((text, data[position + size:position + size + extra_size]))
        position += size + extra_size
    return strings


def read_art_records(data, position, end):
    """(instance, kind, start, end) of the OfficeArt records in a container."""
    end = min(end, len(data))
    while 0 <= position <= end - 8:
        version_and_instance, kind, size = struct.unpack_from("<HHI", data, position)
        position += 8
        yield version_and_instance >> 4, kind, position, min(position + size, end)
        position += size
