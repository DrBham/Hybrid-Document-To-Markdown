"""Read Rich Text Format (.rtf) into one local HTML page.

``rtf_to_html`` is the entry for a file, ``write_rtf_page`` the one for the formatted text of a message.
``extract_wrapped_html`` gives back the web page that Outlook packed into Rich Text Format.

The format is Microsoft's RTF 1.9.1: control words such as \\par stand between the text, and a format ends with the
group in braces that it stands in. Paragraphs, tables and notes are those of the .doc reader, which writes the page.
"""
from codecs import lookup
from dataclasses import dataclass, field
from html import escape
import re
import struct

from lxml import etree
import olefile

from ..core import progress
from ..core.models import UnsupportedSource
from . import doc_format as codes
from .docx_numbering import ListLevel, ListNumbering, format_list_number
from .docx_structure import CODE_STYLE_PATTERN, equation_markdown
from .docx_xml import math_tag
from .embedded_files import NOT_CONVERTED_WARNING, PICTURE_PROGRAM_PATTERN, new_placeholder_block
from .legacy_word import (CONTROL_CHARACTERS, DELETIONS_WARNING, HEADER_OR_FOOTER, HIDDEN_TEXT_WARNING,
                          LIST_NUMBER_FORMATS, MAX_NESTED_FIELDS, WINDOWS_CHARSETS, DocumentWriter, Field, OleObjects,
                          Paragraph, Table, all_paragraphs, with_wmf_size_header, without_empty_paragraphs)
from .office_package import DAMAGED_MESSAGE, open_compound_file
from .html_converter import write_html_page

# A control word with its number, a byte in hexadecimal, a brace, text, a backslash with a sign, or what has no meaning.
_TOKEN_PATTERN = re.compile(
    rb"\\([a-zA-Z]{1,32})(?:(-?\d{1,10})\d*)? ?|\\'([0-9a-fA-F]{2})|([{}])|([^\\{}\r\n\0]+)|\\(.)|[\r\n\0]+", re.S)
# The last group of _TOKEN_PATTERN that matched says which of them it is.
_TOKEN_WORD, _TOKEN_WORD_WITH_NUMBER, _TOKEN_HEX_BYTE, _TOKEN_BRACE, _TOKEN_TEXT, _TOKEN_SYMBOL = range(1, 7)
_WORD_TOKENS = {_TOKEN_WORD, _TOKEN_WORD_WITH_NUMBER}
# Binary data with its size, a backslash with a sign, or a brace.
_BRACE_PATTERN = re.compile(rb"\\bin(\d{1,10}) ?|\\.|([{}])", re.S)
# Binary data with its size, a control word and its number, a group, or hexadecimal digits.
_PICTURE_TOKEN_PATTERN = re.compile(rb"\\bin(\d{1,10}) ?|\\([a-z]+)(-?\d{1,10})? ?|(\{)|([0-9a-fA-F\s]+)|.", re.S)
_CONTROL_WORD_PATTERN = re.compile(rb"\\([a-z]+)(-?\d{1,10})?")
_PARAGRAPH_OR_CELL_END_PATTERN = re.compile(rb"\\par\b|\\cell\b")
_NON_HEX_BYTES = bytes(set(range(256)) - set(b"0123456789abcdefABCDEF"))

_MAX_NESTED_GROUPS = 5000  # deeper ones keep the format around them
_MAX_NESTED_TABLES = 20
_MAX_NESTED_STORIES = 8  # notes and text boxes inside each other
_MAX_EQUATION_DEPTH = 60  # parts of an equation inside each other
_MAX_OPEN_COMMENT_RANGES = 20  # the text is kept once for each comment on it
_TWIPS_PER_INCH = 1440
_DEFAULT_CELL_WIDTH_TWIPS = 1000
_WMF_SIZE_HEADER_SIGNATURE = b"\xd7\xcd\xc6\x9a"
_OLE1_EMBEDDED_OBJECT = 2  # the other kinds are a link and a picture alone
_CHARSET_ANSI = 0
_NO_LIST_LABEL = 255  # a number format
_CHECK_BOX = 1  # a type of form field
_UNCHANGED_FORM_STATE = 25  # the reader of the form has not touched the field, so its default counts
_CUT_OFF_WARNING = "This file ends too early, so its last part is missing. Compare it with the original."

_CODEC_BY_CODE_PAGE = {936: "gbk", 1361: "johab", 10000: "mac_roman", 10007: "mac_cyrillic", 65001: "utf-8"}
_CHARACTER_BY_SYMBOL = {b"~": "\xa0", b"_": "\u2011", b"\\": "\\", b"{": "{", b"}": "}", b"\t": "\t"}
_CHARACTER_BY_WORD = {
    "tab": "\t", "emdash": "\u2014", "endash": "\u2013", "emspace": "\u2003", "enspace": "\u2002", "qmspace": "\u2005",
    "bullet": "\u2022", "lquote": "\u2018", "rquote": "\u2019", "ldblquote": "\u201c", "rdblquote": "\u201d",
    "zwj": "\u200d", "zwnj": "\u200c",
}
# Words that switch a character property on, or off when a 0 follows. \htmlrtf marks text that only a reader without
# HTML needs, see _WrappedHtmlReader.
_PROPERTY_BY_TOGGLE_WORD = {"b": "bold", "i": "italic", "strike": "strike", "striked": "strike", "v": "hidden",
                            "deleted": "deleted", "htmlrtf": "not html"}
# Kept with the character properties because they end with the group too, but \plain leaves them.
_KEPT_BY_PLAIN = {"not html", "math", "math depth", "nested row", "new picture"}
# Paragraph properties under the name of their control word, with the value of a word without a number: style, list,
# level in the list, outline level (9: text), in a table, depth of the table, lines of a drop cap, centered.
_DEFAULT_BY_PARAGRAPH_WORD = {
    "s": 0, "ls": 0, "ilvl": 0, "outlinelevel": 9, "intbl": 1, "itap": 1, "dropcapli": 0, "qc": 1}
# Groups without text of the document: tables of colors, files and authors, entries of an index or a table of contents,
# the lines above notes, data of Word and of the program that wrote the file, and copies for old readers.
_SKIPPED_GROUPS = (
    "list listoverride colortbl filetbl rxe xe tc tcn txe ixe bxe pntxta pntxtb ftnsep ftnsepc ftncn aftnsep aftnsepc "
    "aftncn template private nonesttables background nextfile info themedata datastore latentstyles revtbl "
    "rsidtbl generator objname atndate atntime atnicn atnparent objalias objsect falt panose mmathPr").split()
# The words in a \pn group, by which Word 6 numbered lists, for a number format.
_NUMBER_FORMAT_BY_WORD = {
    "pndec": "decimal", "pnucrm": "upperRoman", "pnlcrm": "lowerRoman", "pnucltr": "upperLetter",
    "pnlcltr": "lowerLetter", "pnord": "ordinal", "pncard": "decimal", "pnordt": "ordinal"}
# Shape properties that are read: the picture, its file name, the alternative text, the words of WordArt, the link.
_READ_SHAPE_PROPERTIES = {"pib", "pibName", "wzDescription", "gtextUNICODE", "pihlShape"}
# The elements of Office's XML for equations; their control words have an m in front.
_EQUATION_ELEMENTS = (
    "oMath oMathPara r f fPr num den type e sSup sSub sSubSup sPre sup sub rad radPr radicand deg degHide nary naryPr "
    "chr limLoc subHide supHide grow d dPr begChr endChr sepChr func fName acc accPr bar barPr pos groupChr groupChrPr "
    "vertJc limLow limUpp lim m mPr mr eqArr eqArrPr box boxPr borderBox borderBoxPr phant phantPr show").split()

# Places in the entry of an open group: [character properties, paragraph properties, fallback length, action at its end]
_GROUP_PARAGRAPH_PROPERTIES, _GROUP_END_ACTION = 1, 3
# Places in _RtfReader.cell_merge, and the values of the second one.
_MERGED_TO_LEFT, _VERTICAL_MERGE = 0, 1
_MERGE_GOES_ON, _MERGE_STARTS = 1, 3


def _find_group_end(data, position):
    """Where the group ends that position stands in: the offset of its brace."""
    depth = 1
    while match := _BRACE_PATTERN.search(data, position):
        position = match.end()
        binary_size, brace = match.groups()
        if binary_size:
            position += int(binary_size)
        elif brace:
            depth += 1 if brace == b"{" else -1
            if not depth:
                return position - 1
    return len(data)


def _child_groups(data):
    """The contents of the groups that stand directly in this data."""
    position = 0
    while match := _BRACE_PATTERN.search(data, position):
        binary_size, brace = match.groups()
        position = match.end() + int(binary_size or 0)
        if brace == b"{":
            end = _find_group_end(data, position)
            yield data[position:end]
            position = end + 1


def _control_words(data):
    """{control word: its number, or 1 without one}"""
    return {word.decode(): int(number or 1) for word, number in _CONTROL_WORD_PATTERN.findall(data)}


def _hex_to_bytes(data):
    """The bytes that hexadecimal digits stand for; signs between them, and a last single digit, do not count."""
    digits = data.translate(None, _NON_HEX_BYTES)
    return bytes.fromhex(digits[:len(digits) // 2 * 2].decode("ascii"))


def _group_text(data, codec="cp1252"):
    """The text of a small group, such as a name; groups in it that begin with a star are control data."""
    texts, pending_bytes, position, skip_count = [], bytearray(), 0, 0
    while match := _TOKEN_PATTERN.match(data, position):
        position = match.end()
        kind = match.lastindex
        if kind in _WORD_TOKENS and match[1] in {b"u", b"tab"}:
            is_tab = match[1] == b"tab"
            character = "\t" if is_tab else _unicode_character(int(match[2] or 0))
            texts += [pending_bytes.decode(codec, "replace"), character]
            pending_bytes.clear()
            skip_count = 0 if is_tab else 1  # the sign for readers without Unicode
        elif kind == _TOKEN_HEX_BYTE:
            pending_bytes += b"" if skip_count else bytes([int(match[kind], 16)])
            skip_count = 0
        elif kind == _TOKEN_BRACE:
            skip_count = 0
            if data.startswith(b"\\*", position):
                position = _find_group_end(data, position) + 1
        elif kind == _TOKEN_TEXT:
            pending_bytes += match[kind][skip_count:]
            skip_count = 0
        elif kind == _TOKEN_SYMBOL and match[kind] in _CHARACTER_BY_SYMBOL:
            pending_bytes += _CHARACTER_BY_SYMBOL[match[kind]].encode(codec, "ignore")
    text = "".join(texts) + pending_bytes.decode(codec, "replace")
    return text.encode("utf-16-le", "surrogatepass").decode("utf-16-le", "replace")


def _unicode_character(number):
    """The character of a \\u word: UTF-16 units above 32767 are written as negative numbers."""
    return chr(number & 0xFFFF if number < 0 or number > 0x10FFFF else number)


def _code_page_to_codec(code_page):
    """Python's name of a Windows code page, or None."""
    name = _CODEC_BY_CODE_PAGE.get(code_page, f"cp{code_page}")
    try:
        lookup(name)
        return name
    except LookupError:
        return None


def _find_font_codec(charset, code_page):
    """Python's name of the code page that text in a font has, or None when the font table does not tell it."""
    if code_page:
        return _code_page_to_codec(code_page)
    if charset == codes.CHARSET_SYMBOLS:
        return "latin-1"  # each byte is the number of a symbol
    if charset == _CHARSET_ANSI:
        return "cp1252"
    return WINDOWS_CHARSETS.get(charset)


def _is_bullet(label):
    """Whether the label of a list shows a sign instead of a number or letter; some lists have an "o" for a circle."""
    return label == "o" or not re.search(r"\w", label)


class _EmbeddedObject(OleObjects):
    """An embedded file as \\objdata holds it: an OLE 1 header, then a compound file or a packed file."""

    def __init__(self, data):
        if len(data) < 12 or struct.unpack_from("<I", data, 4)[0] != _OLE1_EMBEDDED_OBJECT:
            raise ValueError
        position = 8
        for _ in range(3):  # class, topic and item, each behind its length
            position += 4 + struct.unpack_from("<I", data, position)[0]
        self.size_field = data[position:position + 4]
        data = data[position + 4:]
        super().__init__(data, open_compound_file(data) if data.startswith(olefile.MAGIC) else None)

    @staticmethod
    def place(number):
        """The object is the whole compound file, not a folder in it."""
        return ""

    def read(self, number, name):
        """A stream of the compound file; a packed file is what the stream for such files would hold."""
        if self.container is None:
            return self.size_field + self.data if name == "\x01Ole10Native" else b""
        return super().read(number, name)


@dataclass
class _Story:
    """Text that is read on its own: the document, a note, a text box, a header, the label of a list."""
    tables: list = field(default_factory=lambda: [Table()])  # the first is the page itself, then tables in tables
    paragraph: Paragraph | None = None
    list_label: str | None = None  # what \\listtext shows before the paragraph
    is_endnote: bool = False


class _RtfReader(DocumentWriter):
    """Reads the text of one document with its formats; DocumentWriter makes the HTML, as for a .doc file."""

    def __init__(self, data, folder, options):
        self.prepare_writer(folder, options, None)
        self.data, self.position = data, 0
        self.has_byte_text = False  # DocumentWriter gets the text in Unicode
        self.story, self.open_story_count = _Story(), 0
        self.open_groups, self.too_deep_group_count = [], 0  # see _GROUP_PARAGRAPH_PROPERTIES
        # The properties that text and paragraphs have at this place. Groups share these dicts: change a copy.
        self.character_properties, self.paragraph_properties = {}, {}
        self.fallback_length = 1  # signs behind a \u word that stand for its character in readers without Unicode
        self.skip_count = 0  # how many of them are still to come
        self.is_optional_group = False  # a \* was read, which a control word follows
        self.pending_texts, self.pending_bytes = [], bytearray()  # text that is not in the paragraph yet
        self.formatting_cache = None, None, None  # (character properties, number of the style, result)
        self.codec, self.default_font = "cp1252", 0
        self.fonts = {}  # {number: (name, character set, codec)}
        self.styles = {}  # {("s" or "cs", number of a paragraph or character style): its control words and "name"}
        self.numbering, self.levels_by_list_id = ListNumbering(None), {}
        self.row_properties_by_depth = {}  # of the rows that are being read, by the depth of their table
        self.cell_merge = [0, 0]  # of the cell that is being described, see _MERGED_TO_LEFT
        self.paragraph_count = 0
        self.note_blocks_by_key = {}  # {("footnote" or "endnote", index): blocks}
        self.headers_and_footers = []  # (is a footer, blocks)
        self.comments = []  # (key of the text it refers to, author, text)
        self.bookmark_positions = []  # (name, number of the paragraph)
        self.open_comment_ranges, self.commented_texts_by_key = set(), {}
        self.comment_author_name, self.comment_reference = "", None
        self.shape_properties, self.is_shape_shown, self.is_new_picture_shown = {}, False, False
        self.object_program, self.is_object_converted = "", False
        self.html_parts = None  # the parts of a web page, when that is what is read

    # Groups and words -------------------------------------------------------------------------------------------------

    def read(self):
        """Read the whole document; returns whether the file ends before its last group does."""
        data, match_token = self.data, _TOKEN_PATTERN.match
        reported_position = next_paragraph_position = 0
        while token := match_token(data, self.position):
            self.position = position = token.end()
            kind = token.lastindex
            if kind in _WORD_TOKENS:
                action = _ACTION_BY_WORD.get(token[1].decode("ascii"))
                if self.is_optional_group:
                    self.is_optional_group = False
                    if action is None:
                        self.skip_group()  # what \* begins may be passed over by readers that do not know it
                        continue
                if action is not None:
                    method, argument = action
                    method(self, argument, int(token[2]) if kind == _TOKEN_WORD_WITH_NUMBER else None)
            elif kind == _TOKEN_TEXT:
                text = token[kind]
                if self.skip_count:
                    self.pending_bytes += text[self.skip_count:]
                    self.skip_count = max(0, self.skip_count - len(text))
                else:
                    self.pending_bytes += text
            elif kind == _TOKEN_BRACE:
                self.is_optional_group, self.skip_count = False, 0
                if token[kind] == b"{":
                    if len(self.open_groups) < _MAX_NESTED_GROUPS:
                        self.open_groups.append(
                            [self.character_properties, self.paragraph_properties, self.fallback_length, None])
                    else:
                        self.too_deep_group_count += 1
                elif self.too_deep_group_count:
                    self.too_deep_group_count -= 1
                elif self.open_groups:
                    self.close_group()
                    if not self.open_groups and next_paragraph_position < position:
                        next_paragraph = _PARAGRAPH_OR_CELL_END_PATTERN.search(data, position, position + 100_000)
                        if not next_paragraph:
                            break  # what follows the document is not part of it
                        next_paragraph_position = next_paragraph.start()
                if position - reported_position > 1_000_000:
                    reported_position = position
                    progress.report(position, len(data))
            elif kind == _TOKEN_HEX_BYTE:
                if self.skip_count:
                    self.skip_count -= 1
                else:
                    self.pending_bytes.append(int(token[kind], 16))
            elif kind == _TOKEN_SYMBOL:
                self.read_symbol(token[kind])
        is_cut_off = bool(self.open_groups)
        while self.open_groups:
            self.close_group()
        return is_cut_off

    def read_symbol(self, symbol):
        """Handle a backslash with the sign behind it."""
        if symbol == b"*":
            # It means something only at the start of a group.
            self.is_optional_group = self.data[self.position - 3:self.position - 2] in b"{\r\n"
        elif symbol in b"\\{}":  # also the second byte of a Japanese or Chinese character
            self.pending_bytes += b"" if self.skip_count else symbol
            self.skip_count = max(0, self.skip_count - 1)
        elif symbol in _CHARACTER_BY_SYMBOL:
            self.append_text(_CHARACTER_BY_SYMBOL[symbol])
        elif symbol in b"\r\n":
            self.end_paragraph()

    def close_group(self):
        """Do what waits for the end of the group, and go back to the properties from before it."""
        character_properties, paragraph_properties, fallback_length, end_action = self.open_groups.pop()
        if end_action or character_properties is not self.character_properties:
            self.add_pending_text()
        if end_action:
            end_action()
        self.character_properties, self.paragraph_properties = character_properties, paragraph_properties
        self.fallback_length = fallback_length

    def skip_group(self, *_):
        """Pass over the rest of the group; return what stands in it."""
        if self.too_deep_group_count or len(self.open_groups) < 2:  # not a group of its own: a damaged file
            return b""
        start, end = self.position, _find_group_end(self.data, self.position)
        self.position = end
        return self.data[start:end]

    def run_at_group_end(self, action):
        """Call ``action`` when this group ends; returns False when that is not possible."""
        if self.open_groups and not self.too_deep_group_count and self.open_groups[-1][_GROUP_END_ACTION] is None:
            self.open_groups[-1][_GROUP_END_ACTION] = action
            return True
        return False

    # Text -------------------------------------------------------------------------------------------------------------

    def append_text(self, text):
        """Put text behind the bytes that were read before it."""
        self.decode_bytes()
        self.pending_texts.append(text)

    def decode_bytes(self):
        if self.pending_bytes:
            codec = self.font_codec(self.character_properties.get("font", self.default_font))
            self.pending_texts.append(self.pending_bytes.decode(codec, "replace"))
            self.pending_bytes.clear()

    def font_codec(self, number):
        return self.fonts[number][2] if number in self.fonts else self.codec

    def font(self, index):
        """(name, character set)"""
        return self.fonts.get(index, ("", 0))[:2]

    def add_pending_text(self):
        """Put the text read so far into the paragraph, in the format it has."""
        self.decode_bytes()
        if self.pending_texts:
            text = CONTROL_CHARACTERS.sub("", "".join(self.pending_texts)).replace("\ufeff", "")
            self.pending_texts.clear()
            self.add_run(text)

    def add_run(self, text, html=None):
        """Put text into the equation or paragraph that is being read; ``html`` as for add_text."""
        formatting, equation_node = self.current_formatting(), self.character_properties.get("math")
        if equation_node is not None:
            self.add_equation_text(equation_node, text)
        elif formatting["left out"]:
            if text.strip() and not self.side_text:
                self.warnings.append(DELETIONS_WARNING if formatting["deleted"] else HIDDEN_TEXT_WARNING)
        else:
            self.add_text(self.current_paragraph(), formatting, text, html)

    def current_paragraph(self):
        """The paragraph that is being read."""
        if self.story.paragraph is None:
            self.paragraph_count += 1
            self.story.paragraph = Paragraph(text_range=(self.paragraph_count, self.paragraph_count + 1))
        return self.story.paragraph

    def current_formatting(self):
        """The character properties as DocumentWriter has them: "bold" is only what the paragraph style does not say."""
        properties, style_number = self.character_properties, self.paragraph_properties.get("s", 0)
        cached_properties, cached_style_number, formatting = self.formatting_cache
        if cached_properties is properties and cached_style_number == style_number:
            return formatting
        paragraph_style = self.styles.get(("s", style_number), {})
        character_style_name = self.styles.get(("cs", properties.get("cs")), {}).get("name", "")
        is_bold, is_italic = bool(properties.get("bold")), bool(properties.get("italic"))
        is_hidden = properties.get("hidden", 0) and not self.options.include_hidden
        formatting = {
            "bold": is_bold and not paragraph_style.get("b"), "heavy": is_bold,
            "italic": is_italic and not paragraph_style.get("i"), "script": properties.get("script", 0),
            "strike": properties.get("strike", 0), "font": properties.get("font", self.default_font),
            "coded": bool(CODE_STYLE_PATTERN.fullmatch(character_style_name)),
            "deleted": properties.get("deleted", 0), "left out": bool(properties.get("deleted") or is_hidden)}
        self.formatting_cache = properties, style_number, formatting
        return formatting

    def add_text(self, paragraph, formatting, text, html=None, is_unicode=False):
        """Add text to the paragraph, and to the comments that refer to it."""
        span_count = len(paragraph.spans)
        super().add_text(paragraph, formatting, text, html, is_unicode)
        if self.open_comment_ranges and not self.side_text and len(paragraph.spans) > span_count:
            for key in self.open_comment_ranges:
                self.commented_texts_by_key[key].append(paragraph.spans[-1].text)

    # Actions of control words -----------------------------------------------------------------------------------------
    # Each gets the value that stands beside it in _ACTION_BY_WORD, and the number behind the word or None. Those that
    # need neither take them as *_. The sections below hold more of them.

    def add_symbol(self, text, _):
        self.append_text(text)

    def add_unicode_character(self, _, number):
        self.append_text(_unicode_character(number or 0))
        self.skip_count = self.fallback_length

    def set_fallback_length(self, _, number):
        self.fallback_length = max(0, min(number if number is not None else 1, 100))

    def set_character_property(self, name, value):
        if self.character_properties.get(name) != value:
            self.add_pending_text()
            self.character_properties = {**self.character_properties, name: value}

    def toggle_character_property(self, name, number):
        self.set_character_property(name, int(number != 0))

    def set_script(self, script, _):
        """1 for superscript, 2 for subscript, 0 for neither."""
        self.set_character_property("script", script)

    def set_character_number(self, name, number):
        self.set_character_property(name, number or 0)

    def reset_character_properties(self, *_):
        self.add_pending_text()
        self.character_properties = {
            name: value for name, value in self.character_properties.items() if name in _KEPT_BY_PLAIN}

    def set_paragraph_property(self, name, number):
        value = _DEFAULT_BY_PARAGRAPH_WORD[name] if number is None else number
        self.paragraph_properties = {**self.paragraph_properties, name: value}

    def reset_paragraph_properties(self, *_):
        self.paragraph_properties = {}

    def break_line(self, *_):
        self.add_pending_text()
        self.add_run("\n", "<br>")

    def handle_paragraph_mark(self, *_):
        self.end_paragraph()

    def end_section(self, *_):
        self.add_pending_text()
        if self.story.paragraph is not None:
            self.end_paragraph()

    def skip_binary_data(self, _, size):
        self.position += max(0, size or 0)

    def set_code_page(self, code_page, number):
        self.codec = _code_page_to_codec(code_page or number) or self.codec

    def set_default_font(self, _, number):
        self.default_font = number or 0

    # Paragraphs and tables --------------------------------------------------------------------------------------------

    def end_paragraph(self, cell_depth=0):
        """Close the paragraph; ``cell_depth`` is the depth of the table whose cell ends with it."""
        self.add_pending_text()
        story, properties, formatting = self.story, self.paragraph_properties, self.current_formatting()
        depth = cell_depth or (max(1, properties.get("itap", 1)) if properties.get("intbl") else 0)
        depth, paragraph = min(depth, _MAX_NESTED_TABLES), self.current_paragraph()
        is_drop_cap = properties.get("dropcapli") and 0 < len(paragraph.text.strip()) < 4
        if not cell_depth and (formatting["left out"] or is_drop_cap):
            return  # without its mark it runs on into the next paragraph
        self.describe_paragraph(paragraph)
        paragraph.place = "cell" if depth else self.place
        story.paragraph = None
        self.move_to_table_depth(depth)
        if paragraph.text.strip():
            self.label_paragraph(paragraph)
        story.list_label = None
        table = story.tables[-1]
        if not cell_depth or paragraph.spans or paragraph.blocks_after or paragraph.anchors:
            table.blocks.append(paragraph)
        if cell_depth:
            table.cells.append(table.blocks)
            table.blocks = []

    def describe_paragraph(self, paragraph):
        """Give a paragraph its style and properties, under the names that DocumentWriter uses."""
        properties = self.paragraph_properties
        style = self.styles.get(("s", properties.get("s", 0)), {})
        paragraph.style_name = style.get("name", "")
        paragraph.properties = {
            "list": properties.get("ls", 0), "level": max(0, properties.get("ilvl", 0)),
            "outline": properties.get("outlinelevel", style.get("outlinelevel", 9)),
            "align": properties.get("qc", style.get("qc", 0))}
        if self.story.list_label is not None or properties.get("pn"):
            # For number_without_list_table.
            paragraph.properties["auto level"] = self.story.list_label, properties.get("pn", {})

    def label_paragraph(self, paragraph):
        """Set the list label: the one that Word showed, also in formats that format_list_number does not know."""
        shown_label = self.story.list_label
        self.set_list_label(paragraph)
        if not paragraph.list_item:
            return
        kind, label, level, list_number = paragraph.list_item
        if kind == "ordered" and (shown_label or "pnlvlblt" in self.paragraph_properties.get("pn", {})):
            has_number = shown_label and not _is_bullet(shown_label)
            kind, label = ("ordered", shown_label) if has_number else ("bullet", "")
            paragraph.list_item = kind, label, level, list_number

    def move_to_table_depth(self, depth):
        """Close the tables that are deeper, or open new ones inside each other."""
        tables = self.story.tables
        while len(tables) > depth + 1:
            table = self.close_table(tables.pop())
            tables[-1].blocks.append(table)
        while len(tables) < depth + 1:
            self.count_cells(1)
            tables.append(Table())

    def find_table_depth(self, word_depth):
        """The depth of the table that a word means: 1 for \\cell and \\row; those of nested tables rely on \\itap."""
        return max(word_depth, self.paragraph_properties.get("itap", 1)) if word_depth > 1 else 1

    def end_cell(self, word_depth, _):
        self.end_paragraph(self.find_table_depth(word_depth))

    def end_row(self, word_depth, _):
        depth = min(self.find_table_depth(word_depth), _MAX_NESTED_TABLES)
        self.add_pending_text()
        story = self.story
        if len(story.tables) <= depth:
            return
        self.move_to_table_depth(depth)
        table = story.tables[depth]
        if story.paragraph is not None and story.paragraph.spans:  # text after the last cell
            self.end_paragraph(depth)
        story.paragraph = None
        if table.cells:
            table.cells[-1] += table.blocks
            self.count_cells(len(table.cells))
            table.rows.append((self.row_properties_by_depth.get(depth, {}), table.cells))
        table.cells, table.blocks = [], []

    def begin_row(self, *_):
        """Begin the description of a row; "cells" holds (right edge, merged to the left, vertical merge)."""
        depth = self.paragraph_properties.get("itap", 1) if self.character_properties.get("nested row") else 1
        # TextEdit writes the depth directly in front of the row.
        text_before = self.data[max(0, self.position - 20):self.position]
        depth_before = re.search(rb"\\itap(\d)\s*\\trowd ?$", text_before)
        if depth_before:
            depth = int(depth_before[1])
        self.row_properties = self.row_properties_by_depth[depth] = {"left": 0, "header": 0, "cells": []}
        self.cell_merge = [0, 0]

    def set_row_property(self, name, number):
        if self.row_properties_by_depth:
            self.row_properties[name] = 1 if number is None else number

    def set_cell_merge(self, place_and_value, _):
        place, value = place_and_value
        self.cell_merge[place] = value

    def add_cell_edge(self, _, right_edge):
        if self.row_properties_by_depth:
            self.row_properties["cells"].append((right_edge or 0, *self.cell_merge))
        self.cell_merge = [0, 0]

    def row_cells(self, properties, cells):
        """[(blocks, left edge, right edge, vertical merge)]: 0 none, 1 goes on from above, 3 starts."""
        found, left, descriptions = [], properties.get("left", 0), properties.get("cells", [])
        right_edges = [right for right, _, _ in descriptions[:len(cells)]]
        has_rising_edges = all(right > start for right, start in zip(right_edges, [left, *right_edges]))
        for index, blocks in enumerate(without_empty_paragraphs(cells)):
            if index < len(descriptions):
                right, is_merged_to_left, vertical_merge = descriptions[index]
            else:
                right, is_merged_to_left, vertical_merge = left + _DEFAULT_CELL_WIDTH_TWIPS, 0, 0
            if not has_rising_edges or right <= left:
                right = left + _DEFAULT_CELL_WIDTH_TWIPS
            if is_merged_to_left and found:
                left_blocks, first_edge, _, left_vertical_merge = found[-1]
                found[-1] = left_blocks + blocks, first_edge, right, left_vertical_merge
            else:
                found.append((blocks, left, right, vertical_merge))
            left = right
        return found

    # Stories: notes, text boxes, headers, labels and comments ---------------------------------------------------------

    def open_story(self, store_blocks, place="", side_text=False):
        """Read the rest of this group on its own, then call store_blocks(story, its blocks).

        ``place`` and ``side_text`` are those of DocumentWriter while the story is read.
        """
        self.add_pending_text()
        if self.open_story_count >= _MAX_NESTED_STORIES:
            return
        outer_story, outer_fields, outer_place, outer_side_text = self.story, self.fields, self.place, self.side_text
        outer_properties = self.character_properties, self.paragraph_properties

        def end_story():
            if self.story.paragraph is not None:
                self.character_properties = {}
                self.end_paragraph()
            self.move_to_table_depth(0)
            story, self.open_story_count = self.story, self.open_story_count - 1
            self.story, self.fields = outer_story, outer_fields
            self.place, self.side_text = outer_place, outer_side_text
            self.character_properties, self.paragraph_properties = outer_properties
            store_blocks(story, story.tables[0].blocks)
        if self.run_at_group_end(end_story):
            self.open_story_count += 1
            self.story, self.fields, self.place = _Story(), [], place
            self.side_text = self.side_text or side_text
            self.character_properties, self.paragraph_properties = {}, {}

    def read_note(self, *_):
        if self.current_formatting()["left out"] or self.side_text:
            self.skip_group()
            return

        def store_note(story, blocks):
            kind = "endnote" if story.is_endnote else "footnote"
            index = sum(other_kind == kind for other_kind, _ in self.note_blocks_by_key)
            self.note_blocks_by_key[kind, index] = blocks
            paragraph, formatting = self.current_paragraph(), {**self.current_formatting(), "script": 0}
            self.add_text(paragraph, formatting, "", self.add_note_reference(kind, index))
        self.open_story(store_note, "note")

    def mark_as_endnote(self, *_):
        self.story.is_endnote = True

    def note_blocks(self, kind, index):
        return self.note_blocks_by_key[kind, index]

    def read_text_box(self, *_):
        self.shape_properties = {**self.shape_properties, "text box": True}

        def store_text_box(_, blocks):
            self.current_paragraph().blocks_after.extend(blocks + self.build_shape_link())
        self.open_story(store_text_box, self.place or "box")

    def build_shape_link(self):
        """[a line with the address that a click on the shape opens], or [] without one."""
        link_target = re.search(rb"\\hlsrc ([^{}]*)\}", self.shape_properties.pop("pihlShape", b""))
        address = _group_text(link_target[1], self.codec).strip() if link_target else ""
        if self.current_formatting()["left out"] or not re.match("(?:https?|mailto):", address, re.I):
            return []
        line, outer_fields = Paragraph(), self.fields
        self.fields = [Field(True, link=self.link(f'HYPERLINK "{address}"'), in_result=True)]
        self.add_text(line, self.current_formatting(), address)
        self.fields = outer_fields
        return [line]

    def read_header_or_footer(self, is_footer, _):
        def store_header_or_footer(_, blocks):
            self.headers_and_footers.append((is_footer, blocks))
        self.open_story(store_header_or_footer, "edge", HEADER_OR_FOOTER)

    def header_parts(self):
        """The blocks of all headers, then of all footers."""
        headers = [blocks for is_footer, blocks in self.headers_and_footers if not is_footer]
        return headers + [blocks for is_footer, blocks in self.headers_and_footers if is_footer]

    def read_list_label(self, *_):
        if self.html_parts is not None:  # the web page has lists of its own
            self.skip_group()
            return

        def store_list_label(_, blocks):
            label = "".join(paragraph.text for paragraph in all_paragraphs(blocks))
            self.story.list_label = " ".join(label.split())
        self.open_story(store_list_label, "label", True)

    def read_comment(self, *_):
        author, self.comment_author_name, self.comment_reference = self.comment_author_name, "", None

        def store_comment(_, blocks):
            paragraphs = all_paragraphs(blocks)
            text = " ".join(" ".join(paragraph.text_with_addresses.split()) for paragraph in paragraphs).strip()
            if text:
                self.comments.append((self.comment_reference, author, text))
        self.open_story(store_comment, "comment", True)

    def read_comment_author(self, *_):
        self.comment_author_name = _group_text(self.skip_group(), self.codec).strip()

    def read_comment_mark(self, kind, _):
        """The key of a comment: in the comment itself, or where the text that it refers to starts or ends."""
        key = _group_text(self.skip_group()).strip()
        self.add_pending_text()
        if kind == "reference":
            self.comment_reference = key
        elif kind == "end":
            self.open_comment_ranges.discard(key)
        elif len(self.open_comment_ranges) < _MAX_OPEN_COMMENT_RANGES and key not in self.commented_texts_by_key:
            self.open_comment_ranges.add(key)
            self.commented_texts_by_key[key] = []

    def comment_lines(self):
        """Comments with the text they refer to and their author."""
        lines = []
        for key, author, text in self.comments:
            commented_text = " ".join("".join(self.commented_texts_by_key.get(key, ())).split())
            introduction = f'On "{escape(commented_text, quote=False)}" ' if commented_text else ""
            introduction += f"({escape(author, quote=False)})" if author else ""
            lines.append((introduction + ": " if introduction else "") + escape(text, quote=False))
        return lines

    def read_bookmark(self, *_):
        name = _group_text(self.skip_group(), self.codec).strip()
        paragraph_number, _ = self.current_paragraph().text_range
        self.bookmark_positions.append((name, paragraph_number))

    def bookmarks(self):
        """[(name, position)] of the bookmarks."""
        return self.bookmark_positions

    # Fields -----------------------------------------------------------------------------------------------------------

    def read_field(self, *_):
        self.add_pending_text()
        if len(self.fields) >= MAX_NESTED_FIELDS:
            return
        entry = Field(True)

        def end_field():
            formatting = self.current_formatting()
            # Word leaves the result of some fields empty.
            self.handle_field_mark(self.current_paragraph(), formatting, "end", entry.shown, formatting["left out"])
            linked_picture = re.match(r'\s*INCLUDEPICTURE\s+(?:"([^"]*)"|(\S+))', entry.code, re.I)
            if linked_picture and not entry.shown and not self.side_text:
                file_name = (linked_picture[1] or linked_picture[2]).encode("utf-16-le", "replace")
                self.add_run("", self.image("", {codes.SHAPE_PICTURE_NAME: file_name}))
        if self.run_at_group_end(end_field):
            self.fields.append(entry)

    def read_field_code(self, *_):
        """The code is read like text and goes to the open field. A wrapped web page has its links in the tags."""
        if not self.fields or self.fields[-1].in_result or self.html_parts is not None:
            self.skip_group()

    def read_field_result(self, *_):
        self.add_pending_text()
        if self.fields and not self.fields[-1].in_result:
            formatting = self.current_formatting()
            self.handle_field_mark(self.current_paragraph(), formatting, "separator", True, formatting["left out"])

    def read_form_field(self, *_):
        data = self.skip_group()
        if self.fields:
            self.fields[-1].form_data = data

    def form_value(self, data):
        """What a check box or a drop-down list shows."""
        numbers = {word.decode(): int(number) for word, number in _CONTROL_WORD_PATTERN.findall(data) if number}
        state = numbers.get("ffres", _UNCHANGED_FORM_STATE)
        if state == _UNCHANGED_FORM_STATE:
            state = numbers.get("ffdefres", 0)
        if numbers.get("fftype") == _CHECK_BOX:
            return "\u2611" if state else "\u2610"
        entries = [_group_text(group.partition(b"ffl")[2], self.codec).strip()
                   for outer_group in _child_groups(data) for group in _child_groups(outer_group)
                   if re.match(rb"\\\*\\ffl\b", group)]
        return entries[state] if 0 <= state < len(entries) else ""

    # Pictures, drawings and objects -----------------------------------------------------------------------------------

    def read_picture_group(self, *_):
        data = self.skip_group()
        self.add_pending_text()
        is_shown = self.side_text in {False, HEADER_OR_FOOTER} and not self.current_formatting()["left out"]
        if data and is_shown:
            self.add_run("", self.read_or_default(lambda: self.convert_picture(data), ""))

    def convert_picture(self, data, shape_properties=None):
        """An <img> for the contents of a \\pict group; ``shape_properties`` are those of the shape around it."""
        words, own_properties, picture = self.parse_picture_group(data)
        if not picture:  # such as a horizontal line
            return ""
        if "wmetafile" in words and not picture.startswith(_WMF_SIZE_HEADER_SIGNATURE):
            width, height = (max(1, words.get(word, 0) or _TWIPS_PER_INCH) for word in ("picwgoal", "pichgoal"))
            picture = with_wmf_size_header(picture, width, height)
        name = self.save_picture(picture)
        if self.character_properties.get("new picture"):
            self.is_new_picture_shown = bool(name)
        return self.image(name, self.doc_shape_properties({**own_properties, **(shape_properties or {})}))

    def parse_picture_group(self, data):
        """({control word: number}, shape properties, bytes of the picture) in the contents of a \\pict group."""
        words, shape_properties, picture_parts, position = {}, {}, [], 0
        while match := _PICTURE_TOKEN_PATTERN.match(data, position):
            position = match.end()
            binary_size, word, number, brace, digits = match.groups()
            if binary_size:
                picture_parts.append(data[position:position + int(binary_size)])
                position += int(binary_size)
            elif word:
                words[word.decode()] = int(number or 1)
            elif brace:
                end = _find_group_end(data, position)
                if data.startswith(b"\\*\\picprop", position):
                    for name, value in map(self.parse_shape_property, _child_groups(data[position:end])):
                        shape_properties.setdefault(name, value)
                position = end + 1
            elif digits:
                picture_parts.append(_hex_to_bytes(digits))
        return words, shape_properties, b"".join(picture_parts)

    @staticmethod
    def doc_shape_properties(shape_properties):
        """The description and the file name of a shape under their numbers in a .doc file, as ``image`` needs them."""
        return {number: _group_text(shape_properties[name]).encode("utf-16-le", "replace")
                for number, name in ((codes.SHAPE_DESCRIPTION, "wzDescription"), (codes.SHAPE_PICTURE_NAME, "pibName"))
                if shape_properties.get(name)}

    @staticmethod
    def parse_shape_property(data):
        """Name and value in the contents of an \\sp group."""
        name, value = "", b""
        for group in _child_groups(data):
            if group.startswith(b"\\sn"):
                name = _group_text(group)
            elif group.startswith(b"\\sv"):
                value = group[3:].removeprefix(b" ")
        return name, value

    def read_shape_property(self, *_):
        name, value = self.parse_shape_property(self.skip_group())
        if name in _READ_SHAPE_PROPERTIES:
            self.shape_properties[name] = value

    def read_shape(self, *_):
        """A text box, WordArt, a picture or a drawing; its properties are read before its end."""
        self.add_pending_text()
        outer_properties = self.shape_properties

        def end_shape():
            link, properties = self.build_shape_link(), self.shape_properties
            self.shape_properties = outer_properties
            self.add_shape(properties, link)
        if self.run_at_group_end(end_shape):
            self.shape_properties = {}

    def add_shape(self, properties, link):
        """Put into the paragraph what a shape shows. ``link`` comes after it; a text box is there already."""
        self.is_shape_shown = bool(properties.keys() & {"text box", "gtextUNICODE", "pib", "pibName"})
        if properties.get("gtextUNICODE"):  # WordArt, also as a watermark
            self.add_run(" ".join(_group_text(properties["gtextUNICODE"], self.codec).split()))
        if self.side_text not in {False, HEADER_OR_FOOTER}:
            return
        if b"\\pict" in properties.get("pib", b""):
            picture = next((group for group in _child_groups(properties["pib"]) if b"\\pict" in group[:20]), b"")
            self.add_run("", self.read_or_default(lambda: self.convert_picture(picture, properties), ""))
        elif properties.get("pibName"):
            self.add_run("", self.image("", self.doc_shape_properties(properties)))
        elif not properties.keys() & {"text box", "gtextUNICODE"}:
            self.add_run(self.drawing_description(self.doc_shape_properties(properties)))
        self.current_paragraph().blocks_after.extend(link)

    def read_shape_copy(self, *_):
        """The copy of a shape for old readers; its words count where the shape itself has none."""
        if not self.is_shape_shown:
            end = _find_group_end(self.data, self.position)
            if b"\\dptxbxtext" in self.data[self.position:end]:
                return
        self.skip_group()

    def begin_new_picture(self, *_):
        """\\shppict: a copy for old readers follows in \\nonshppict."""
        self.is_new_picture_shown = False
        self.character_properties = {**self.character_properties, "new picture": 1}

    def read_old_picture(self, *_):
        if self.is_new_picture_shown:
            self.skip_group()
        self.is_new_picture_shown = False

    def read_object(self, *_):
        """An embedded or linked object: its program, its data, then a picture or text that shows it."""
        self.add_pending_text()
        self.object_program, self.is_object_converted = "", False

        def end_object():
            if self.object_program and not self.side_text:
                self.add_run(f"[Embedded object: {self.object_program}]")
            self.object_program = ""
        self.run_at_group_end(end_object)

    def read_object_class(self, *_):
        self.object_program = _group_text(self.skip_group(), self.codec).strip()

    def read_object_data(self, *_):
        data = self.skip_group()
        self.add_pending_text()
        formatting = self.current_formatting()
        if self.side_text or formatting["left out"]:
            return
        outer_place = self.place
        self.place = outer_place or ("cell" if self.paragraph_properties.get("intbl") else "")
        self.is_object_converted = self.read_or_default(lambda: self.embed_object(data, formatting), False)
        self.place = outer_place
        if self.is_object_converted:
            self.object_program = ""
        elif not PICTURE_PROGRAM_PATTERN.search(self.object_program):
            self.warnings.append(NOT_CONVERTED_WARNING)

    def embed_object(self, data, formatting):
        """Convert the file in an \\objdata group; False when that is not possible."""
        try:
            self.objects = _EmbeddedObject(_hex_to_bytes(data))
        except (ValueError, struct.error, OSError):
            return False
        return self.embed(self.current_paragraph(), formatting, 0)

    def read_object_result(self, *_):
        """What shows an object in the text; the name of its program stands in for a result without content."""
        if self.is_object_converted:
            self.skip_group()
            return
        self.add_pending_text()
        program, self.object_program = self.object_program, ""
        paragraph = self.current_paragraph()
        span_count = len(paragraph.spans)

        def end_object_result():
            self.add_pending_text()
            is_same_paragraph = self.story.paragraph is paragraph
            if is_same_paragraph and len(paragraph.spans) == span_count and not paragraph.blocks_after:
                self.object_program = program
        self.run_at_group_end(end_object_result)

    # Equations --------------------------------------------------------------------------------------------------------

    def read_equation_element(self, name, _):
        """Build the XML of Office for an equation; each group of it is one element."""
        self.add_pending_text()
        parent, outer_properties = self.character_properties.get("math"), self.character_properties
        if parent is not None:
            depth = outer_properties["math depth"] + 1
            node = etree.SubElement(parent, math_tag(name)) if depth < _MAX_EQUATION_DEPTH else parent
            self.character_properties = {**outer_properties, "math": node, "math depth": depth}
            return
        if not name.startswith("oMath") or self.side_text or self.current_formatting()["left out"]:
            return
        node = etree.Element(math_tag(name))

        def end_equation():
            self.character_properties = outer_properties
            markdown, _ = equation_markdown(node)
            if self.paragraph_properties.get("intbl"):
                markdown = markdown.replace("|", "\\vert ")
            token = new_placeholder_block()
            self.markdown_by_token[token] = markdown
            self.add_run("", token)
        if self.run_at_group_end(end_equation):
            self.character_properties = {**outer_properties, "math": node, "math depth": 1}

    @staticmethod
    def add_equation_text(node, text):
        """Put text into an element of an equation: into a run, or as the value of a property."""
        parent = node.getparent()
        if parent is not None and parent.tag.endswith("Pr"):
            node.set(math_tag("val"), node.get(math_tag("val"), "") + text.strip())
        elif node.tag == math_tag("r"):
            etree.SubElement(node, math_tag("t")).text = text.replace("\n", " ")

    # Tables of the file: fonts, styles, lists -------------------------------------------------------------------------

    def read_font_table(self, *_):
        data = self.skip_group()
        for entry in list(_child_groups(data)) or data.split(b";"):
            numbers = {word: int(number) for word, number in _CONTROL_WORD_PATTERN.findall(entry) if number}
            if b"f" in numbers:
                charset = numbers.get(b"fcharset")
                codec = _find_font_codec(charset, numbers.get(b"cpg")) or self.codec
                name = _group_text(entry, codec).split(";")[0].strip()
                self.fonts[numbers[b"f"]] = name, charset or 0, codec

    def read_style_sheet(self, *_):
        for entry in _child_groups(self.skip_group()):
            if entry.startswith((b"\\*\\ds", b"\\*\\ts")):  # the style of a section or a table
                continue
            words = _control_words(entry)
            kind = "cs" if "cs" in words else "s"
            names = _group_text(entry.removeprefix(b"\\*"), self.codec).split(";")[0]
            words["name"] = names.split(",")[0].strip().lower()
            self.styles[kind, words.get(kind, 0)] = words

    def read_list_table(self, *_):
        for entry in _child_groups(self.skip_group()):
            levels = [self.parse_list_level(group) for group in _child_groups(entry)
                      if group.startswith(b"\\listlevel")]
            list_ids = re.findall(rb"\\listid(-?\d+)", entry)
            if list_ids:
                self.levels_by_list_id[int(list_ids[-1])] = dict(enumerate(levels[:9]))

    def parse_list_level(self, data):
        """The ListLevel in the contents of a \\listlevel group."""
        words = _control_words(data)
        # The label behind its length; the characters 0 to 8 in it stand for the numbers of the levels.
        level_text = next((_group_text(group, self.codec) for group in _child_groups(data)
                           if group.startswith(b"\\leveltext")), "")
        template = ""
        if level_text:
            label = level_text[1:1 + ord(level_text[0])]
            template = "".join(f"%{ord(char) + 1}" if char < "\t" else char for char in label)
        format_number, start = words.get("levelnfc", 0), words.get("levelstartat", 1)
        number_format = "decimal"
        if format_number == _NO_LIST_LABEL:
            number_format = "none"
        elif 0 <= format_number < len(LIST_NUMBER_FORMATS):
            number_format = LIST_NUMBER_FORMATS[format_number]
        return ListLevel(start if 0 <= start < 0x8000 else 0, number_format, template,
                         restart=0 if words.get("levelnorestart") else None, is_legal=bool(words.get("levellegal")))

    def read_list_override_table(self, *_):
        """The lists of the document: each refers to one of the list table, and may change its levels."""
        for entry in _child_groups(self.skip_group()):
            list_id, list_number = re.search(rb"\\listid(-?\d+)", entry), re.search(rb"\\ls(\d+)", entry)
            if not list_id or not list_number:
                continue
            levels, start_by_level = dict(self.levels_by_list_id.get(int(list_id[1]), {})), {}
            level_overrides = (group for group in _child_groups(entry) if group.startswith(b"\\lfolevel"))
            for index, level_override in enumerate(level_overrides):
                for group in _child_groups(level_override):
                    if group.startswith(b"\\listlevel"):
                        levels[index] = self.parse_list_level(group)
                if b"\\listoverridestartat" in level_override:
                    start = re.search(rb"\\levelstartat(\d{1,5})", level_override)
                    start_by_level[index] = int(start[1]) if start else 1
            self.numbering.lists_by_id[int(list_number[1])] = int(list_id[1]), levels, start_by_level

    def read_old_list_format(self, *_):
        """The \\pn group of Word 6, which describes the label of one paragraph."""
        data = self.skip_group()
        words = _control_words(data)
        for group in _child_groups(data):
            if group.startswith(b"\\pntxtb"):
                words["text before"] = _group_text(group, self.codec)
            if group.startswith(b"\\pntxta"):
                words["text after"] = _group_text(group, self.codec)
        if self.open_groups:  # it belongs to the paragraph around the group
            group = self.open_groups[-1]
            group[_GROUP_PARAGRAPH_PROPERTIES] = {**group[_GROUP_PARAGRAPH_PROPERTIES], "pn": words}

    def number_without_list_table(self, paragraph, kind, counts_before):
        """Labels of lists without a list table: as the file shows them, else counted.

        ``kind`` is (the label in the file or None, the words of the \\pn group). ``counts_before`` is {level: number}
        of the paragraph before, or None.
        """
        label, words = kind
        if "pnlvlcont" in words:  # a paragraph that is passed over
            self.automatic_counts = counts_before
            return
        level = min(max(words.get("pnlvl", 1) - 1, 0), 8) if words else min(paragraph.properties["level"], 8)
        if "pnlvlblt" in words or label and _is_bullet(label):
            paragraph.list_item = "bullet", "", level, "automatic"
        elif label or words:
            counts = {key: value for key, value in (counts_before or {}).items() if key <= level}
            count = counts[level] + 1 if level in counts else words.get("pnstart", 1)
            self.automatic_counts = {**counts, level: count}
            if not label:
                number_format = next(
                    (_NUMBER_FORMAT_BY_WORD[word] for word in words if word in _NUMBER_FORMAT_BY_WORD), "decimal")
                number = format_list_number(count, number_format)
                label = words.get("text before", "") + number + words.get("text after", "")
            paragraph.list_item = "ordered", label, level, "automatic"

    # Other groups, and the whole document -----------------------------------------------------------------------------

    def mark_as_nested_row(self, *_):
        self.character_properties = {**self.character_properties, "nested row": 1}

    def skip_old_copy(self, *_):
        """\\upr: the same text for old readers, then in Unicode."""
        start = self.data.find(b"{", self.position, self.position + 100)
        if start >= 0:
            self.position = _find_group_end(self.data, start + 1) + 1

    def read_html_tag(self, *_):
        """Keep the tags of a wrapped web page, also where the text around them is not part of it."""
        if self.html_parts is None:
            self.skip_group()
        else:
            self.add_pending_text()
            self.character_properties = {}

    def read_as_text(self, *_):
        """A group whose text is part of the text around it."""

    def convert(self):
        """The HTML blocks of the document."""
        is_cut_off = self.read()
        self.add_pending_text()
        if self.story.paragraph is not None:
            self.end_paragraph()
        self.move_to_table_depth(0)
        blocks = self.story.tables[0].blocks
        if is_cut_off:
            if not any(True for _ in all_paragraphs(blocks)):
                raise UnsupportedSource(DAMAGED_MESSAGE)
            self.warnings.append(_CUT_OFF_WARNING)
        return self.write_document(blocks)


# {control word: (method, its first argument)}. Words that are not here change nothing in the page; their text is read,
# unless they stand behind \*.
_ACTION_BY_WORD = {
    # Characters
    **{word: (_RtfReader.add_symbol, character) for word, character in _CHARACTER_BY_WORD.items()},
    "u": (_RtfReader.add_unicode_character, None),
    "uc": (_RtfReader.set_fallback_length, None),
    "line": (_RtfReader.break_line, None),
    "page": (_RtfReader.break_line, None),
    "column": (_RtfReader.break_line, None),
    "bin": (_RtfReader.skip_binary_data, None),
    # Code page of the file, default font
    "ansicpg": (_RtfReader.set_code_page, None),
    "mac": (_RtfReader.set_code_page, 10000),
    "pc": (_RtfReader.set_code_page, 437),
    "pca": (_RtfReader.set_code_page, 850),
    "deff": (_RtfReader.set_default_font, None),
    # Character properties: font, character style, superscript and subscript
    **{word: (_RtfReader.toggle_character_property, name) for word, name in _PROPERTY_BY_TOGGLE_WORD.items()},
    "f": (_RtfReader.set_character_number, "font"),
    "cs": (_RtfReader.set_character_number, "cs"),
    "super": (_RtfReader.set_script, 1),
    "sub": (_RtfReader.set_script, 2),
    "nosupersub": (_RtfReader.set_script, 0),
    "plain": (_RtfReader.reset_character_properties, None),
    # Paragraphs and sections
    **{word: (_RtfReader.set_paragraph_property, word) for word in _DEFAULT_BY_PARAGRAPH_WORD},
    "pard": (_RtfReader.reset_paragraph_properties, None),
    "par": (_RtfReader.handle_paragraph_mark, None),
    "sect": (_RtfReader.end_section, None),
    # Tables: the end of cells and rows, and the description of a row with its cells
    "cell": (_RtfReader.end_cell, 1),
    "nestcell": (_RtfReader.end_cell, 2),
    "row": (_RtfReader.end_row, 1),
    "nestrow": (_RtfReader.end_row, 2),
    "nesttableprops": (_RtfReader.mark_as_nested_row, None),
    "trowd": (_RtfReader.begin_row, None),
    "trleft": (_RtfReader.set_row_property, "left"),
    "trhdr": (_RtfReader.set_row_property, "header"),
    "clmrg": (_RtfReader.set_cell_merge, (_MERGED_TO_LEFT, 1)),
    "clvmgf": (_RtfReader.set_cell_merge, (_VERTICAL_MERGE, _MERGE_STARTS)),
    "clvmrg": (_RtfReader.set_cell_merge, (_VERTICAL_MERGE, _MERGE_GOES_ON)),
    "cellx": (_RtfReader.add_cell_edge, None),
    # Notes, text boxes, headers and footers of all, left, right and first pages
    "footnote": (_RtfReader.read_note, None),
    "ftnalt": (_RtfReader.mark_as_endnote, None),
    "shptxt": (_RtfReader.read_text_box, None),
    "dptxbxtext": (_RtfReader.read_text_box, None),
    "do": (_RtfReader.read_as_text, None),  # a drawing of Word 6
    **{f"header{pages}": (_RtfReader.read_header_or_footer, False) for pages in ("", "l", "r", "f")},
    **{f"footer{pages}": (_RtfReader.read_header_or_footer, True) for pages in ("", "l", "r", "f")},
    # Comments: text, author, initials, key, and the text that they refer to
    "annotation": (_RtfReader.read_comment, None),
    "atnauthor": (_RtfReader.read_comment_author, None),
    "atnid": (_RtfReader.skip_group, None),
    "atnref": (_RtfReader.read_comment_mark, "reference"),
    "atrfstart": (_RtfReader.read_comment_mark, "start"),
    "atrfend": (_RtfReader.read_comment_mark, "end"),
    # Bookmarks and fields
    "bkmkstart": (_RtfReader.read_bookmark, None),
    "bkmkend": (_RtfReader.skip_group, None),
    "field": (_RtfReader.read_field, None),
    "fldinst": (_RtfReader.read_field_code, None),
    "fldrslt": (_RtfReader.read_field_result, None),
    "formfield": (_RtfReader.read_form_field, None),
    "datafield": (_RtfReader.skip_group, None),
    # Pictures, shapes and embedded objects
    "pict": (_RtfReader.read_picture_group, None),
    "shppict": (_RtfReader.begin_new_picture, None),
    "nonshppict": (_RtfReader.read_old_picture, None),
    "shpinst": (_RtfReader.read_shape, None),
    "shprslt": (_RtfReader.read_shape_copy, None),
    "sp": (_RtfReader.read_shape_property, None),
    "object": (_RtfReader.read_object, None),
    "objclass": (_RtfReader.read_object_class, None),
    "objdata": (_RtfReader.read_object_data, None),
    "result": (_RtfReader.read_object_result, None),
    # Equations
    **{f"m{name}": (_RtfReader.read_equation_element, name) for name in _EQUATION_ELEMENTS},
    # Fonts, styles and lists; the label of a paragraph, and how Word 6 describes it
    "fonttbl": (_RtfReader.read_font_table, None),
    "stylesheet": (_RtfReader.read_style_sheet, None),
    "listtable": (_RtfReader.read_list_table, None),
    "listoverridetable": (_RtfReader.read_list_override_table, None),
    "listtext": (_RtfReader.read_list_label, None),
    "pntext": (_RtfReader.read_list_label, None),
    "pn": (_RtfReader.read_old_list_format, None),
    # Text twice, for old readers and in Unicode; tags of a wrapped web page; groups that are not read
    "upr": (_RtfReader.skip_old_copy, None),
    "ud": (_RtfReader.read_as_text, None),
    "htmltag": (_RtfReader.read_html_tag, None),
    **{word: (_RtfReader.skip_group, None) for word in _SKIPPED_GROUPS},
}


class _WrappedHtmlReader(_RtfReader):
    """Reads the web page that Outlook and Exchange packed into Rich Text Format ([MS-OXRTFEX])."""

    def __init__(self, data):
        from ..core.options import ConversionOptions
        super().__init__(data, None, ConversionOptions())
        self.html_parts, self.side_text = [], True

    def add_run(self, text, html=None):
        if not self.character_properties.get("not html"):
            self.html_parts.append(text)

    def end_paragraph(self, cell_depth=0):
        self.add_pending_text()
        self.add_run("\n")


def extract_wrapped_html(data: bytes) -> str | None:
    """The web page inside Rich Text Format, or None when the text was not made from one."""
    if not re.search(rb"\\fromhtml1\b", data[:4096]):
        return None
    reader = _WrappedHtmlReader(data)
    reader.read()
    reader.add_pending_text()
    return "".join(reader.html_parts)


def write_rtf_page(data: bytes, folder, options):
    """Write the page of a document; returns its path, notes for the user and finished Markdown by its token."""
    start = data.find(b"{\\rtf", 0, 4096)
    if start < 0:
        raise UnsupportedSource(DAMAGED_MESSAGE)
    html = extract_wrapped_html(data[start:])
    if html is not None:
        path = folder / "document.html"
        path.write_text(html, encoding="utf-8", errors="replace")
        return path, [], {}
    document = _RtfReader(data[start:], folder, options)
    blocks = document.convert()
    return write_html_page("", blocks, folder), list(dict.fromkeys(document.warnings)), document.markdown_by_token


def rtf_to_html(source, folder, options):
    """Write the page of a file; see router._find_rewriter for what it returns."""
    return write_rtf_page(source.read_bytes(), folder, options)
