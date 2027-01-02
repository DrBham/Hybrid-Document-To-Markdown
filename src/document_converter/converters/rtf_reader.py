"""Read Rich Text Format (.rtf) into one local HTML page.

The format is Microsoft's RTF 1.9.1: control words between text, and formats that end with the group they stand in.
Paragraphs, tables and notes are those of the .doc reader, which writes the page.
"""
from codecs import lookup
from dataclasses import dataclass, field
from html import escape
import re
import struct

import olefile

from ..core import progress
from ..core.models import UnsupportedSource
from .docx_structure import CODE_STYLE_PATTERN, format_list_number, ListLevel, ListNumbering, equation_markdown, math_tag as math
from .embedded_files import NOT_CONVERTED_WARNING, PICTURE_PROGRAM_PATTERN, new_placeholder_block
from .legacy_word import (WINDOWS_CHARSETS, CONTROL_CHARACTERS, DELETIONS_WARNING, HEADER_OR_FOOTER, LIST_NUMBER_FORMATS, HIDDEN_TEXT_WARNING, MAX_NESTED_FIELDS, DocumentWriter, Field, without_empty_paragraphs, OleObjects,
                          Paragraph, all_paragraphs, with_wmf_size_header, Table)
from .office_package import DAMAGED_MESSAGE, open_compound_file
from .epub_reader import write_html_page

_TOKEN = re.compile(rb"\\([a-zA-Z]{1,32})(?:(-?\d{1,10})\d*)? ?|\\'([0-9a-fA-F]{2})|([{}])|([^\\{}\r\n\0]+)|\\(.)|[\r\n\0]+", re.S)
_BRACE = re.compile(rb"\\bin(\d{1,10}) ?|\\.|([{}])", re.S)
_PICTURE_PART = re.compile(rb"\\bin(\d{1,10}) ?|\\([a-z]+)(-?\d{1,10})? ?|(\{)|([0-9a-fA-F\s]+)|.", re.S)
_WORD = re.compile(rb"\\([a-z]+)(-?\d{1,10})?")
_NOT_HEX = bytes(set(range(256)) - set(b"0123456789abcdefABCDEF"))
_MAX_DEPTH = 5000  # groups inside each other; deeper ones keep the format around them
_MAX_LEVELS = 20  # tables inside each other
_MAX_STORIES = 8  # notes and text boxes inside each other
_MAX_EQUATION = 60  # parts of an equation inside each other
_CUT = "This file ends too early, so its last part is missing. Compare it with the original."

_SYMBOLS = {
    "tab": "\t", "emdash": "\u2014", "endash": "\u2013", "emspace": "\u2003", "enspace": "\u2002", "qmspace": "\u2005",
    "bullet": "\u2022", "lquote": "\u2018", "rquote": "\u2019", "ldblquote": "\u201c", "rdblquote": "\u201d",
    "zwj": "\u200d", "zwnj": "\u200c",
}
_ESCAPES = {b"~": "\xa0", b"_": "\u2011", b"\\": "\\", b"{": "{", b"}": "}", b"\t": "\t"}
_MORE = re.compile(rb"\\par\b|\\cell\b")
_TOGGLES = {"b": "bold", "i": "italic", "strike": "strike", "striked": "strike", "v": "hidden", "deleted": "deleted",
            "htmlrtf": "outside"}
_PLACES = {"outside", "math", "math depth", "nested", "paired"}  # kept with the formats, but not formats: \plain leaves them
_PARAGRAPH = {"s": 0, "ls": 0, "ilvl": 0, "outlinelevel": 9, "intbl": 1, "itap": 1, "dropcapli": 0, "qc": 1}
_SKIPPED = ("list listoverride colortbl filetbl rxe xe tc tcn txe ixe bxe pntxta pntxtb ftnsep ftnsepc ftncn aftnsep aftnsepc "
            "aftncn template private nonesttables background nextfile info themedata datastore latentstyles revtbl "
            "rsidtbl generator objname atndate atntime atnicn atnparent objalias objsect falt panose mmathPr").split()
_OLD_FORMATS = {"pndec": "decimal", "pnucrm": "upperRoman", "pnlcrm": "lowerRoman", "pnucltr": "upperLetter", "pnlcltr": "lowerLetter",
                "pnord": "ordinal", "pncard": "decimal", "pnordt": "ordinal"}


def _close(data, position):
    """Where the group ends that position stands in: the offset of its brace."""
    depth = 1
    while match := _BRACE.search(data, position):
        position = match.end()
        if match[1]:
            position += int(match[1])
        elif match[2]:
            depth += 1 if match[2] == b"{" else -1
            if not depth:
                return position - 1
    return len(data)


def _groups(data):
    """The contents of the groups that stand directly in this data."""
    position = 0
    while match := _BRACE.search(data, position):
        position = match.end() + int(match[1] or 0)
        if match[2] == b"{":
            end = _close(data, position)
            yield data[position:end]
            position = end + 1


def _plain(data, codec="cp1252"):
    """The text of a small group; groups in it that begin with a star are control data."""
    parts, raw, position, skip = [], bytearray(), 0, 0
    while match := _TOKEN.match(data, position):
        position = match.end()
        kind = match.lastindex
        if kind in {1, 2} and match[1] in {b"u", b"tab"}:
            parts += [raw.decode(codec, "replace"), "\t" if match[1] == b"tab" else _character(int(match[2] or 0))]
            raw.clear()
            skip = int(match[1] == b"u")
        elif kind == 3:
            raw += b"" if skip else bytes([int(match[3], 16)])
            skip = 0
        elif kind == 4:
            skip = 0
            if data.startswith(b"\\*", position):
                position = _close(data, position) + 1
        elif kind == 5:
            raw += match[5][skip:]
            skip = 0
        elif kind == 6 and match[6] in _ESCAPES:
            raw += _ESCAPES[match[6]].encode(codec, "ignore")
    text = "".join(parts) + raw.decode(codec, "replace")
    return text.encode("utf-16-le", "surrogatepass").decode("utf-16-le", "replace")


def _character(number):
    """The character of a \\u word: UTF-16 units above 32767 are written as negative numbers."""
    return chr(number & 0xFFFF if number < 0 or number > 0x10FFFF else number)


def _codec(page):
    """Python's name of a Windows code page, or None."""
    name = {10000: "mac_roman", 65001: "utf-8", 936: "gbk", 1361: "johab", 10007: "mac_cyrillic"}.get(page, f"cp{page}")
    try:
        lookup(name)
        return name
    except LookupError:
        return None


def _is_bullet(label):
    return label == "o" or not re.search(r"\w", label)


class _Object(OleObjects):
    """An embedded file as \\objdata holds it: an OLE 1 header, then a compound file or a packed file."""

    def __init__(self, data):
        position = 8
        if len(data) < 12 or struct.unpack_from("<I", data, 4)[0] != 2:  # a link, or a picture alone
            raise ValueError
        for _ in range(3):  # class, topic, item
            position += 4 + struct.unpack_from("<I", data, position)[0]
        self.size = data[position:position + 4]
        data = data[position + 4:]
        super().__init__(data, open_compound_file(data) if data.startswith(olefile.MAGIC) else None)

    @staticmethod
    def place(number):
        return ""

    def read(self, number, name):
        if self.container is None:
            return self.size + self.data if name == "\x01Ole10Native" else b""
        return super().read(number, name)


@dataclass
class _Story:
    """Text that is read on its own: the document, a note, a text box, a header, the label of a list."""
    levels: list = field(default_factory=lambda: [Table()])  # the first is the page itself, then tables in tables
    paragraph: Paragraph | None = None
    label: str | None = None  # what \\listtext shows before the paragraph
    endnote: bool = False


class _RichText(DocumentWriter):
    """The text of one document with its formats; the HTML is made as for a .doc file."""

    def __init__(self, data, folder, options):
        self.begin(folder, options, None)
        self.data, self.position, self.bytes = data, 0, False
        self.story, self.stories, self.stack, self.deep = _Story(), 0, [], 0
        self.look, self.para, self.uc = {}, {}, 1
        self.star, self.skip, self.chars, self.raw, self.known = False, 0, [], bytearray(), (None, None, None)
        self.codec, self.default_font, self.fonts, self.styles = "cp1252", 0, {}, {}
        self.numbering, self.lists = ListNumbering(None), {}
        self.rows, self.merge, self.paragraph_count = {}, [0, 0], 0
        self.note_texts, self.edges, self.remarks, self.names = {}, [], [], []
        self.ranges, self.quotes, self.author, self.reference = {}, {}, "", None
        self.shape, self.told, self.shown, self.program, self.embedded = {}, False, False, "", False
        self.page = None  # the parts of a web page, when that is what is read

    # Groups and words -----------------------------------------------------------------------------------------

    def read(self):
        data, match, reported, more = self.data, _TOKEN.match, 0, 0
        while found := match(data, self.position):
            self.position = position = found.end()
            kind = found.lastindex
            if kind in {1, 2}:
                word = found[1].decode("ascii")
                action = _WORDS.get(word)
                if self.star:
                    self.star = False
                    if action is None:
                        self.leave()  # what \\* begins may be passed over by readers that do not know it
                        continue
                if action is not None:
                    action[0](self, action[1], int(found[2]) if kind == 2 else None)
            elif kind == 5:
                self.raw += found[5][self.skip:] if self.skip else found[5]
                self.skip = max(0, self.skip - len(found[5])) if self.skip else 0
            elif kind == 4:
                self.star, self.skip = False, 0
                if found[4] == b"{":
                    if len(self.stack) < _MAX_DEPTH:
                        self.stack.append([self.look, self.para, self.uc, None])
                    else:
                        self.deep += 1
                elif self.deep:
                    self.deep -= 1
                elif self.stack:
                    self.close_group()
                    if not self.stack and more < position:
                        found = _MORE.search(data, position, position + 100_000)
                        if not found:
                            break  # what follows the document is not part of it
                        more = found.start()
                if position - reported > 1_000_000:
                    reported = position
                    progress.report(position, len(data))
            elif kind == 3:
                if self.skip:
                    self.skip -= 1
                else:
                    self.raw.append(int(found[3], 16))
            elif kind == 6:
                if found[6] == b"*":
                    self.star = data[position - 3:position - 2] in b"{\r\n"
                elif found[6] in b"\\{}":  # also the second byte of a Japanese or Chinese character
                    self.raw += b"" if self.skip else found[6]
                    self.skip = max(0, self.skip - 1)
                elif found[6] in _ESCAPES:
                    self.add(_ESCAPES[found[6]])
                elif found[6] in b"\r\n":
                    self.end_paragraph()
        cut = bool(self.stack)
        while self.stack:
            self.close_group()
        return cut

    def close_group(self):
        look, para, uc, action = self.stack.pop()
        if action or look is not self.look:
            self.flush()
        if action:
            action()
        self.look, self.para, self.uc = look, para, uc

    def leave(self):
        """Pass over the rest of the group; return what stands in it."""
        if self.deep or len(self.stack) < 2:  # not a group of its own: a damaged file
            return b""
        start, end = self.position, _close(self.data, self.position)
        self.position = end
        return self.data[start:end]

    def at_end(self, action):
        """Do something when this group ends."""
        if self.stack and not self.deep and self.stack[-1][3] is None:
            self.stack[-1][3] = action
            return True
        return False

    # Text -----------------------------------------------------------------------------------------------------

    def add(self, text):
        self.decode()
        self.chars.append(text)

    def decode(self):
        if self.raw:
            self.chars.append(self.raw.decode(self.font_codec(self.look.get("font", self.default_font)), "replace"))
            self.raw.clear()

    def font_codec(self, number):
        return self.fonts[number][2] if number in self.fonts else self.codec

    def font(self, index):
        return self.fonts.get(index, ("", 0))[:2]

    def flush(self):
        """Put the text read so far into the paragraph, in the format it has."""
        self.decode()
        if self.chars:
            text = CONTROL_CHARACTERS.sub("", "".join(self.chars)).replace("\ufeff", "")
            self.chars.clear()
            self.show(text)

    def show(self, text, html=None):
        look = self.full_look()
        if self.look.get("math") is not None:
            self.math_text(self.look["math"], text)
        elif look["gone"]:
            if text.strip() and not self.quiet:
                self.warnings.append(DELETIONS_WARNING if look["deleted"] else HIDDEN_TEXT_WARNING)
        else:
            self.put(self.current(), look, text, html)

    def current(self):
        """The paragraph that is being read."""
        if self.story.paragraph is None:
            self.paragraph_count += 1
            self.story.paragraph = Paragraph(range=(self.paragraph_count, self.paragraph_count + 1))
        return self.story.paragraph

    def full_look(self):
        """The format as the .doc reader has it: "bold" is what the style of the paragraph does not say already."""
        look, style = self.look, self.para.get("s", 0)
        if self.known[0] is not look or self.known[1] != style:
            base = self.styles.get(("s", style), {})
            named = self.styles.get(("cs", look.get("cs")), {}).get("name", "")
            hidden = look.get("hidden", 0) and not self.options.include_hidden
            self.known = look, style, {
                "bold": bool(look.get("bold")) and not base.get("b"), "heavy": bool(look.get("bold")),
                "italic": bool(look.get("italic")) and not base.get("i"), "script": look.get("script", 0),
                "strike": look.get("strike", 0), "font": look.get("font", self.default_font),
                "coded": bool(CODE_STYLE_PATTERN.fullmatch(named)), "deleted": look.get("deleted", 0),
                "gone": bool(look.get("deleted") or hidden)}
        return self.known[2]

    def put(self, paragraph, look, text, html=None, plain=False):
        count = len(paragraph.spans)
        super().put(paragraph, look, text, html, plain)
        if self.ranges and not self.quiet and len(paragraph.spans) > count:
            for key in self.ranges:
                self.quotes[key].append(paragraph.spans[-1].text)

    # What control words do; each gets its entry in _WORDS and its number --------------------------------------------

    def symbol(self, text, _):
        self.add(text)

    def unicode(self, _, number):
        self.add(_character(number or 0))
        self.skip = self.uc

    def fallback(self, _, number):
        self.uc = max(0, min(number if number is not None else 1, 100))

    def change(self, name, value):
        if self.look.get(name) != value:
            self.flush()
            self.look = {**self.look, name: value}

    def toggle(self, name, number):
        self.change(name, int(number != 0))

    def script(self, value, _):
        self.change("script", value)

    def number_value(self, name, number):
        self.change(name, number or 0)

    def plain_look(self, *_):
        self.flush()
        self.look = {name: value for name, value in self.look.items() if name in _PLACES}

    def paragraph_value(self, name, number):
        self.para = {**self.para, name: _PARAGRAPH[name] if number is None else number}

    def paragraph_default(self, *_):
        self.para = {}

    def line(self, *_):
        self.flush()
        self.show("\n", "<br>")

    def paragraph_mark(self, *_):
        self.end_paragraph()

    def section(self, *_):
        self.flush()
        if self.story.paragraph is not None:
            self.end_paragraph()

    def binary(self, _, number):
        self.position += max(0, number or 0)

    def code_page(self, page, number):
        self.codec = _codec(page or number) or self.codec

    def first_font(self, _, number):
        self.default_font = number or 0

    # Paragraphs and tables ------------------------------------------------------------------------------------------

    def end_paragraph(self, cell=0):
        """Close the paragraph; ``cell`` is the depth of the table whose cell ends with it."""
        self.flush()
        story, para, look = self.story, self.para, self.full_look()
        depth = cell or (max(1, para.get("itap", 1)) if para.get("intbl") else 0)
        levels, depth, paragraph = story.levels, min(depth, _MAX_LEVELS), self.current()
        if not cell and (look["gone"] or para.get("dropcapli") and 0 < len(paragraph.text.strip()) < 4):
            return  # without its mark it runs on into the next paragraph
        style = self.styles.get(("s", para.get("s", 0)), {})
        paragraph.name, paragraph.place = style.get("name", ""), "cell" if depth else self.place
        paragraph.props = {"list": para.get("ls", 0), "level": max(0, para.get("ilvl", 0)),
                           "outline": para.get("outlinelevel", style.get("outlinelevel", 9)),
                           "align": para.get("qc", style.get("qc", 0))}
        if story.label is not None or para.get("pn"):
            paragraph.props["auto level"] = story.label, para.get("pn", {})
        story.paragraph = None
        self.to_level(depth)
        if paragraph.text.strip():
            label = story.label
            self.number(paragraph)
            if paragraph.item and paragraph.item[0] == "ordered" and (label or "pnlvlblt" in para.get("pn", {})):
                # What Word showed, also in formats we cannot count.
                paragraph.item = *(("ordered", label) if label and not _is_bullet(label) else ("bullet", "")), *paragraph.item[2:]
        story.label = None
        if not cell or paragraph.spans or paragraph.after or paragraph.anchors:
            levels[-1].blocks.append(paragraph)
        if cell:
            levels[-1].cells.append(levels[-1].blocks)
            levels[-1].blocks = []

    def to_level(self, depth):
        levels = self.story.levels
        while len(levels) > depth + 1:
            table = self.close(levels.pop())
            levels[-1].blocks.append(table)
        while len(levels) < depth + 1:
            self.count(1)
            levels.append(Table())

    def end_cell(self, depth, _):
        self.end_paragraph(max(depth, self.para.get("itap", 1)) if depth > 1 else 1)

    def end_row(self, depth, _):
        depth = min(max(depth, self.para.get("itap", 1)) if depth > 1 else 1, _MAX_LEVELS)
        self.flush()
        story = self.story
        if len(story.levels) <= depth:
            return
        self.to_level(depth)
        level = story.levels[depth]
        if story.paragraph is not None and story.paragraph.spans:  # text after the last cell
            self.end_paragraph(depth)
        story.paragraph = None
        if level.cells:
            level.cells[-1] += level.blocks
            self.count(len(level.cells))
            level.rows.append((self.rows.get(depth, {}), level.cells))
        level.cells, level.blocks = [], []

    def new_row(self, *_):
        depth = self.para.get("itap", 1) if self.look.get("nested") else 1
        before = re.search(rb"\\itap(\d)\s*\\trowd ?$", self.data[max(0, self.position - 20):self.position])  # as TextEdit writes it
        self.row = self.rows[int(before[1]) if before else depth] = {"left": 0, "header": 0, "cells": []}
        self.merge = [0, 0]

    def row_value(self, name, number):
        if self.rows:
            self.row[name] = 1 if number is None else number

    def merged(self, value, _):
        self.merge[value[0]] = value[1]

    def cell_edge(self, _, number):
        if self.rows:
            self.row["cells"].append((number or 0, *self.merge))
        self.merge = [0, 0]

    def row_cells(self, props, cells):
        """[(blocks, left edge, right edge, vertical merge)]: 0 none, 1 goes on from above, 3 starts."""
        found, left, defined = [], props.get("left", 0), props.get("cells", [])
        rising = all(right[0] > start for right, start in zip(defined[:len(cells)], [left, *(cell[0] for cell in defined)]))
        for index, blocks in enumerate(without_empty_paragraphs(cells)):
            right, across, down = defined[index] if index < len(defined) else (left + 1000, 0, 0)
            if not rising or right <= left:
                right = left + 1000
            if across and found:  # merged into the cell before it
                found[-1] = found[-1][0] + blocks, found[-1][1], right, found[-1][3]
            else:
                found.append((blocks, left, right, down))
            left = right
        return found

    # Stories ----------------------------------------------------------------------------------------------------------

    def open_story(self, finish, place="", quiet=False):
        """Read the rest of this group on its own, then call finish(story, its blocks)."""
        self.flush()
        if self.stories >= _MAX_STORIES:
            return
        outer = self.story, self.fields, self.place, self.quiet, self.look, self.para

        def end():
            if self.story.paragraph is not None:
                self.look = {}
                self.end_paragraph()
            self.to_level(0)
            story, self.stories = self.story, self.stories - 1
            self.story, self.fields, self.place, self.quiet, self.look, self.para = outer
            finish(story, story.levels[0].blocks)
        if self.at_end(end):
            self.stories += 1
            self.story, self.fields, self.place, self.quiet = _Story(), [], place, self.quiet or quiet
            self.look, self.para = {}, {}

    def note_text(self, *_):
        if self.full_look()["gone"] or self.quiet:
            self.leave()
            return

        def finish(story, blocks):
            kind = "endnote" if story.endnote else "footnote"
            index = sum(name == kind for name, _ in self.note_texts)
            self.note_texts[kind, index] = blocks
            self.put(self.current(), {**self.full_look(), "script": 0}, "", self.note(kind, index))
        self.open_story(finish, "note")

    def endnote(self, *_):
        self.story.endnote = True

    def note_blocks(self, kind, index):
        return self.note_texts[kind, index]

    def text_box(self, *_):
        self.shape = {**self.shape, "text": True}
        self.open_story(lambda _, blocks: self.current().after.extend(blocks + self.shape_link()), self.place or "box")

    def shape_link(self):
        """A line with the address that a click on the shape opens."""
        found = re.search(rb"\\hlsrc ([^{}]*)\}", self.shape.pop("pihlShape", b""))
        address = _plain(found[1], self.codec).strip() if found else ""
        if self.full_look()["gone"] or not re.match("(?:https?|mailto):", address, re.I):
            return []
        line, fields = Paragraph(), self.fields
        self.fields = [Field(True, link=self.link(f'HYPERLINK "{address}"'), result=True)]
        self.put(line, self.full_look(), address)
        self.fields = fields
        return [line]

    def edge(self, footer, _):
        self.open_story(lambda _, blocks: self.edges.append((footer, blocks)), "edge", HEADER_OR_FOOTER)

    def header_parts(self):
        return [blocks for _, blocks in sorted(self.edges, key=lambda edge: edge[0])]

    def list_label(self, *_):
        if self.page is not None:
            self.leave()
            return

        def finish(_, blocks):
            self.story.label = " ".join("".join(paragraph.text for paragraph in all_paragraphs(blocks)).split())
        self.open_story(finish, "label", True)

    def comment(self, *_):
        def finish(_, blocks):
            text = " ".join(" ".join(paragraph.listed.split()) for paragraph in all_paragraphs(blocks)).strip()
            if text:
                self.remarks.append((self.reference, author, text))
        author, self.author, self.reference = self.author, "", None
        self.open_story(finish, "comment", True)

    def comment_author(self, *_):
        self.author = _plain(self.leave(), self.codec).strip()

    def comment_mark(self, kind, _):
        key = _plain(self.leave()).strip()
        self.flush()
        if kind == "reference":
            self.reference = key
        elif kind == "end":
            self.ranges.pop(key, None)
        elif len(self.ranges) < 20 and key not in self.quotes:
            self.ranges[key], self.quotes[key] = True, []

    def comment_lines(self):
        lines = []
        for key, author, text in self.remarks:
            anchor = " ".join("".join(self.quotes.get(key, ())).split())
            lines.append((f'On "{escape(anchor, quote=False)}" ' if anchor else "")
                         + (f"({escape(author, quote=False)})" if author else "") + ": " + escape(text, quote=False))
        return [line.removeprefix(": ") for line in lines]

    def bookmark(self, *_):
        name = _plain(self.leave(), self.codec).strip()
        self.names.append((name, self.current().range[0]))

    def bookmarks(self):
        return self.names

    # Fields -------------------------------------------------------------------------------------------------------------

    def field_group(self, *_):
        self.flush()
        if len(self.fields) >= MAX_NESTED_FIELDS:
            return
        entry = Field(True)

        def end():
            look = self.full_look()
            # Word leaves the result of some fields empty.
            self.field_mark(self.current(), look, "end", entry.shown, look["gone"])
            picture = re.match(r'\s*INCLUDEPICTURE\s+(?:"([^"]*)"|(\S+))', entry.code, re.I)
            if picture and not entry.shown and not self.quiet:
                name = (picture[1] or picture[2]).encode("utf-16-le", "replace")
                self.show("", self.image("", {0x0105: name}))
        if self.at_end(end):
            self.fields.append(entry)

    def field_code(self, *_):
        if not self.fields or self.fields[-1].result or self.page is not None:
            self.leave()

    def field_result(self, *_):
        self.flush()
        if self.fields and not self.fields[-1].result:
            self.field_mark(self.current(), self.full_look(), "separator", True, self.full_look()["gone"])

    def form_field(self, *_):
        data = self.leave()
        if self.fields:
            self.fields[-1].form = data

    def form_value(self, data):
        """What a check box or a drop-down list shows."""
        words = {word.decode(): int(number) for word, number in _WORD.findall(data) if number}
        state = words.get("ffres", 25)
        state = words.get("ffdefres", 0) if state == 25 else state
        if words.get("fftype") == 1:
            return "\u2611" if state else "\u2610"
        entries = [_plain(group.partition(b"ffl")[2], self.codec).strip() for outer in _groups(data) for group in _groups(outer)
                   if re.match(rb"\\\*\\ffl\b", group)]
        return entries[state] if 0 <= state < len(entries) else ""

    # Pictures, drawings and objects ----------------------------------------------------------------------------------------

    def picture_group(self, *_):
        data = self.leave()
        self.flush()
        if data and self.quiet in {False, HEADER_OR_FOOTER} and not self.full_look()["gone"]:
            self.show("", self.optional(lambda: self.picture(data), ""))

    def picture(self, data, props=None):
        """An <img> for the contents of a \\pict group."""
        words, parts, position, props = {}, [], 0, dict(props or {})
        while match := _PICTURE_PART.match(data, position):
            position = match.end()
            if match[1]:
                parts.append(data[position:position + int(match[1])])
                position += int(match[1])
            elif match[2]:
                words[match[2].decode()] = int(match[3] or 1)
            elif match[4]:
                end = _close(data, position)
                if data.startswith(b"\\*\\picprop", position):
                    for name, value in map(self.property, _groups(data[position:end])):
                        props.setdefault(name, value)
                position = end + 1
            elif match[5]:
                digits = match[5].translate(None, _NOT_HEX)
                parts.append(bytes.fromhex(digits[:len(digits) // 2 * 2].decode("ascii")))
        picture = b"".join(parts)
        if not picture:  # such as a horizontal line
            return ""
        if "wmetafile" in words and picture[:4] != b"\xd7\xcd\xc6\x9a":
            picture = with_wmf_size_header(picture, *(max(1, words.get(name, 0) or 1440) for name in ("picwgoal", "pichgoal")))
        name = self.save(picture)
        if self.look.get("paired"):
            self.shown = bool(name)
        return self.image(name, self.alternative(props))

    @staticmethod
    def alternative(props):
        """The description and the file name of a shape under their numbers in a .doc file."""
        return {number: _plain(props[name]).encode("utf-16-le", "replace")
                for number, name in ((0x0381, "wzDescription"), (0x0105, "pibName")) if props.get(name)}

    @staticmethod
    def property(data):
        """Name and value of an \\sp group."""
        name = value = b""
        for group in _groups(data):
            if group.startswith(b"\\sn"):
                name = _plain(group)
            elif group.startswith(b"\\sv"):
                value = group[3:].removeprefix(b" ")
        return name or "", value

    def shape_property(self, *_):
        name, value = self.property(self.leave())
        if name in {"pib", "pibName", "wzDescription", "gtextUNICODE", "pihlShape"}:
            self.shape[name] = value

    def drawing(self, *_):
        self.flush()
        outer = self.shape

        def end():
            link, shape, self.shape = self.shape_link(), self.shape, outer
            self.told = bool(shape.keys() & {"text", "gtextUNICODE", "pib", "pibName"})
            if shape.get("gtextUNICODE"):  # WordArt, also as a watermark
                self.show(" ".join(_plain(shape["gtextUNICODE"], self.codec).split()))
            if self.quiet not in {False, HEADER_OR_FOOTER}:
                return
            if b"\\pict" in shape.get("pib", b""):
                picture = next((group for group in _groups(shape["pib"]) if b"\\pict" in group[:20]), b"")
                self.show("", self.optional(lambda: self.picture(picture, shape), ""))
            elif shape.get("pibName"):
                self.show("", self.image("", self.alternative(shape)))
            elif not shape.keys() & {"text", "gtextUNICODE"}:
                self.show(self.described(self.alternative(shape)))
            self.current().after.extend(link)
        if self.at_end(end):
            self.shape = {}

    def shape_result(self, *_):
        """The copy of a shape for old readers; its words count where the shape itself has none."""
        if self.told or b"\\dptxbxtext" not in self.data[self.position:_close(self.data, self.position)]:
            self.leave()

    def new_picture(self, *_):
        """\\shppict: a copy for old readers follows in \\nonshppict."""
        self.shown, self.look = False, {**self.look, "paired": 1}

    def old_picture(self, *_):
        if self.shown:
            self.leave()
        self.shown = False

    def object_group(self, *_):
        self.flush()
        self.program, self.embedded = "", False

        def end():
            if self.program and not self.quiet:
                self.show(f"[Embedded object: {self.program}]")
            self.program = ""
        self.at_end(end)

    def object_class(self, *_):
        self.program = _plain(self.leave(), self.codec).strip()

    def object_data(self, *_):
        data = self.leave()
        self.flush()
        look = self.full_look()
        if self.quiet or look["gone"]:
            return
        place = self.place
        self.place = place or ("cell" if self.para.get("intbl") else "")
        self.embedded = self.optional(lambda: self.object(data, look), False)
        self.place = place
        if self.embedded:
            self.program = ""
        elif not PICTURE_PROGRAM_PATTERN.search(self.program):
            self.warnings.append(NOT_CONVERTED_WARNING)

    def object(self, data, look):
        data = data.translate(None, _NOT_HEX)
        try:
            self.objects = _Object(bytes.fromhex(data[:len(data) // 2 * 2].decode("ascii")))
        except (ValueError, struct.error, OSError):
            return False
        return self.embed(self.current(), look, 0)

    def object_result(self, *_):
        if self.embedded:
            self.leave()
            return
        self.flush()
        program, self.program, line = self.program, "", self.current()
        count = len(line.spans)

        def end():
            self.flush()
            if self.story.paragraph is line and len(line.spans) == count and not line.after:  # an empty copy
                self.program = program
        self.at_end(end)

    # Equations: the words are the element names of Office's XML with an m in front ---------------------------------------------

    def equation(self, name, _):
        from lxml import etree
        self.flush()
        outer, tag = self.look.get("math"), math(name)
        if outer is not None:
            depth = self.look["math depth"] + 1
            node = etree.SubElement(outer, tag) if depth < _MAX_EQUATION else outer
            self.look = {**self.look, "math": node, "math depth": depth}
        elif name.startswith("oMath") and not self.quiet and not self.full_look()["gone"]:
            node, look = etree.Element(tag), self.look

            def end():
                self.look = look
                text, _ = equation_markdown(node)
                token = new_placeholder_block()
                self.parts[token] = text.replace("|", "\\vert ") if self.para.get("intbl") else text
                self.show("", token)
            if self.at_end(end):
                self.look = {**look, "math": node, "math depth": 1}

    @staticmethod
    def math_text(node, text):
        from lxml import etree
        above = node.getparent()
        if above is not None and above.tag.endswith("Pr"):
            node.set(math("val"), node.get(math("val"), "") + text.strip())
        elif node.tag == math("r"):
            etree.SubElement(node, math("t")).text = text.replace("\n", " ")

    # Tables of the file: fonts, styles, lists --------------------------------------------------------------------------------

    def font_table(self, *_):
        data = self.leave()
        for entry in list(_groups(data)) or data.split(b";"):
            words = {word: int(number) for word, number in _WORD.findall(entry) if number}
            if b"f" in words:
                charset = words.get(b"fcharset")
                codec = _codec(words[b"cpg"]) if words.get(b"cpg") else "latin-1" if charset == 2 else \
                    "cp1252" if charset == 0 else WINDOWS_CHARSETS.get(charset)
                name = _plain(entry, codec or self.codec).split(";")[0].strip()
                self.fonts[words[b"f"]] = name, charset or 0, codec or self.codec

    def style_sheet(self, *_):
        for entry in _groups(self.leave()):
            words = {word.decode(): int(number or 1) for word, number in _WORD.findall(entry)}
            kind = "cs" if "cs" in words else "s"
            if not entry.startswith((b"\\*\\ds", b"\\*\\ts")):
                words["name"] = _plain(entry.removeprefix(b"\\*"), self.codec).split(";")[0].split(",")[0].strip().lower()
                self.styles[kind, words.get(kind, 0)] = words

    def list_table(self, *_):
        for entry in _groups(self.leave()):
            levels = [self.list_level(group) for group in _groups(entry) if group.startswith(b"\\listlevel")]
            number = re.findall(rb"\\listid(-?\d+)", entry)
            if number:
                self.lists[int(number[-1])] = dict(enumerate(levels[:9]))

    def list_level(self, data):
        words = {word.decode(): int(number or 1) for word, number in _WORD.findall(data)}
        text = next((_plain(group, self.codec) for group in _groups(data) if group.startswith(b"\\leveltext")), "")
        text = "".join(f"%{ord(char) + 1}" if char < "\t" else char for char in text[1:1 + ord(text[0])]) if text else ""
        form, start = words.get("levelnfc", 0), words.get("levelstartat", 1)
        name = "none" if form == 255 else LIST_NUMBER_FORMATS[form] if 0 <= form < len(LIST_NUMBER_FORMATS) else "decimal"
        return ListLevel(start if 0 <= start < 0x8000 else 0, name, text, 0 if words.get("levelnorestart") else None,
                      bool(words.get("levellegal")))

    def list_overrides(self, *_):
        for entry in _groups(self.leave()):
            key, number = (re.search(word, entry) for word in (rb"\\listid(-?\d+)", rb"\\ls(\d+)"))
            if not key or not number:
                continue
            levels, starts = dict(self.lists.get(int(key[1]), {})), {}
            for index, group in enumerate(group for group in _groups(entry) if group.startswith(b"\\lfolevel")):
                for level in _groups(group):
                    if level.startswith(b"\\listlevel"):
                        levels[index] = self.list_level(level)
                if b"\\listoverridestartat" in group:
                    first = re.search(rb"\\levelstartat(\d{1,5})", group)
                    starts[index] = int(first[1]) if first else 1
            self.numbering.nums[int(number[1])] = int(key[1]), levels, starts

    def old_list(self, *_):
        data = self.leave()
        words = {word.decode(): int(number or 1) for word, number in _WORD.findall(data)}
        for group in _groups(data):
            for name, word in (("before", b"\\pntxtb"), ("after", b"\\pntxta")):
                if group.startswith(word):
                    words[name] = _plain(group, self.codec)
        if self.stack:
            self.stack[-1][1] = {**self.stack[-1][1], "pn": words}  # it belongs to the paragraph around the group

    def number_automatically(self, paragraph, kind, before):
        """Labels of lists without a list table: as the file shows them, else counted."""
        label, words = kind
        if "pnlvlcont" in words:
            self.automatic = before
            return
        level = min(max(words.get("pnlvl", 1) - 1, 0), 8) if words else min(paragraph.props["level"], 8)
        form = next((_OLD_FORMATS[word] for word in words if word in _OLD_FORMATS), "decimal")
        if "pnlvlblt" in words or label and _is_bullet(label):
            paragraph.item = "bullet", "", level, "automatic"
        elif label or words:
            counts = {key: value for key, value in (before or {}).items() if key <= level}
            count = counts[level] + 1 if level in counts else words.get("pnstart", 1)
            self.automatic = {**counts, level: count}
            label = label or words.get("before", "") + format_list_number(count, form) + words.get("after", "")
            paragraph.item = "ordered", label, level, "automatic"

    def nested_row(self, *_):
        self.look = {**self.look, "nested": 1}

    def both(self, *_):
        """\\upr: the same text for old readers, then in Unicode."""
        start = self.data.find(b"{", self.position, self.position + 100)
        if start >= 0:
            self.position = _close(self.data, start + 1) + 1

    def html_tag(self, *_):
        if self.page is None:
            self.leave()
        else:
            self.flush()
            self.look = {}

    def inside(self, *_):
        """A group whose text is part of the text around it."""

    def skipped(self, *_):
        self.leave()

    def convert(self):
        cut = self.read()
        self.flush()
        if self.story.paragraph is not None:
            self.end_paragraph()
        self.to_level(0)
        blocks = self.story.levels[0].blocks
        if cut:
            if not any(True for _ in all_paragraphs(blocks)):
                raise UnsupportedSource(DAMAGED_MESSAGE)
            self.warnings.append(_CUT)
        return self.write_all(blocks)


_R = _RichText
_EQUATION = ("oMath oMathPara r f fPr num den type e sSup sSub sSubSup sPre sup sub rad radPr radicand deg degHide nary naryPr chr limLoc subHide "
             "supHide grow d dPr begChr endChr sepChr func fName acc accPr bar barPr pos groupChr groupChrPr vertJc limLow limUpp lim "
             "m mPr mr eqArr eqArrPr box boxPr borderBox borderBoxPr phant phantPr show").split()
_WORDS = {
    **{"m" + name: (_R.equation, name) for name in _EQUATION},
    **{word: (_R.symbol, text) for word, text in _SYMBOLS.items()}, **{word: (_R.toggle, name) for word, name in _TOGGLES.items()},
    **{word: (_R.paragraph_value, word) for word in _PARAGRAPH}, **{word: (_R.skipped, None) for word in _SKIPPED},
    "u": (_R.unicode, None), "uc": (_R.fallback, None), "f": (_R.number_value, "font"), "cs": (_R.number_value, "cs"),
    "super": (_R.script, 1), "sub": (_R.script, 2), "nosupersub": (_R.script, 0), "plain": (_R.plain_look, None),
    "pard": (_R.paragraph_default, None), "par": (_R.paragraph_mark, None), "sect": (_R.section, None),
    "line": (_R.line, None), "page": (_R.line, None), "column": (_R.line, None), "bin": (_R.binary, None),
    "ansicpg": (_R.code_page, None), "mac": (_R.code_page, 10000), "pc": (_R.code_page, 437), "pca": (_R.code_page, 850),
    "deff": (_R.first_font, None), "cell": (_R.end_cell, 1), "nestcell": (_R.end_cell, 2), "row": (_R.end_row, 1),
    "nestrow": (_R.end_row, 2), "trowd": (_R.new_row, None), "trleft": (_R.row_value, "left"), "trhdr": (_R.row_value, "header"),
    "clmrg": (_R.merged, (0, 1)), "clvmgf": (_R.merged, (1, 3)), "clvmrg": (_R.merged, (1, 1)), "cellx": (_R.cell_edge, None),
    "nesttableprops": (_R.nested_row, None), "footnote": (_R.note_text, None), "ftnalt": (_R.endnote, None),
    "shptxt": (_R.text_box, None), "dptxbxtext": (_R.text_box, None), "do": (_R.inside, None),
    **{f"header{kind}": (_R.edge, 0) for kind in ("", "l", "r", "f")}, **{f"footer{kind}": (_R.edge, 1) for kind in ("", "l", "r", "f")},
    "listtext": (_R.list_label, None), "pntext": (_R.list_label, None), "annotation": (_R.comment, None),
    "atnauthor": (_R.comment_author, None), "atnid": (_R.skipped, None), "atnref": (_R.comment_mark, "reference"),
    "atrfstart": (_R.comment_mark, "start"), "atrfend": (_R.comment_mark, "end"), "bkmkstart": (_R.bookmark, None),
    "bkmkend": (_R.skipped, None), "field": (_R.field_group, None), "fldinst": (_R.field_code, None),
    "fldrslt": (_R.field_result, None), "formfield": (_R.form_field, None), "datafield": (_R.skipped, None),
    "pict": (_R.picture_group, None), "shppict": (_R.new_picture, None), "nonshppict": (_R.old_picture, None),
    "shpinst": (_R.drawing, None), "shprslt": (_R.shape_result, None), "sp": (_R.shape_property, None), "object": (_R.object_group, None),
    "objclass": (_R.object_class, None), "objdata": (_R.object_data, None), "result": (_R.object_result, None),
    "fonttbl": (_R.font_table, None), "stylesheet": (_R.style_sheet, None), "listtable": (_R.list_table, None),
    "listoverridetable": (_R.list_overrides, None), "pn": (_R.old_list, None), "upr": (_R.both, None), "ud": (_R.inside, None),
    "htmltag": (_R.html_tag, None),
}


class _HtmlInside(_RichText):
    """The web page that Outlook and Exchange packed into Rich Text Format ([MS-OXRTFEX])."""

    def __init__(self, data):
        from ..core.options import ConversionOptions
        super().__init__(data, None, ConversionOptions())
        self.page, self.quiet = [], True

    def show(self, text, html=None):
        if not self.look.get("outside"):
            self.page.append(text)

    def end_paragraph(self, cell=0):
        self.flush()
        self.show("\n")


def extract_wrapped_html(data: bytes) -> str | None:
    """The web page inside Rich Text Format, or None when the text was not made from one."""
    if not re.search(rb"\\fromhtml1\b", data[:4096]):
        return None
    reader = _HtmlInside(data)
    reader.read()
    reader.flush()
    return "".join(reader.page)


def write_rtf_page(data: bytes, folder, options):
    """Write the page of a document; return its path, notes for the user and finished Markdown (see router._find_rewriter)."""
    start = data.find(b"{\\rtf", 0, 4096)
    if start < 0:
        raise UnsupportedSource(DAMAGED_MESSAGE)
    page = extract_wrapped_html(data[start:])
    if page is not None:
        path = folder / "document.html"
        path.write_text(page, encoding="utf-8", errors="replace")
        return path, [], {}
    document = _RichText(data[start:], folder, options)
    blocks = document.convert()
    return write_html_page("", blocks, folder), list(dict.fromkeys(document.warnings)), document.parts


def rtf_to_html(source, folder, options):
    return write_rtf_page(source.read_bytes(), folder, options)
