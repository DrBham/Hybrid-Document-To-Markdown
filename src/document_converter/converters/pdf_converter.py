"""Converts PDF files to Markdown: text in reading order, headings, lists, tables, and the places of pictures.

Each page is read into reading regions (columns) of lines and tables. Lines are then merged into paragraphs, and
the sizes of the whole document decide which lines are headings. Used by the router for .pdf files, and by
PictureConverter, which wraps a picture in a PDF first.
"""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field, replace
from itertools import groupby
import re
import statistics
import unicodedata
from uuid import uuid4

from ..core import progress
from ..core.models import ConversionResult, PageMediaSlot, UnsupportedSource
from ..core.markdown_escaping import code_fence
from .office_package import DAMAGED_MESSAGE
from .pdf_regions import (
    split_into_columns, crosses_text_columns, is_text_in_columns, find_margin_line_numbers, page_rotation,
    read_rotated_text, is_slanted, rotate_box_back,
)
from .pdf_attachments import NO_TEXT_MESSAGE, append_attached_files
from .pdf_drawings import find_drawings, without_chart_grids
from .pdf_scans import add_tables_in_pictures, is_covered_by_pictures, is_scan, recognize_page_text
from . import fast_pdf_objects
# pdfplumber comes from there, because that module prepares it: the package has no cipher library.
from .fast_pdf_objects import open_readable_pdf, pdfplumber, read_page_objects
from .pdf_table_parts import boxes_overlap
from .pdf_tables import (
    find_aligned_tables, find_two_column_lines, find_name_value_lists, render_table, join_continued_tables,
    find_ruled_tables, is_bulleted_list, TableBlock,
)
from .pdf_text import (
    BULLET_CHARACTERS, MEANINGFUL_SYMBOLS, CJK_PATTERN, LIST_MARKER_PATTERN, PRIVATE_MARKS_PATTERN, TEX_LIGATURES,
    TEX_TEXT_FONT_PATTERN, WORD_PATTERN, annotations_to_markdown, resolve_private_marks, font_style, join_lines,
    reduce_annotations, escape_page_text, to_logical_order, mark_superscripts, pdfium_page_text, align_baselines,
    repair_word_spaces,
    level_list_markers,
)
from .pdf_tagged_tables import apply_tagged_tables
from .pdf_tags import TagReader, main_tag
from .pdf_words import text_lines, text_words


@dataclass
class _Heading:
    text: str
    size: float
    level: int = 0  # 0 when the document does not tell it


@dataclass
class _PageRecord:
    """What a _PageReader found on a page; the Markdown is written when all pages are read."""

    number: int
    height: float
    body_size: float
    # One list per reading region; items are (top, x0, line of _describe_line | TableBlock | text).
    regions: list[list[tuple[float, float, dict | str | TableBlock]]]
    tables: list[TableBlock]
    media_token: str | None
    # Slanted and sideways lines; the same list stands in regions.
    rotated_lines: list[tuple[float, float, str]] = field(default_factory=list)


@dataclass
class _MarginLine:
    """A line at the top or bottom edge of a page, which may be a running head or a page number."""

    item: tuple[float, float, dict]
    region: list  # the list of the page that holds the item
    side: str  # "top" or "bottom"
    repeat_keys: set[tuple]  # equal for the same line on another page, see _repeat_keys
    number_key: tuple[str, int] | None  # side, and how far a number in the line is ahead of the page number
    page_count: int  # on so many pages it stands at this place
    is_at_edge: bool = False  # it stands where only running heads and page numbers are usual

    @property
    def is_repeated(self):
        return self.page_count >= 3


_HEADING_SIZE_RATIO = 1.15  # text this much larger than the body text is a heading
_MAX_WRONG_TAGS = 0.2  # the share of lines that the tags of a document may put into the wrong paragraph
_MAX_CUT_ROWS = 0.3  # the share of its rows that a table without rules may take out of paragraphs
_MIN_HEADING_TAGS = 0.25  # tagged headings for each line that only looks like one, when the author used heading styles
_SLIDE_TEXT_SIZE = 16  # text this large at the top of a page is the title of a slide, whatever its body text
_MEDIA_TOKEN_PREFIX = "HYBRIDPAGE"  # stands in the Markdown until a picture of the page takes its place

_NUMBERED_HEADING_PATTERN = re.compile(r"^(\d{1,2}(?:\.\d+)*)\.?\s+\S")
_SECTION_NUMBER_PATTERN = re.compile(r"^\d{1,2}\.\d{1,2}[. ]")  # "1.2 Scope" is a heading whatever the document says
_PAGE_NUMBER_PATTERN = re.compile(
    r"^(?:page|hal(?:aman)?\.?|seite|p\.)?\s*[-–—]?\s*\d{1,4}(?:\s*(?:/|of|dari|von|de|sur)\s*\d{1,4})?\s*[-–—]?$",
    re.I)
_DASHED_PAGE_NUMBER_PATTERN = re.compile(r"^[-–—]\s*\d{1,4}\s*[-–—]$")
# The divisions of an Indonesian law, decree, contract or thesis, alone on their line.
# Group 1: a division that always has a title below it.
_LAW_DIVISION_PATTERN = re.compile(
    r"^(?:(BAB\s+(?:[IVXLC]+|\d{1,2})[A-Z]?|BAGIAN\s+KE\w+|PARAGRAF\s+\d{1,2})|PASAL\s+\d{1,3}[A-Z]{0,2})$", re.I)
# "... dimaksud pada ayat" / "(2) huruf a": the number belongs to the sentence.
_REFERENCE_WORD_PATTERN = re.compile(
    r"\b(?:ayat|huruf|angka|nomor|butir|pasal|paragraph|section|article|clause)$", re.I)
# The first word of the next page at the foot of a page: "Pasal 5 . . .".
_CATCHWORD_PATTERN = re.compile(r"^(.{2,60}?)\s*(?:(?:\.\s?){3}|…)$")
_SENTENCE_END_PATTERN = re.compile("[.:?!。？！][\")”’\\]]*(?:\ufdd1[^\ufdd2]*\ufdd2)?$")
_INITIAL_AT_END_PATTERN = re.compile(r"(?:^|\s)[A-Z]\.$")  # "J." of a name ends no sentence
_DOT_LEADER_PATTERN = re.compile(r"(?:\.\s?){5,}")  # the dots of a table of contents
_SYMBOL_FONT_PATTERN = re.compile(r"wingding|(?<!ui)(?<!ui )symbol|dingbat", re.I)
_TIGHT_LIST_NUMBER_PATTERN = re.compile(r"^(\(\d{1,2}\)|(?:\d{1,2}|[a-z])[.)])(?=[^\W\d_]{3})")
_NUMBER_AT_EDGE_PATTERN = re.compile(r"^\d{1,4}\b(?!\.\d)|(?<![.\d])\d{1,4}$")
_ANY_PAGE_NUMBER_PATTERN = re.compile(r"(?<!\d)\d{1,4}(?!\d)|\b[ivxl]+\b")
# "Table 2" on page 8 and "Table 3" on page 9 are no page numbers, and neither is "Invoice No. 1001".
_LABEL_BEFORE_NUMBER_PATTERN = re.compile(
    r"\b(?:table|fig(?:ure|\.)|appendix|annex|attachment|exhibit|chapter|section|part|article|"
    r"tabel|gambar|lampiran|bab|bagian|pasal|no\.?|nos\.|nr\.?|number|nomor|invoice|receipt|faktur|kwitansi)[\s:#]*$")
_WORD_PATTERN = re.compile(r"[^\W\d_]{2,}")
_PAGE_WORD_PATTERN = re.compile(r"\b(?:page|hal(?:aman)?|seite)\b|^[A-Z]{1,5}[-–]\d+$", re.I)

# The warning for every entry of the counts that is not empty, in the order of the result.
_WARNING_BY_COUNT = {
    "repaired_words": "{} word(s) or number(s) broken across lines in table cells were joined. Check them.",
    "joined_tables": "Joined table continuations across {} PDF page boundary/boundaries "
                     "using matching column geometry.",
    "fallback_pages": "The layout reader missed most text on {} PDF page(s); PDFium's plain text was used there, "
                      "without headings or tables.",
    "dropped_tables": "{} PDF table grid(s) could not hold their text and were read as plain text.",
    "annotated_pages": "Links, filled form fields, and comments from {} PDF page(s) are listed after each page's text.",
    "rotated_pages": "Rotated text on {} PDF page(s) was re-ordered line by line; check it.",
    "drawings": "{} chart(s) and diagram(s) made of lines are in the result as pictures; their values are not a table.",
    "media": "Embedded audio and video were left out.",
    "bad_annotations": "Some PDF annotations are malformed and were skipped.",
    "running_lines": "Left out {} page number(s) and repeated header/footer line(s); "
                     "a repeated line is kept where it first appears.",
    "damaged_pages": "PDF page(s) {} are damaged: part of their text may be missing. Compare them with the original.",
    "invisible_text_pages": "{} page(s) hold text that is not visible in the PDF (hidden, or outside the page). "
                            "It is in the result too.",
    "ocr_pages": "{} page(s) are pictures of text and were read by text recognition (OCR). "
                 "Check names, numbers and amounts against the pictures.",
    "ocr_tables": "{} table(s) in pictures were read by text recognition (OCR). "
                  "Check names, numbers and amounts against the pictures.",
    "unread_pages": "Text recognition could not read much of {} page(s): the text is faint, handwritten, "
                    "or in a script other than Latin, Chinese or Japanese. See the pictures.",
    "failed_pages": "Text recognition did not work for {} page(s): too little memory is free, or this computer "
                    "is too old for it. They are kept as pictures; close other programs and convert again.",
    "has_no_text": NO_TEXT_MESSAGE,
    "two_column_pages": "{} page(s) have several columns. Check that their text is in the right order.",
    "unmapped_chars": "{} PDF character(s) have no Unicode mapping in their font and appear as (cid:N); "
                      "that text could not be recovered.",
}


def _describe_line(line):
    """Reduce a pdfplumber line to what paragraph building needs; its characters take much memory.

    The result holds the box (x0, x1, top, bottom), the ``text``, its median font ``size`` and:
    is_bold, is_monospaced; is_recognized (read by OCR); has_bullet (only when a bullet was cut off or kept as a sign);
    char_width (monospaced lines only); first_word_width; word_starts (x of every word after the first);
    wide_gap_count (gaps between its characters that are wider than a word space).
    """
    chars = [char for char in line["chars"] if char.get("text", "").strip()]
    sizes = sorted([float(char.get("size", 10)) for char in chars])
    size = sizes[len(sizes) // 2]
    fonts = [char.get("fontname", "") for char in chars]
    styles = [font_style(font) for font in fonts]
    facts = {key: line[key] for key in ("x0", "x1", "top", "bottom")}
    facts["size"] = size
    facts["is_bold"] = sum(is_bold for is_bold, _is_monospaced in styles) / len(fonts) >= 0.8
    facts["is_monospaced"] = all(is_monospaced for _is_bold, is_monospaced in styles)
    facts["is_recognized"] = fonts[0].startswith("OCR")
    if facts["is_monospaced"]:
        facts["char_width"] = statistics.median(char["x1"] - char["x0"] for char in chars) or 1
        facts["text"] = _rebuild_monospaced_text(line["chars"], chars[0]["x0"], facts["char_width"])
    else:
        text = to_logical_order(line["text"].strip())
        if facts["is_recognized"]:  # text recognition loses the small space behind a list number
            text = _TIGHT_LIST_NUMBER_PATTERN.sub(r"\1 ", text)
        facts["text"], has_bullet = _cut_off_bullet(text, fonts[0])
        if has_bullet:
            facts["has_bullet"] = True
    facts["first_word_width"] = _first_word_width(line["chars"], size)
    facts["word_starts"] = [
        char["x0"] for before, char in zip(line["chars"], line["chars"][1:])
        if char["text"].strip() and (not before["text"].strip() or char["x0"] - before["x1"] > 0.15 * size)]
    chars.sort(key=lambda char: char["x0"])
    facts["wide_gap_count"] = sum(right["x0"] - left["x1"] > 1.5 * size for left, right in zip(chars, chars[1:]))
    return facts


def _rebuild_monospaced_text(chars, left, char_width):
    """The text of a monospaced line, with the column gaps that the places of its characters show."""
    text, end, space_count = "", left, 0
    for char in sorted(chars, key=lambda char: char["x0"]):
        if not char["text"].strip():
            space_count = 1 if text else 0
            continue
        gap = " " * max(space_count, round((char["x0"] - end) / char_width))
        text += gap + PRIVATE_MARKS_PATTERN.sub("", char["text"])
        end, space_count = char["x1"], 0
    return text


def _cut_off_bullet(text, font_name):
    """(text without its bullet, True) for a line that starts with one, else (text, False)."""
    first_char = text[:1]
    symbol_font = _SYMBOL_FONT_PATTERN.search(font_name)
    # A Greek letter, a sum or the piece of a tall bracket in the font Symbol belongs to the text.
    is_symbol = symbol_font and (
        symbol_font[0].lower() != "symbol"
        or not first_char.isalpha()
        and (unicodedata.category(first_char or " ") != "Sm" or first_char in "→⋅∗")
        and not "\u239b" <= first_char <= "\u23b3")
    is_bullet = first_char in BULLET_CHARACTERS
    is_courier_circle = first_char == "o" and "ourier" in font_name
    if not is_bullet and not (text[1:2] == " " and (is_symbol or is_courier_circle)):
        return text, False
    if is_symbol and not is_bullet and (first_char.isnumeric() or first_char in MEANINGFUL_SYMBOLS):
        return text, True  # a cross or a number in a circle says something
    return text[1:].strip(), True


def _first_word_width(chars, size):
    """The width of the first word; of the first character in Chinese or Japanese, which can break anywhere."""
    start = end = None
    for char in chars:
        has_ink = char["text"].strip()
        if start is not None and (not has_ink or char["x0"] - end > 0.15 * size):
            break
        if has_ink:
            if start is None:
                start = char["x0"]
            end = char["x1"]
            if CJK_PATTERN.match(char["text"]):
                break
    return end - start


def _relative_line_gaps(lines):
    """The spaces between lines of which the second surely continues the first, in line heights."""
    if not lines:
        return []
    left, right = min(line["x0"] for line in lines), max(line["x1"] for line in lines)
    gaps = []
    for upper, lower in zip(lines, lines[1:]):
        is_full = upper["x1"] > right - 0.12 * (right - left)
        if lower["text"][:1].islower() and is_full and not _SENTENCE_END_PATTERN.search(upper["text"]):
            gap = (lower["top"] - upper["bottom"]) / (upper["bottom"] - upper["top"])
            if 0 < gap < 2.2:
                gaps.append(gap)
    return gaps


def _max_paragraph_gap(lines, line_height, usual_gap):
    """The largest space between two lines of one paragraph; theses and drafts are set with double spacing.

    ``usual_gap`` is that of the document in line heights, for a page with little text and no closer lines.
    """
    gaps = _relative_line_gaps(lines)
    if len(gaps) > 1:
        usual_gap = statistics.median(gaps)
    elif any(0 < lower["top"] - upper["bottom"] < 0.8 * line_height for upper, lower in zip(lines, lines[1:])):
        usual_gap = 0
    return max(0.8, usual_gap + 0.2) * line_height


def _set_right_limits(lines, right, line_height, paragraph_gap):
    """Set the ``right_limit`` each line could have filled, so a deliberate break is recognizable.

    That is the edge of the region, or the edge of an inset paragraph whose lines
    are long and mostly wrap there.
    """
    paragraphs: list[list[dict]] = []
    for line in lines:
        if paragraphs and -line_height < line["top"] - paragraphs[-1][-1]["bottom"] <= paragraph_gap:
            paragraphs[-1].append(line)
        else:
            paragraphs.append([line])
    for paragraph in paragraphs:
        edge = max(line["x1"] for line in paragraph)
        wrap_count = sum(not _is_deliberate_break(line, following, edge)
                         for line, following in zip(paragraph, paragraph[1:]))
        is_long = sum(len(line["text"]) for line in paragraph) >= 40 * len(paragraph)
        is_inset = is_long and (2 * wrap_count > len(paragraph) - 1 or len(paragraph) == 1)
        for line in paragraph:
            line["right_limit"] = edge if is_inset else right


def _mark_listed_lines(lines):
    """Set "is_listed" on the lines of lists with bullets: on slides their text is as large as a heading elsewhere."""
    for _size, run in groupby(lines, key=lambda line: round(line["size"], 1)):
        run = list(run)
        bullets = [index for index, line in enumerate(run) if line.get("has_bullet")]
        for line in run[bullets[0]:] if len(bullets) > 1 else ():
            line["is_listed"] = True


def _is_deliberate_break(line, following, right_limit):
    """True when the next line's first word would have fitted on this line, or both are set flush right."""
    size = line["size"]
    space_count = line["text"].count(" ")
    # Prose pasted with its own line ends is ragged, but it goes on in lower case.
    is_ragged_prose = space_count > 2 and following["text"][:1].islower() and re.match(
        r"[^\W\d_]+[,;.]?(?:\s|$)", following["text"])
    # On a scan, rows of a label and its value far to the right do not run on.
    center_shift = abs(line["x0"] + line["x1"] - following["x0"] - following["x1"])  # twice the distance
    goes_back_far = line["x0"] - following["x0"] > 8 * size and center_shift > 4 * size
    are_scanned_rows = (line["is_recognized"] and line["wide_gap_count"] and following["wide_gap_count"]
                        and space_count < 12)
    if goes_back_far or are_scanned_rows:
        return True
    if is_ragged_prose:
        return False
    has_room = line["x1"] + 0.75 * size + following["first_word_width"] < right_limit
    # Justified text beside a label ("Menetapkan : PERATURAN ...") is indented to its own first word.
    is_indented_to_word = any(abs(x - following["x0"]) < 1.5 for x in line["word_starts"])
    is_flush_right = abs(line["x1"] - following["x1"]) < 2 and following["x0"] - line["x0"] > 3 * size
    return has_room or is_flush_right and not is_indented_to_word


class _BlockBuilder:
    """Merges the sorted items of a reading region into paragraphs, headings, lists and code blocks.

    ``items`` are (top, x0, line of _describe_line | TableBlock | text). The result of build() holds
    text, _Heading and TableBlock entries in reading order.
    """

    def __init__(self, items, body_size, usual_gap, has_heading_tags=False):
        self.items = items
        self.has_heading_tags = has_heading_tags
        self.body_size = body_size
        lines = [item for _top, _x0, item in items if isinstance(item, dict)]
        if lines:
            self.left = min(line["x0"] for line in lines)
            self.right = max(line["x1"] for line in lines)
            self.line_height = statistics.median_high([line["bottom"] - line["top"] for line in lines])
            self.paragraph_gap = _max_paragraph_gap(lines, self.line_height, usual_gap)
            _set_right_limits(lines, self.right, self.line_height, self.paragraph_gap)
            _mark_listed_lines(lines)
        self.following_line_by_id = {id(line): following for line, following in zip(lines, lines[1:])}
        self.blocks: list[str | _Heading | TableBlock] = []
        self.tags_by_block: dict[int, tuple] = {}  # {index of a block: tag of its first line, tag of its last line}
        self.block_lines: list[dict] = []  # the lines of the open block
        self.block_kind = ""  # "code", "heading" or "text"
        self.list_style = ""  # the marker of a list item with 1 for its number: "-", "1.", "(1)", "a."; or ""
        self.list_indents: list[float] = []  # x of every level of the open list; empty outside a list

    def build(self):
        for _top, _x0, item in self.items:
            if not isinstance(item, dict):
                self._finish_block()
                self.list_indents = []
                self.blocks.append(item)
            elif any(char.isprintable() for char in item["text"]):
                if item.get("tag") is not None:
                    self._add_tagged_line(item)
                else:
                    self._add_line(item)
        self._finish_block()
        return self.blocks

    def _add_tagged_line(self, line):
        """Add a line to the open block when the document says that they belong together, else start a new one."""
        tag = line["tag"]
        previous = self.block_lines[-1] if self.block_lines else None
        if previous and previous.get("tag") is not None and previous["tag"].block == tag.block:
            self.block_lines.append(line)
            return
        self._finish_block()
        if tag.level:
            self.block_kind = "heading"
        else:
            self.block_kind = self._line_kind(line, self.following_line_by_id.get(id(line)), 0, False, False)
            if tag.is_list_item and self.block_kind == "heading":
                self.block_kind = "text"
        self.list_style = self._take_list_marker(line, None, False, False) if self.block_kind == "text" else ""
        self.block_lines.append(line)

    def _add_line(self, line):
        """Add a line to the open block, or finish that and start a new one."""
        if self.block_lines and self.block_lines[-1].get("tag") is not None:
            self._finish_block()
        previous = self.block_lines[-1] if self.block_lines else None
        following = self.following_line_by_id.get(id(line))
        gap = line["top"] - previous["bottom"] if previous else 0
        starts_paragraph = is_shifted = runs_on = False
        if previous:
            starts_paragraph, is_shifted, runs_on = self._compare_with_previous(previous, line, following, gap)
        is_division = _LAW_DIVISION_PATTERN.match(line["text"]) is not None
        if is_division and runs_on and abs(line["x0"] + line["x1"] - self.left - self.right) > 20:
            is_division = False  # not centred: the last words of a sentence
        kind = self._line_kind(line, following, gap, runs_on, is_division)
        list_style = self._take_list_marker(line, previous, is_shifted, runs_on) if kind == "text" else ""
        max_gap = 2.5 * self.line_height if self.block_kind == "code" else self.paragraph_gap
        if previous and (
            kind != self.block_kind
            or is_division
            or kind == "heading" and (abs(line["size"] - previous["size"]) >= 0.5
                                      or _NUMBERED_HEADING_PATTERN.match(line["text"]))
            or gap > max_gap
            or gap < -self.line_height  # the next column or a line beside this one
            or kind == "text" and (starts_paragraph or list_style)
        ):
            self._finish_block()
        if not self.block_lines:
            self.block_kind, self.list_style = kind, list_style
        self.block_lines.append(line)

    def _compare_with_previous(self, previous, line, following, gap):
        """Whether a line starts a new paragraph, is shifted sideways, and runs on from the line before it."""
        first = self.block_lines[0]
        text = previous["text"]
        is_closed = (self.list_style and text.endswith(";")
                     or _SENTENCE_END_PATTERN.search(text) and not _INITIAL_AT_END_PATTERN.search(text))
        is_broken = _is_deliberate_break(previous, line, previous["right_limit"])
        is_short = previous["x1"] < self.right - (self.right - self.left) * 0.12
        is_shifted = abs(line["x0"] - previous["x0"]) > 8
        # The second line of a list item, or of an entry in a list of sources.
        is_hanging_indent = len(self.block_lines) == 1 and line["x0"] > previous["x0"] and (
            self.list_style
            or not is_short and not is_broken and following and abs(following["x0"] - line["x0"]) < 1.5)
        # A paragraph ends at a sentence end that leaves room or is followed by an indent change.
        ends_sentence = is_closed and (is_short or is_shifted or is_broken) and not is_hanging_indent
        # Text that stood beside a label is over when a line goes back to the place of the label.
        is_back_at_label = (len(self.block_lines) > 1 and abs(line["x0"] - first["x0"]) < 3
                            and previous["x0"] > first["x0"] + 3 * line["size"])
        runs_on = not (is_closed or is_broken or gap > self.paragraph_gap)
        return ends_sentence or is_back_at_label, is_shifted, runs_on

    def _line_kind(self, line, following, gap, runs_on, is_division):
        """The kind of block that a line belongs to: code, heading or text."""
        if line["is_monospaced"]:
            return "code"
        if is_division or self._is_division_title(line, gap):
            return "heading"
        if line.get("is_listed"):
            return "text"
        if line["wide_gap_count"] > 1:  # labels side by side: a figure or a form, not a heading
            return "text"
        if line["size"] >= self.body_size * _HEADING_SIZE_RATIO:
            return "heading"
        if line["is_bold"] and len(line["text"]) <= 120:
            # A bold stretch inside a paragraph can fill a whole line.
            continues_text = runs_on and self.block_kind == "text"
            is_continued = (following and not following["is_bold"] and following["text"][:1].islower()
                            and not _is_deliberate_break(line, following, line["right_limit"]))
            if not continues_text and not is_continued:
                return "heading"
        return "text"

    def _is_division_title(self, line, gap):
        """True for the centred title below "BAB I", or below "Pasal 1" when it is no sentence."""
        if not self.block_lines or self.block_kind != "heading":
            return False
        first = self.block_lines[0]
        division = _LAW_DIVISION_PATTERN.match(first["text"])
        if not division or len(self.block_lines) >= 4 or gap > self.paragraph_gap:
            return False
        if abs(line["x0"] + line["x1"] - first["x0"] - first["x1"]) >= 6:
            return False
        is_inset = line["x0"] > self.left + 0.15 * (self.right - self.left)
        return bool(division[1]) or is_inset and not _SENTENCE_END_PATTERN.search(line["text"])

    def _take_list_marker(self, line, previous, is_shifted, runs_on):
        """The list style of a line, "" without a marker; a sign that stands for a bullet is cut off its text."""
        if line.get("has_bullet"):
            return "-"
        marker = LIST_MARKER_PATTERN.match(line["text"])
        if not marker:
            return ""
        if runs_on:  # a number at the start of a line may belong to the sentence
            is_outdented = is_shifted and len(self.block_lines) > 1 and line["x0"] < previous["x0"]
            if not (self.list_style or is_outdented) or _REFERENCE_WORD_PATTERN.search(previous["text"]):
                return ""
        style = re.sub(r"\d+", "1", marker.group().strip())
        if style in ("·", "–", "-", "*"):
            line["text"] = line["text"][marker.end():]
            return "-"
        return style

    def _finish_block(self):
        """Add the open block to the result; a list item is added to the list before it."""
        lines, self.block_lines = self.block_lines, []
        if not lines:
            return
        if self.block_kind == "code":
            block = _render_code(lines)
        else:
            block = self._join_block_lines(lines)
            tag = lines[0].get("tag")
            if self.list_style in ("-", "1.", "1)") or self.list_style and tag and tag.is_list_item:
                self._add_list_item(block, lines[0]["x0"])
                self._keep_tags(lines)
                return
            if self.block_kind == "heading" and (tag and tag.level or self._is_heading_text(block, lines)):
                if tag and not tag.level and self.has_heading_tags and not _SECTION_NUMBER_PATTERN.match(block):
                    block = f"**{block}**"
                else:
                    block = _Heading(block, lines[0]["size"], tag.level if tag else 0)
        self.list_indents = []
        self.blocks.append(block)
        if self.block_kind == "text":
            self._keep_tags(lines)

    def _keep_tags(self, lines):
        """Remember the tags of the first and the last line of the newest block."""
        index = len(self.blocks) - 1
        first_tag, _last_tag = self.tags_by_block.get(index, (lines[0].get("tag"), None))
        self.tags_by_block[index] = first_tag, lines[-1].get("tag")

    def _join_block_lines(self, lines):
        """The text of a block; deliberate line breaks stay."""
        text = lines[0]["text"]
        for line, following in zip(lines, lines[1:]):
            if self.block_kind != "heading" and (
                    _DOT_LEADER_PATTERN.search(line["text"] + "\n" + following["text"])
                    or _is_deliberate_break(line, following, line["right_limit"])):
                text += "  \n" + following["text"]
            else:
                text = join_lines(text, following["text"])
        return escape_page_text(text)

    def _is_heading_text(self, text, lines):
        """False for what looks like a heading but is too long, ends like a sentence or holds mostly numbers."""
        letter_count = sum(char.isalpha() for char in text)
        max_lines = 4 if lines[0]["size"] >= self.body_size * _HEADING_SIZE_RATIO else 2
        return (len(text) <= 200 and len(lines) <= max_lines and not text.endswith((".", ",", ";"))
                and letter_count >= 2 and 2 * letter_count >= len("".join(text.split()))
                and not _DOT_LEADER_PATTERN.search(text))

    def _add_list_item(self, text, x0):
        """Add an item to the open list, or start one; its level follows from its indent."""
        is_first = not self.list_indents
        while self.list_indents and self.list_indents[-1] > x0 + 4:
            self.list_indents.pop()
        if not self.list_indents or x0 > self.list_indents[-1] + 4:
            self.list_indents.append(x0)
        indent = "    " * (len(self.list_indents) - 1)
        item = indent + ("" if self.list_style in ("1.", "1)") else "- ") + text.replace("\n", "\n" + indent + "    ")
        if is_first:
            self.blocks.append(item)
        else:
            self.blocks[-1] += "\n" + item


def _render_code(lines):
    """A fenced code block of monospaced lines, with their indents."""
    left, char_width = min(line["x0"] for line in lines), lines[0]["char_width"]
    code = "\n".join(" " * round((line["x0"] - left) / char_width) + line["text"] for line in lines)
    return code_fence(code).rstrip("\n")


def _heading_levels(headings, body_size):
    """{twice the font size: heading level}: numbering decides first, then the size ranking."""
    sizes = {round(heading.size * 2) for heading in headings if heading.size >= body_size * _HEADING_SIZE_RATIO}
    levels = {size: rank for rank, size in enumerate(sorted(sizes, reverse=True), 1)}
    for heading in headings:
        number = _NUMBERED_HEADING_PATTERN.match(heading.text)
        if number and round(heading.size * 2) in levels:
            levels[round(heading.size * 2)] = number.group(1).count(".") + 2
    return levels


def _heading_markdown(heading, levels):
    number = _NUMBERED_HEADING_PATTERN.match(heading.text)
    if heading.level:
        level = heading.level
    elif number:
        level = number.group(1).count(".") + 2
    else:  # bold text at body size sits below every larger heading
        level = levels.get(round(heading.size * 2), max(2, len(levels) + 1))
    return "#" * min(level, 6) + " " + heading.text


def _region_lines(page):
    """(item, region) of every text line of a page."""
    return [(item, region) for region in page.regions for item in region if isinstance(item[2], dict)]


def _repeat_keys(line, side, page):
    """Keys that the same line has on another page: its text and its place, with "#" for a number that counts the pages.

    A number may be the one that counts the pages ("Page 3 GAO-04-559", "CRS-3", "iv"): it gives a key with the distance
    between it and the real number of the page. "Patient 1001", "INV-0001", "Class VII" and "10 March" can go up with the
    pages too, but are content. So the number has to be that of the page, or roman in small letters, or to stand apart
    from the text at one end, or the line has to say "page".
    """
    distance = line["top"] if side == "top" else page.height - line["bottom"]
    text = line["text"]
    texts = {(text.casefold(), None)}
    for number in _ANY_PAGE_NUMBER_PATTERN.finditer(text) if len(text) <= 200 else ():
        if _LABEL_BEFORE_NUMBER_PATTERN.search(text[:number.start()].casefold()):
            continue
        value = int(number[0]) if number[0].isdecimal() else _roman_value(number[0])
        is_apart = line["wide_gap_count"] and (number.start() == 0 or number.end() == len(text))
        if (number[0] != str(page.number) and number[0].isdecimal() and re.search(r"[^\W\d_]{2}", text)
                and not is_apart and not _PAGE_WORD_PATTERN.search(text)):
            continue
        texts.add(((text[:number.start()] + "#" + text[number.end():]).casefold(), value - page.number))
    # Two grids of 6 points, one moved by half a step: places less than 3 points apart share a step of one of them.
    places = (0, distance // 6), (1, (distance + 3) // 6)
    return {(side, *text_and_number, place) for text_and_number in texts for place in places}


def _roman_value(text):
    """The value of a roman number in small letters."""
    values = ["ivxl".index(letter) for letter in text]
    values = [(1, 5, 10, 50)[value] for value in values]
    return sum(-value if value < following else value for value, following in zip(values, values[1:] + [0]))


def _find_margin_lines(page, page_count_by_key, page_count):
    """The lines from each page edge inwards, up to the first one outside the margin.

    ``page_count_by_key`` tells on how many of the ``page_count`` pages a line stands at the same place. Such a line
    belongs to the margin even if it is tall, as a coat of arms with "PRESIDEN" and "- 2 -" below it.
    """
    from_top = sorted(_region_lines(page), key=lambda pair: pair[0][2]["top"])
    margin_lines = []
    for side, lines in (("top", from_top), ("bottom", from_top[::-1])):
        margin = []
        for item, region in lines:
            line = item[2]
            margin_line = _describe_margin_line(item, region, side, page, page_count_by_key)
            if side == "top":
                is_at_edge = line["bottom"] < page.height * 0.1
                is_in_margin = is_at_edge or margin_line.is_repeated and line["bottom"] < page.height * 0.2
            else:
                is_at_edge = is_in_margin = line["top"] > page.height * 0.88
            if is_in_margin and line["size"] >= min(_HEADING_SIZE_RATIO * page.body_size, _SLIDE_TEXT_SIZE):
                # The title of a few slides is no running head, one on half of all pages is. "Question 1" and
                # "Question 2" are two titles, a bare number is that of the page unless it is as large as a title.
                is_page_number = margin_line.number_key and line["size"] < _SLIDE_TEXT_SIZE
                is_in_margin = margin_line.is_repeated and 2 * max(
                    page_count_by_key[key] for key in margin_line.repeat_keys if is_page_number or key[2] is None
                ) >= page_count
            if not is_in_margin:
                # Lines that run on into the text belong to it, but not a page number, or a head of most pages close
                # above new text. In a form that fills every page, the text repeats too.
                while margin and _gap_between(margin[-1].item[2], line) < 0.8 * line["size"]:
                    last = margin[-1]
                    is_head = side == "top" and 2 * last.page_count > page_count and not margin_line.is_repeated
                    if last.is_at_edge and last.is_repeated and (last.number_key or is_head):
                        break
                    line = margin.pop().item[2]
                break
            margin_line.is_at_edge = is_at_edge
            margin.append(margin_line)
        margin_lines += margin
    return margin_lines


def _gap_between(line, other):
    """The height of the empty space between two lines; negative when they stand side by side."""
    return max(line["top"] - other["bottom"], other["top"] - line["bottom"])


def _describe_margin_line(item, region, side, page, page_count_by_key):
    line = item[2]
    text = line["text"]
    number = _NUMBER_AT_EDGE_PATTERN.search(text)
    number_key = None
    if number and len(text) <= 80:
        stands_alone = line["wide_gap_count"] or not re.search(r"[^\W\d_]{2}", text)
        has_label = _LABEL_BEFORE_NUMBER_PATTERN.search(text[:number.start()].casefold())
        if stands_alone and not has_label or _PAGE_WORD_PATTERN.search(text):
            number_key = side, int(number.group()) - page.number
    repeat_keys = _repeat_keys(line, side, page)
    return _MarginLine(item, region, side, repeat_keys, number_key,
                       max(page_count_by_key[key] for key in repeat_keys))


def _drop_running_lines(pages):
    """Remove page numbers, and margin lines repeated on three or more pages after their first use.

    A line also counts as repeated when the number at its start or end follows the page
    count on three or more pages: running heads change their text with each section.
    Such a line stays once if it holds a word that stands nowhere else.
    Returns how many lines were removed.
    """
    page_count_by_key = Counter()
    for page in pages:
        keys = set()
        for (_top, _x0, line), _region in _region_lines(page):
            if line["bottom"] < 0.3 * page.height:  # the margin and the text below it
                keys |= _repeat_keys(line, "top", page)
            elif line["top"] > 0.8 * page.height:
                keys |= _repeat_keys(line, "bottom", page)
        page_count_by_key.update(keys)
    margins = [_find_margin_lines(page, page_count_by_key, len(pages)) for page in pages]
    page_count_by_number = Counter(
        key for margin in margins for key in {line.number_key for line in margin if line.number_key})
    # The first lines of the page after each page: one of them starts with the catchword ("Pasal 5 . . .").
    next_page_starts = [[item[2]["text"] for item, _region in _region_lines(page)][:8] for page in pages[1:]] + [[]]
    margin_line_ids = {id(line.item) for margin in margins for line in margin}
    words_of_text = {word for page in pages for item, _region in _region_lines(page) if id(item) not in margin_line_ids
                     for word in _WORD_PATTERN.findall(item[2]["text"].casefold())}
    kept_keys, dropped_count = set(), 0
    for page, margin, next_lines in zip(pages, margins, next_page_starts):
        if len(margin) == sum(map(len, page.regions)):
            continue  # never empty a page
        for line in margin:
            text = line.item[2]["text"]
            page_count = page_count_by_number[line.number_key] if line.number_key else line.page_count
            was_kept_before = any(key in kept_keys and page_count_by_key[key] >= 3 for key in line.repeat_keys)
            counts_pages = (line.number_key and page_count >= 3
                            and words_of_text.issuperset(_WORD_PATTERN.findall(_PAGE_WORD_PATTERN.sub("", text.casefold()))))
            if (was_kept_before or counts_pages or _is_page_number(line, page, page_count)
                    or line.side == "bottom" and _is_catchword(text, next_lines)):
                line.region.remove(line.item)
                dropped_count += 1
            else:
                kept_keys |= line.repeat_keys
    return dropped_count + _drop_watermarks(pages)


def _is_page_number(line, page, page_count):
    """True for a margin line that holds only a page number; ``page_count`` tells on how many pages it goes on."""
    text = line.item[2]["text"]
    if not _PAGE_NUMBER_PATTERN.match(text):
        return False
    if text.isdecimal() and int(text) != page.number and page_count < 2:
        return False  # a bare number that does not count the pages may be an amount
    return line.side == "bottom" or page_count >= 3 or _DASHED_PAGE_NUMBER_PATTERN.match(text) is not None


def _is_catchword(text, next_lines):
    """True when a line announces the start of one of the first lines on the next page."""
    catchword = _CATCHWORD_PATTERN.match(text)
    return catchword is not None and any(line.startswith(catchword[1]) for line in next_lines)


def _drop_watermarks(pages):
    """Remove rotated lines that stand on three or more pages after their first use; returns how many."""
    page_count_by_text = Counter(text for page in pages for text in {text for *_place, text in page.rotated_lines})
    kept_texts, dropped_count = set(), 0
    for page in pages:
        for item in [item for item in page.rotated_lines if page_count_by_text[item[2]] >= 3]:
            if item[2] in kept_texts:
                page.rotated_lines.remove(item)
                dropped_count += 1
            kept_texts.add(item[2])
    return dropped_count


def _drop_shadow_copies(chars):
    """The characters without those that draw a shadow or a bold look: the same letter again, almost in its place."""
    # A grid of squares twice as wide as the reach: a place in reach is in one of at most four squares.
    position_by_square, kept = {}, []
    for char in chars:
        x, y, reach = char["x0"], char["top"], 0.08 * char["size"] or 0.1
        letter, step = (char["text"], char["fontname"]), 2 * reach
        left, right, high, low = (x - reach) // step, (x + reach) // step, (y - reach) // step, (y + reach) // step
        reach_x = min(reach, 0.4 * (char["x1"] - x))
        for square in {(letter, left, high), (letter, right, high), (letter, left, low), (letter, right, low)}:
            other = position_by_square.get(square)
            if other and abs(other[0] - x) <= reach_x and abs(other[1] - y) <= reach:
                break
        else:
            position_by_square[letter, x // step, y // step] = x, y
            kept.append(char)
    return kept


def _new_media_token():
    return _MEDIA_TOKEN_PREFIX + uuid4().hex.upper()


def _outside_boxes(items, boxes):
    """The characters or words whose centre lies in none of the boxes."""
    if not boxes:
        return items
    return [item for item in items if not any(
        box[0] <= (item["x0"] + item["x1"]) / 2 <= box[2] and box[1] <= (item["top"] + item["bottom"]) / 2 <= box[3]
        for box in boxes)]


def _has_invisible_text(page, chars):
    """True when five or more letters stand outside the visible part of the page, or are drawn without color."""
    left, top, right, bottom = page.cropbox
    outside_count = 0
    if right > left and bottom > top:
        outside_count = sum(
            not (left <= (char["x0"] + char["x1"]) / 2 <= right and top <= (char["top"] + char["bottom"]) / 2 <= bottom)
            for char in chars if char["text"].isalnum())
    # Invisible letters on a picture are the text layer of what it shows.
    pictures = page.images[:300]
    hidden_count = sum(
        is_in_hidden_layer or not any(
            picture["x0"] <= (char["x0"] + char["x1"]) / 2 <= picture["x1"]
            and picture["top"] <= (char["top"] + char["bottom"]) / 2 <= picture["bottom"] for picture in pictures)
        for char, is_in_hidden_layer in page.invisible_chars[:5000])
    return hidden_count + outside_count >= 5


def _correct_chars(chars):
    """Replace, in place, characters that a font maps to the wrong text, and mark slanted ones as not upright."""
    for char in chars:
        text = char["text"]
        if text == "\xad":  # a drawn hyphen; some fonts map it to the invisible one
            char["text"] = "-"
        elif text in TEX_LIGATURES and TEX_TEXT_FONT_PATTERN.search(char.get("fontname", "")):
            char["text"] = TEX_LIGATURES[text]
        elif text.startswith("(cid:") and re.search("wingding|dingbat|sanssymbols", char.get("fontname", ""), re.I):
            char["text"] = "•"
        if char["matrix"][1] and is_slanted(char):
            char["upright"] = False


def _rename_text_layer_fonts(chars):
    """Give the text layer of a scan another font name, so that it is not taken for code.

    It is Courier by name, but each word is squeezed to its place in the picture: the widths of its characters differ.
    """
    chars_by_font: dict[str, list] = {}
    for char in chars:
        if char["text"].strip() and char["size"] > 0 and font_style(char.get("fontname", ""))[1]:
            chars_by_font.setdefault(char["fontname"], []).append(char)
    for font_chars in chars_by_font.values():
        widths = sorted((char["x1"] - char["x0"]) / char["size"] for char in font_chars)
        if len(widths) > 20 and widths[len(widths) * 9 // 10] - widths[len(widths) // 10] > 0.03:
            for char in font_chars:
                char["fontname"] = "Text layer"


def _page_body_size(sizes):
    """The font size of the body text of a page; 0 when too little text (a title page) cannot tell."""
    if len(sizes) < 400:
        return 0.0
    # A size that sets a quarter of the page is text, not headings.
    count_by_size = Counter(round(size * 2) / 2 for size in sizes)
    frequent_sizes = [size for size, count in count_by_size.items() if 4 * count >= len(sizes)]
    return max([statistics.median(sizes), *frequent_sizes])


def _text_missed_by_layout(document, index, regions):
    """PDFium's text for a page whose layout output holds under half of PDFium's words, else None."""
    text = pdfium_page_text(document, index) if document is not None else None
    if text is None:
        return None
    expected = {word.lower() for word in WORD_PATTERN.findall(text)}
    produced = set()
    for region in regions:
        for _top, _x0, item in region:
            if isinstance(item, dict):
                content = item["text"]
            elif isinstance(item, str):
                content = item
            else:
                content = " ".join(cell.text for row in item.rows for cell in row)
            produced.update(word.lower() for word in WORD_PATTERN.findall(PRIVATE_MARKS_PATTERN.sub("", content)))
    # Both readers can mis-decode a font; switch only when the layout output is
    # short of words, not merely different from PDFium's.
    has_few_words = len(expected) < 10 and produced
    if has_few_words or 2 * len(expected & produced) >= len(expected) or 2 * len(produced) >= len(expected):
        return None
    return "\n\n".join(escape_page_text(line.strip()) for line in text.split("\n") if line.strip())


class _PageReader:
    """Reads one page: its tables, its lines of text in reading order, and the places of its pictures.

    ``counts`` and ``media_slots`` are those of the document and grow with every page. A page set sideways
    is read a second time with ``is_turned_upright``.
    """

    def __init__(self, page, number, pdfium_document, options, counts, media_slots, tag_reader,
                 is_turned_upright=False):
        self.page = page
        self.tag_reader = tag_reader
        self.tags = tag_reader.read_page(page)  # {number of a mark on the page: TextTag}
        self.number = number
        self.pdfium_document = pdfium_document
        self.options = options
        self.counts = counts
        self.media_slots = media_slots
        self.is_turned_upright = is_turned_upright
        self.is_scanned = False
        self.tables: list[TableBlock] = []
        self.text_tables = []  # (box, Markdown) of the tables that only the places of their words show
        self.taken_boxes = []  # of all tables found so far
        self.words = []  # those outside the tables found so far
        self.bold_rows = self.monospaced_rows = frozenset()  # bottom edges, rounded, of rows in such a font
        self.is_mostly_bold = False

    def read(self):
        """The _PageRecord of the page, and how many characters it has of each font size."""
        page = self.page
        page._objects = read_page_objects(page)
        chars = [char for char in page.chars if char.get("text", "")]
        can_recognize = not self.is_turned_upright and self.pdfium_document is not None
        if can_recognize and is_scan(page, chars, self.pdfium_document):
            chars = self._recognize_text(chars)
        turn = 0 if self.is_turned_upright or self.is_scanned else page_rotation(chars)
        if can_recognize and not self.is_scanned and not turn:
            self.counts["ocr_tables"] += add_tables_in_pictures(page, self.pdfium_document, self.number - 1)
            chars = [char for char in page.chars if char.get("text", "")]
        if turn:
            return self._read_turned_page(turn)
        has_invisible_text = (not self.is_scanned and not is_covered_by_pictures(page)
                              and _has_invisible_text(page, chars))
        chars = self._prepare_chars(chars)
        # The lines of very small print stand closer than pdfplumber's 3 points.
        line_step = min(3, 0.4 * statistics.median([char["size"] for char in chars])) if chars else 3
        self.words = [word for word in text_words(page.chars, line_step) if word.get("upright", True)]

        self.tables, rule_tables = find_ruled_tables(page, self.number, self.words, self.counts, self.options)
        if self.tags:
            self.tables = apply_tagged_tables(page, self.number, self.words, self.tables, self.tags, self.tag_reader)
            tagged_boxes = [table.bbox for table in self.tables if table.part]
            rule_tables = [table for table in rule_tables if not any(boxes_overlap(table[0], box) for box in tagged_boxes)]
        self.taken_boxes = [table.bbox for table in self.tables]
        picture_items = []
        if self.options.pdf_mode == "images" and not self.is_scanned:
            drawing_items, rule_tables = self._place_drawings(rule_tables)
            picture_items = drawing_items + self._place_pictures()
        free_chars = _outside_boxes(page.chars, self.taken_boxes)
        # Sideways and slanted characters would be read as reversed lines, or into the lines they cross.
        rotated_chars = [char for char in free_chars if not char.get("upright", True) and char.get("text", "")]
        self._add_text_tables(rule_tables)
        placed_chars = [((char["x0"] + char["x1"]) / 2, (char["top"] + char["bottom"]) / 2, char)
                        for char in _outside_boxes(free_chars, self.taken_boxes) if char.get("upright", True)]
        line_numbers = find_margin_line_numbers(self.words, page.width, page.height)
        if line_numbers:
            self.words = [word for word in self.words if word not in line_numbers]
            placed_chars = [(x, y, char) for x, y, char in placed_chars if not any(
                word["x0"] <= x <= word["x1"] and word["top"] <= y <= word["bottom"] for word in line_numbers)]
        inked_chars = [char for char in chars if char["text"].strip()]
        self._find_row_styles(inked_chars)
        self._find_page_wide_tables()

        regions = [self._read_region(box, placed_chars, picture_items, line_step) for box in self._find_region_boxes()]
        if line_numbers:
            regions.append([(page.height, 0.0, " ".join(word["text"] for word in line_numbers))])
        rotated_lines = [(page.height, 0.0, line) for line in read_rotated_text(rotated_chars, page.width, page.height)]
        if rotated_lines:
            self.counts["rotated_pages"] += not self.is_turned_upright
            regions.append(rotated_lines)
        regions = self._add_hidden_content(regions, has_invisible_text)
        media_token = None
        if self.options.pdf_mode == "pages" or (self.is_scanned and self.options.pdf_mode == "images"):
            media_token = _new_media_token()
            self.media_slots.append(PageMediaSlot(media_token, self.number))
        sizes = [float(char["size"]) for char in inked_chars]
        record = _PageRecord(self.number, float(page.height), _page_body_size(sizes), regions, self.tables,
                             media_token, rotated_lines)
        return record, Counter(round(size, 1) for size in sizes)

    def _recognize_text(self, chars):
        """Read a page that is a picture of text with OCR; returns the characters it has then."""
        has_read_text = recognize_page_text(self.page, self.pdfium_document, self.number - 1, self.counts)
        self.counts["ocr_pages"] += has_read_text
        self.is_scanned = has_read_text or (
            is_covered_by_pictures(self.page) and not any(char["text"].strip() for char in chars))
        return self.page.chars

    def _read_turned_page(self, turn):
        """Read a page set sideways the way a reader would turn it, by ``turn`` degrees."""
        page = self.page
        self.counts["rotated_pages"] += 1
        slot_count = len(self.media_slots)
        page.page_obj.rotate = page.page_obj.attrs["Rotate"] = (page.rotation + turn) % 360
        upright_page = type(page)(page.pdf, page.page_obj, page.page_number, page.initial_doctop)
        result = _PageReader(upright_page, self.number, self.pdfium_document, self.options, self.counts,
                             self.media_slots, self.tag_reader, is_turned_upright=True).read()
        self.media_slots[slot_count:] = [
            replace(slot, bbox=rotate_box_back(slot.bbox, turn, page.width, page.height)) if slot.bbox else slot
            for slot in self.media_slots[slot_count:]]
        return result

    def _prepare_chars(self, chars):
        """Repair the characters of the page and put them back into it."""
        chars = _drop_shadow_copies(chars)
        _correct_chars(chars)
        _rename_text_layer_fonts(chars)
        align_baselines(chars)
        level_list_markers(chars)
        self.page._objects["char"] = chars = repair_word_spaces(chars)
        mark_superscripts(chars)
        return chars

    def _place_drawings(self, rule_tables):
        """Give every chart and diagram made of lines a token; returns their items and the tables that are no chart.

        The numbers along the axes of a chart say nothing without it: they become the description of its picture.
        The text of a diagram stays in the text of the page.
        """
        self.tables = without_chart_grids(self.page, self.tables)
        self.taken_boxes = [table.bbox for table in self.tables]
        drawing_items: list[tuple[float, float, str]] = []
        for drawing in find_drawings(self.page, _outside_boxes(self.words, self.taken_boxes), self.taken_boxes):
            if drawing.is_chart:
                rule_tables = [table for table in rule_tables if not boxes_overlap(table[0], drawing.bbox)]
                self.taken_boxes.append(drawing.bbox)
            elif any(boxes_overlap(box, drawing.bbox) for box, _markdown in rule_tables):
                continue  # the shading of a table
            token = _new_media_token()
            drawing_items.append((drawing.bbox[1], drawing.bbox[0], token))
            self.media_slots.append(PageMediaSlot(token, self.number, drawing.bbox, drawing_text=drawing.chart_text))
            self.counts["drawings"] += 1
        self.words = _outside_boxes(self.words, self.taken_boxes)
        return drawing_items, rule_tables

    def _place_pictures(self):
        """Give every picture a token: in the table cell that holds it, else as an item (top, x0, token)."""
        picture_items: list[tuple[float, float, str]] = []
        for image in self.page.images:
            bbox = x0, top, x1, bottom = (
                float(image["x0"]), float(image["top"]), float(image["x1"]), float(image["bottom"]))
            token = _new_media_token()
            cell = self._find_cell(bbox)
            if cell is not None:
                cell.media_tokens.append(token)
                self.media_slots.append(PageMediaSlot(token, self.number, bbox, html=True))
            else:
                picture_items.append((top, x0, token))
                self.media_slots.append(PageMediaSlot(token, self.number, bbox))
        return picture_items

    def _find_cell(self, picture_box):
        """The cell of a ruled table that holds the middle of a picture, or None."""
        left, upper, right, lower = picture_box
        x, y = (left + right) / 2, (upper + lower) / 2
        for table in self.tables:
            if (left < table.bbox[0] + 3 and upper < table.bbox[1] + 3
                    and table.bbox[2] - 3 < right and table.bbox[3] - 3 < lower):
                continue  # the picture shows the table or lies behind it
            for row in table.rows:
                for cell in row:
                    if cell.bbox is None:
                        continue
                    x0, top, x1, bottom = cell.bbox
                    if x0 <= x <= x1 and top <= y <= bottom:
                        return cell
        return None

    def _without_cut_paragraphs(self, tables):
        """The tables, as (box, Markdown), without lists and those whose rows are only the lines of tagged paragraphs."""
        tables = [table for table in tables if not is_bulleted_list(table[1])]
        kept = []
        for box, markdown in tables if self.tags else ():
            x0, top, x1, bottom = box
            rows_by_block: dict[int, set] = {}
            for char in self.page.chars:
                tag = self.tags.get(char.get("mcid"))
                if (tag is not None and char["text"].strip() and x0 <= (char["x0"] + char["x1"]) / 2 <= x1
                        and top <= (char["top"] + char["bottom"]) / 2 <= bottom):
                    rows_by_block.setdefault(tag.block, set()).add(round(char["bottom"]))
            row_count = len(set().union(*rows_by_block.values()))
            if sum(len(rows) - 1 for rows in rows_by_block.values()) <= _MAX_CUT_ROWS * row_count:
                kept.append((box, markdown))
        return kept if self.tags else tables

    def _add_text_tables(self, tables):
        """Keep tables, as (box, Markdown), and take their words out of the free ones."""
        tables = self._without_cut_paragraphs(tables)
        self.text_tables += tables
        self.taken_boxes += [bbox for bbox, _markdown in tables]
        self.words = _outside_boxes(self.words, self.taken_boxes)

    def _find_row_styles(self, inked_chars):
        """Find the rows set all in a bold or all in a monospaced font, and whether the page is mostly bold."""
        styles_by_row: dict[int, set] = {}
        bold_count = 0
        for char in inked_chars:
            style = font_style(char.get("fontname", ""))
            styles_by_row.setdefault(round(char["bottom"]), set()).add(style)
            bold_count += style[0]
        self.bold_rows = {row for row, styles in styles_by_row.items() if all(is_bold for is_bold, _ in styles)}
        self.monospaced_rows = {
            row for row, styles in styles_by_row.items() if all(is_monospaced for _, is_monospaced in styles)}
        self.is_mostly_bold = 2 * bold_count > len(inked_chars)

    def _find_page_wide_tables(self):
        """Find tables without rules across the page, before column detection would cut them in two."""
        # Long cells are more likely the columns of the page.
        self._add_text_tables(find_aligned_tables(
            self.words, self.bold_rows, self.monospaced_rows, 3, 5,
            lambda box: is_text_in_columns(self.words, box) or crosses_text_columns(self.words, box)))
        self._add_text_tables(find_name_value_lists(self.words, self.bold_rows, self.monospaced_rows))

    def _find_region_boxes(self):
        """The reading regions of the page in reading order, as (left, right, top, bottom)."""
        page_left, page_top, page_right, page_bottom = self.page.bbox
        if self.options.pdf_columns == 1:
            boxes = [(page_left, page_right, page_top, page_bottom)]
        elif self.options.pdf_columns == 2:
            middle = (page_left + page_right) / 2
            boxes = [(page_left, middle, page_top, page_bottom), (middle, page_right, page_top, page_bottom)]
        else:
            # A table across the gutter separates the columns above it from those below.
            tables = [dict(zip(("x0", "top", "x1", "bottom"), box), text="") for box in self.taken_boxes]
            boxes = split_into_columns(self.words + tables, page_left, page_right, page_top, page_bottom)
        self.counts["two_column_pages"] += any(left > page_left for left, *_rest in boxes)
        return boxes

    def _read_region(self, box, placed_chars, picture_items, line_step):
        """The lines, tables and pictures of a reading region as items (top, x0, content), from top to bottom."""
        left, right, top, bottom = box
        self._find_region_tables(box)
        region_chars = [char for x, y, char in placed_chars if left <= x < right and top <= y < bottom]
        items: list[tuple[float, float, object]] = []
        for line in text_lines(_outside_boxes(region_chars, self.taken_boxes), line_step):
            facts = _describe_line(line)
            facts["is_bold"] = facts["is_bold"] and not self.is_mostly_bold
            facts["tag"] = main_tag(line["chars"], self.tags) if self.tags else None
            items.append((line["top"], line["x0"], facts))
        page_left, page_top, page_right, page_bottom = self.page.bbox
        for bbox, table in [(table.bbox, table) for table in self.tables] + self.text_tables:
            # A rule can lie outside the page; its table still belongs to the region at that corner.
            x0 = min(max(bbox[0], page_left), page_right - 1)
            y0 = min(max(bbox[1], page_top), page_bottom - 1)
            if left <= x0 < right and top <= y0 < bottom:
                items.append((y0, x0, table))
        items.extend(item for item in picture_items if left <= item[1] < right and top <= item[0] < bottom)
        items.sort(key=lambda item: (item[0], item[1]))
        return items

    def _find_region_tables(self, box):
        """Find the tables without rules that are no wider than a reading region."""
        left, right, top, bottom = box

        def inside(words):
            return [word for word in words if left <= (word["x0"] + word["x1"]) / 2 < right
                    and top <= (word["top"] + word["bottom"]) / 2 < bottom]

        aligned_tables = self._without_cut_paragraphs(
            find_aligned_tables(inside(self.words), self.bold_rows, self.monospaced_rows, 2, 6))
        self.taken_boxes += [bbox for bbox, _markdown in aligned_tables]
        free_words = _outside_boxes(self.words, self.taken_boxes)
        two_column_lines = self._without_cut_paragraphs(
            find_two_column_lines(inside(free_words), self.monospaced_rows))
        self.taken_boxes += [bbox for bbox, _markdown in two_column_lines]
        # Their first line can reach over the edge of this region; the region before it is already written.
        self.text_tables += [((max(bbox[0], left), max(bbox[1], top), *bbox[2:]), markdown)
                             for bbox, markdown in aligned_tables + two_column_lines]

    def _add_hidden_content(self, regions, has_invisible_text):
        """Add links, form fields and comments; where the layout missed most text, put PDFium's in its place."""
        page, counts = self.page, self.counts
        try:
            annotations = reduce_annotations(page)
        except (KeyError, TypeError, ValueError):  # an annotation without /Rect
            annotations = []
            counts["bad_annotations"] += 1
        # reduce_annotations sets both marks.
        counts["invisible_text_pages"] += has_invisible_text or getattr(page, "hidden_comment", False)
        counts["media"] += getattr(page, "media", False)
        annotation_text = annotations_to_markdown(annotations, page) if annotations else ""
        plain_text = None if self.is_scanned else _text_missed_by_layout(
            self.pdfium_document, self.number - 1, regions)
        if plain_text is not None:
            counts["fallback_pages"] += 1
            tables_and_pictures = [
                [item for item in region if isinstance(item[2], TableBlock)
                 or isinstance(item[2], str) and item[2].startswith(_MEDIA_TOKEN_PREFIX)] for region in regions]
            regions = [[(0.0, 0.0, plain_text)], *tables_and_pictures]
        if annotation_text:
            counts["annotated_pages"] += 1
            regions.append([(page.height, 0.0, annotation_text)])
        return regions


def _median_size(count_by_size):
    """The font size in the middle of all characters of the document; 0 without any."""
    total = sum(count_by_size.values())
    size = count = 0
    for size in sorted(count_by_size):
        count += count_by_size[size]
        if 2 * count >= total:
            break
    return size


def _has_wrong_tags(pages):
    """Whether the tags of a document contradict what its pages show: some programs tag every line as a paragraph."""
    return any(wrong > 3 and wrong > _MAX_WRONG_TAGS * (right + wrong) for right, wrong in _compare_tags(pages))


def _compare_tags(pages):
    """((right, wrong) for lines that surely run on, (right, wrong) for lines that surely start something new)."""
    counts = Counter()
    for page in pages:
        for region in page.regions:
            lines = [item for _top, _x0, item in region if isinstance(item, dict)]
            for line, following in zip(lines, lines[1:]):
                tag, next_tag = line.get("tag"), following.get("tag")
                if tag is None or next_tag is None or tag.cell != next_tag.cell or next_tag.is_list_item:
                    continue
                is_same = tag.block == next_tag.block
                gap = (following["top"] - line["bottom"]) / (line["bottom"] - line["top"])
                sizes = sorted((line["size"], following["size"]))
                if gap > 2 or gap > 0 and sizes[1] > 1.3 * sizes[0]:
                    counts["new", is_same] += 1
                elif (gap < 1 and following["text"][:1].islower() and not _SENTENCE_END_PATTERN.search(line["text"])
                        and line["x1"] - line["x0"] > 20 * line["size"]
                        and abs(line["x0"] - following["x0"]) < line["size"]):
                    counts["on", not is_same] += 1
    return (counts["on", False], counts["on", True]), (counts["new", False], counts["new", True])


def _has_heading_tags(pages, usual_gap):
    """Whether the author of a tagged document marked its headings; many only make them bold or large."""
    tagged_count = untagged_count = 0
    for page in pages:
        for region in page.regions:
            if any(isinstance(item, dict) and item.get("tag") is not None for _top, _x0, item in region):
                builder = _BlockBuilder(region, page.body_size, usual_gap)
                for block in builder.build():
                    if isinstance(block, _Heading):
                        tagged_count += block.level > 0
                        untagged_count += block.level == 0
    return tagged_count > _MIN_HEADING_TAGS * untagged_count


def _join_cut_paragraphs(regions):
    """Join each paragraph that goes on in the next column or on the next page; the document tells which do.

    ``regions`` are (blocks, tags_by_block of the _BlockBuilder) in reading order.
    """
    place_by_part = {}  # {number of a paragraph: (blocks, index) of its text so far}
    for blocks, tags_by_block in regions:
        for index, (first_tag, last_tag) in tags_by_block.items():
            if first_tag is not None and first_tag.block in place_by_part:
                earlier_blocks, earlier_index = place_by_part[first_tag.block]
                earlier_blocks[earlier_index] = join_lines(earlier_blocks[earlier_index], blocks[index])
                blocks[index] = ""
                if last_tag is not None:
                    place_by_part[last_tag.block] = earlier_blocks, earlier_index
            elif last_tag is not None:
                place_by_part[last_tag.block] = blocks, index


def _usual_line_gap(pages):
    """The usual space between the lines of a paragraph, in line heights; 0 when too few lines can tell."""
    gaps = [gap for page in pages for region in page.regions
            for gap in _relative_line_gaps([item for _top, _x0, item in region if isinstance(item, dict)])]
    return statistics.median(gaps) if len(gaps) > 5 else 0


class PdfConverter:
    """Converts a PDF; PDFium's plain text stands in when pdfminer cannot read the file."""

    def __init__(self, options):
        self.options = options

    def convert(self, source):
        from pdfminer.psexceptions import PSException
        from pdfplumber.utils.exceptions import MalformedPDFException, PdfminerException
        try:
            result = self._convert_with_layout(source)
        except (PdfminerException, MalformedPDFException, PSException, TypeError, AttributeError, IndexError):
            # pdfminer and pdfplumber reject some files that PDFium reads: without a MediaBox, packed with Brotli, with
            # values of the wrong type, or with damaged annotations.
            import pypdfium2 as pdfium
            try:
                result = self._convert_to_plain_text(source)
            except pdfium.PdfiumError:
                raise UnsupportedSource(DAMAGED_MESSAGE) from None
        return append_attached_files(result, source, self.options)

    def _convert_to_plain_text(self, source):
        """The text of every page as PDFium gives it, without layout."""
        import pypdfium2 as pdfium
        document = pdfium.PdfDocument(str(source))
        sections = []
        unreadable_pages = []
        try:
            if len(document) > self.options.max_pdf_pages:
                raise ValueError("PDF exceeds max_pdf_pages")
            for number in range(1, len(document) + 1):
                text = pdfium_page_text(document, number - 1)
                if text is None:
                    unreadable_pages.append(number)
                    continue
                body = escape_page_text(text.strip())
                if body:
                    sections.append(self._with_page_mark(number, body))
            if unreadable_pages and len(unreadable_pages) == len(document):
                raise pdfium.PdfiumError("no page could be loaded")
        finally:
            document.close()
        warnings = ["PDF layout analysis failed on this file; plain text was extracted "
                    "without tables, headings, or reading-order repair."]
        if unreadable_pages:
            page_numbers = ", ".join(map(str, unreadable_pages))
            warnings.append(f"PDF page(s) {page_numbers} could not be loaded and were left out.")
        if not sections:
            warnings.append(NO_TEXT_MESSAGE)
        return ConversionResult(source, "pdf", resolve_private_marks("\n\n".join(sections)), tuple(warnings))

    def _with_page_mark(self, number, body):
        """A page with its number before it; readable exports keep page boundaries out of the heading outline."""
        mark = f"## Page {number}" if self.options.metadata_mode == "embedded" else f"<!-- Page {number} -->"
        return f"{mark}\n\n{body}"

    def _convert_with_layout(self, source):
        """Read all pages, then join their lines and tables with what the whole document shows."""
        counts: Counter = Counter()  # by the keys of _WARNING_BY_COUNT
        media_slots: list[PageMediaSlot] = []
        pages, count_by_size, damaged_pages = self._read_pages(source, counts, media_slots)
        median_size = _median_size(count_by_size)
        for page in pages:
            page.body_size = max(page.body_size, median_size)
        counts["running_lines"] = _drop_running_lines(pages)
        usual_gap = _usual_line_gap(pages)
        if _has_wrong_tags(pages):
            for (_top, _x0, line), _region in (pair for page in pages for pair in _region_lines(page)):
                line["tag"] = None
        has_heading_tags = _has_heading_tags(pages, usual_gap)
        blocks_by_page, tags_by_region = [], []
        for page in pages:
            builders = [_BlockBuilder(region, page.body_size, usual_gap, has_heading_tags) for region in page.regions]
            blocks_by_page.append([builder.build() for builder in builders])
            tags_by_region += [(builder.blocks, builder.tags_by_block) for builder in builders]
        _join_cut_paragraphs(tags_by_region)
        headings = [block for regions in blocks_by_page for blocks in regions for block in blocks
                    if isinstance(block, _Heading)]
        levels = _heading_levels(headings, median_size)
        counts["joined_tables"] = join_continued_tables(pages)
        counts["repaired_words"] = sum(
            table.repair_count for page in pages for table in page.tables if not table.suppressed)

        sections: list[str] = []
        for page, regions in zip(pages, blocks_by_page):
            parts = [self._render_blocks(blocks, levels) for blocks in regions] + [page.media_token]
            body = "\n\n".join(part for part in parts if part)
            if body:
                sections.append(self._with_page_mark(page.number, body))
        markdown = resolve_private_marks("\n\n".join(sections))
        details = {
            **counts,
            "damaged_pages": ", ".join(map(str, damaged_pages[:20])),
            "has_no_text": not count_by_size,
            "unmapped_chars": len(re.findall(r"\(cid:\d+\)", markdown)),
        }
        warnings = tuple(message.format(details[key]) for key, message in _WARNING_BY_COUNT.items() if details.get(key))
        return ConversionResult(source, "pdf", markdown, warnings, page_media_slots=tuple(media_slots))

    def _read_pages(self, source, counts, media_slots):
        """(a _PageRecord for every page, number of characters by font size, numbers of the damaged pages)."""
        from pdfminer.psexceptions import PSException
        from pdfplumber.utils.exceptions import MalformedPDFException, PdfminerException
        import pypdfium2 as pdfium
        pages: list[_PageRecord] = []
        count_by_size: Counter = Counter()
        damaged_pages: list[int] = []
        try:
            pdfium_document = pdfium.PdfDocument(str(source))
        except pdfium.PdfiumError:
            pdfium_document = None
        with pdfplumber.open(open_readable_pdf(source, pdfium_document)) as document:
            tag_reader = TagReader(document)
            for number, page in enumerate(document.pages, 1):
                if number > self.options.max_pdf_pages:
                    raise ValueError("PDF exceeds max_pdf_pages")
                slot_count, damaged_stream_count = len(media_slots), fast_pdf_objects.damaged_stream_count[0]
                try:
                    record, page_count_by_size = _PageReader(
                        page, number, pdfium_document, self.options, counts, media_slots, tag_reader).read()
                    count_by_size.update(page_count_by_size)
                    if fast_pdf_objects.damaged_stream_count[0] > damaged_stream_count:
                        damaged_pages.append(number)
                except (PdfminerException, MalformedPDFException, PSException, TypeError):
                    text = pdfium_page_text(pdfium_document, number - 1) if pdfium_document is not None else None
                    if text is None or len(document.pages) == 1:
                        raise
                    counts["fallback_pages"] += 1
                    del media_slots[slot_count:]
                    record = _PageRecord(number, 0.0, 0.0, [[(0.0, 0.0, escape_page_text(text.strip()))]], [], None)
                pages.append(record)
                page.close()
                progress.report(number, len(document.pages))
        if pdfium_document is not None:
            pdfium_document.close()
        return pages, count_by_size, damaged_pages

    def _render_blocks(self, blocks, levels):
        """The Markdown of a reading region."""
        parts = []
        for block in blocks:
            if isinstance(block, TableBlock):
                if not block.suppressed:  # else it was joined to the table it continues
                    parts.append(render_table(block, self.options.metadata_mode))
            elif isinstance(block, _Heading):
                parts.append(_heading_markdown(block, levels))
            elif block:
                parts.append(block)
        return "\n\n".join(parts)
