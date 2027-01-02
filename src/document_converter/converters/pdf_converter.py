"""Page-aware PDF text and geometric tables, without speculative cleanup."""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field, replace
import re
import statistics
import unicodedata
from uuid import uuid4

from ..core import progress
from ..core.models import ConversionResult, PageMediaSlot, UnsupportedSource
from ..core.markdown_escaping import code_fence
from .office_package import DAMAGED_MESSAGE
from .pdf_regions import (
    split_into_columns, crosses_text_columns, is_text_in_columns, find_margin_line_numbers, page_rotation, read_rotated_text, is_slanted, rotate_box_back,
)
from .pdf_attachments import NO_TEXT_MESSAGE, append_attached_files
from .pdf_scans import is_covered_by_pictures, is_scan, recognize_page_text
from . import fast_pdf_objects
from .fast_pdf_objects import pdfplumber, read_page_objects, open_readable_pdf
from .pdf_tables import find_aligned_tables, find_two_column_lines, find_name_value_lists, render_table, join_continued_tables, find_ruled_tables, TableBlock
from .pdf_text import (
    BULLET_CHARACTERS, MEANINGFUL_SYMBOLS, CJK_PATTERN, LIST_MARKER_PATTERN, PRIVATE_MARKS_PATTERN, TEX_LIGATURES, TEX_TEXT_FONT_PATTERN, WORD_PATTERN, annotations_to_markdown, resolve_private_marks, font_style,
    join_lines, reduce_annotations, escape_page_text, to_logical_order, mark_superscripts, pdfium_page_text, align_baselines, repair_word_spaces,
)
from .pdf_words import text_lines, text_words


@dataclass
class _Heading:
    text: str
    size: float


@dataclass
class _PageRecord:
    number: int
    height: float
    body_size: float
    # One list per reading region; items are (top, x0, line dict | TableBlock | text).
    groups: list[list[tuple[float, float, dict | str | TableBlock]]]
    tables: list[TableBlock]
    media_token: str | None
    # Slanted and sideways lines; the same list stands in groups.
    angled: list[tuple[float, float, str]] = field(default_factory=list)


_NUMBERED_HEADING = re.compile(r"^(\d{1,2}(?:\.\d+)*)\.?\s+\S")
_PAGE_NUMBER = re.compile(
    r"^(?:page|hal(?:aman)?\.?|seite|p\.)?\s*[-–—]?\s*\d{1,4}(?:\s*(?:/|of|dari|von|de|sur)\s*\d{1,4})?\s*[-–—]?$", re.I)
_DASHED_NUMBER = re.compile(r"^[-–—]\s*\d{1,4}\s*[-–—]$")
# The divisions of an Indonesian law, decree, contract or thesis, alone on their line.
_DIVISION = re.compile(r"^(?:(BAB\s+(?:[IVXLC]+|\d{1,2})[A-Z]?|BAGIAN\s+KE\w+|PARAGRAF\s+\d{1,2})|PASAL\s+\d{1,3}[A-Z]{0,2})$", re.I)
# "... dimaksud pada ayat" / "(2) huruf a": the number belongs to the sentence.
_REFERS = re.compile(r"\b(?:ayat|huruf|angka|nomor|butir|pasal|paragraph|section|article|clause)$", re.I)
_CATCHWORD = re.compile(r"^(.{2,60}?)\s*(?:(?:\.\s?){3}|…)$")
_SENTENCE_END = re.compile("[.:?!。？！][\")”’\\]]*(?:\ufdd1[^\ufdd2]*\ufdd2)?$")
_LEADERS = re.compile(r"(?:\.\s?){5,}")


def _line_facts(line):
    """Reduce a pdfplumber line to what paragraph building needs; its characters are large."""
    chars = [c for c in line["chars"] if c.get("text", "").strip()]
    sizes = sorted([float(c.get("size", 10)) for c in chars])
    size = sizes[len(sizes) // 2]
    fonts = [c.get("fontname", "") for c in chars]
    styles = [font_style(f) for f in fonts]
    facts = {key: line[key] for key in ("x0", "x1", "top", "bottom")}
    facts["size"] = size
    facts["bold"] = sum(bold for bold, _mono in styles) / len(fonts) >= 0.8
    facts["mono"] = all(mono for _bold, mono in styles)
    facts["scan"] = fonts[0].startswith("OCR")
    text = line["text"].strip()
    if facts["mono"]:
        # Fixed-width text: rebuild indentation and column gaps from the character grid.
        width = statistics.median(c["x1"] - c["x0"] for c in chars) or 1
        text, end, space = "", chars[0]["x0"], 0
        for c in sorted(line["chars"], key=lambda c: c["x0"]):
            if not c["text"].strip():
                space = 1 if text else 0
                continue
            text += " " * max(space, round((c["x0"] - end) / width)) + PRIVATE_MARKS_PATTERN.sub("", c["text"])
            end, space = c["x1"], 0
        facts["pitch"] = width
    else:
        text = to_logical_order(text)
        if facts["scan"]:  # text recognition loses the small space behind a list number
            text = re.sub(r"^(\(\d{1,2}\)|(?:\d{1,2}|[a-z])[.)])(?=[^\W\d_]{3})", r"\1 ", text)
        lead, symbol = text[:1], re.search(r"wingding|(?<!ui)(?<!ui )symbol|dingbat", fonts[0], re.I)
        # A Greek letter, a sum or the piece of a tall bracket belongs to the text; so does a cross or a number in a circle.
        symbol = symbol and (symbol[0].lower() != "symbol" or not lead.isalpha() and (
            unicodedata.category(lead or " ") != "Sm" or lead in "→⋅∗") and not "\u239b" <= lead <= "\u23b3")
        if lead in BULLET_CHARACTERS or (text[1:2] == " " and (symbol or lead == "o" and "ourier" in fonts[0])):
            facts["bullet"] = True
            text = text if symbol and lead not in BULLET_CHARACTERS and (lead.isnumeric() or lead in MEANINGFUL_SYMBOLS) else text[1:].strip()
    facts["text"] = text
    first = end = None
    for c in line["chars"]:
        if first is not None and (not c["text"].strip() or c["x0"] - end > 0.15 * size):
            break
        if c["text"].strip():
            first = c["x0"] if first is None else first
            end = c["x1"]
            if CJK_PATTERN.match(c["text"]):
                break
    facts["first"] = end - first
    facts["starts"] = [b["x0"] for a, b in zip(line["chars"], line["chars"][1:]) if b["text"].strip()
                       and (not a["text"].strip() or b["x0"] - a["x1"] > 0.15 * size)]
    marks = sorted(chars, key=lambda c: c["x0"])
    facts["gaps"] = sum(b["x0"] - a["x1"] > 1.5 * size for a, b in zip(marks, marks[1:]))
    return facts


def _line_gaps(lines):
    """The spaces between lines that run on, in line heights."""
    if not lines:
        return []
    left, right = min(line["x0"] for line in lines), max(line["x1"] for line in lines)
    return [gap for a, b in zip(lines, lines[1:])
            if b["text"][:1].islower() and a["x1"] > right - 0.12 * (right - left) and not _SENTENCE_END.search(a["text"])
            and 0 < (gap := (b["top"] - a["bottom"]) / (a["bottom"] - a["top"])) < 2.2]


def _paragraph_gap(lines, line_height, usual):
    """The largest space between two lines of one paragraph; theses and drafts are set with double spacing.

    ``usual`` is that of the document, for a page with little text and no closer lines.
    """
    gaps = _line_gaps(lines)
    if len(gaps) > 1:
        usual = statistics.median(gaps)
    elif any(0 < b["top"] - a["bottom"] < 0.8 * line_height for a, b in zip(lines, lines[1:])):
        usual = 0
    return max(0.8, usual + 0.2) * line_height


def _wrap_limits(lines, right, line_height, near):
    """Set the right edge each line could have filled, so a deliberate break is recognizable.

    That is the edge of the region, or the edge of an inset paragraph whose lines
    are long and mostly wrap there.
    """
    runs: list[list[dict]] = []
    for line in lines:
        if runs and -line_height < line["top"] - runs[-1][-1]["bottom"] <= near:
            runs[-1].append(line)
        else:
            runs.append([line])
    for run in runs:
        edge = max(line["x1"] for line in run)
        wrapped = sum(not _breaks(a, b, edge) for a, b in zip(run, run[1:]))
        inset = sum(len(line["text"]) for line in run) >= 40 * len(run) and (2 * wrapped > len(run) - 1 or len(run) == 1)
        for line in run:
            line["limit"] = edge if inset else right


def _breaks(line, following, limit):
    """True when the next line's first word would have fitted on this line, or both are set flush right."""
    # Prose pasted with its own line ends is ragged, but it goes on in lower case.
    prose = line["text"].count(" ") > 2 and following["text"][:1].islower() and re.match(
        r"[^\W\d_]+[,;.]?(?:\s|$)", following["text"])
    # On a scan, rows of a label and its value far to the right do not run on.
    leaves = line["x0"] - following["x0"] > 8 * line["size"] and abs(
        line["x0"] + line["x1"] - following["x0"] - following["x1"]) > 4 * line["size"]
    # Justified text beside a label ("Menetapkan : PERATURAN ...") hangs below its own first word.
    hangs = any(abs(x - following["x0"]) < 1.5 for x in line["starts"])
    return leaves or line["scan"] and line["gaps"] and following["gaps"] and line["text"].count(" ") < 12 or not prose and (
        line["x1"] + 0.75 * line["size"] + following["first"] < limit
        or (abs(line["x1"] - following["x1"]) < 2 and following["x0"] - line["x0"] > 3 * line["size"]
            and not hangs)
    )


def _blocks(items, body_size, usual_gap=0):
    """Merge sorted lines into paragraphs, headings, lists and code blocks.

    ``items`` are (top, x0, line facts | TableBlock | text); the result holds
    text, _Heading and TableBlock entries in reading order.
    """
    lines = [item for _top, _x, item in items if isinstance(item, dict)]
    if lines:
        col_left = min(line["x0"] for line in lines)
        col_right = max(line["x1"] for line in lines)
        line_height = statistics.median_high([line["bottom"] - line["top"] for line in lines])
        near = _paragraph_gap(lines, line_height, usual_gap)
        _wrap_limits(lines, col_right, line_height, near)
    following = {id(a): b for a, b in zip(lines, lines[1:])}
    out: list[str | _Heading | TableBlock] = []
    current: list[dict] = []
    kind = style = ""
    list_levels: list[float] = []  # indents of the open list; empty outside a list

    def flush():
        nonlocal current, list_levels
        if not current:
            return
        text = current[0]["text"]
        if kind == "code":
            pitch = current[0]["pitch"]
            left = min(line["x0"] for line in current)
            out.append(code_fence("\n".join(
                " " * round((line["x0"] - left) / pitch) + line["text"] for line in current)).rstrip("\n"))
        else:
            for line, after in zip(current, current[1:]):
                if kind != "heading" and (_LEADERS.search(line["text"] + "\n" + after["text"]) or _breaks(line, after, line["limit"])):
                    text += "  \n" + after["text"]
                else:
                    text = join_lines(text, after["text"])
            text = escape_page_text(text)
            letters = sum(c.isalpha() for c in text)
            most = 4 if current[0]["size"] >= body_size * 1.15 else 2
            if (kind == "heading" and len(text) <= 200 and len(current) <= most and not text.endswith((".", ",", ";"))
                    and letters >= 2 and 2 * letters >= len("".join(text.split())) and not _LEADERS.search(text)):
                out.append(_Heading(text, current[0]["size"]))
            elif style in ("-", "1.", "1)"):
                x0 = current[0]["x0"]
                fresh = not list_levels
                while list_levels and list_levels[-1] > x0 + 4:
                    list_levels.pop()
                if not list_levels or x0 > list_levels[-1] + 4:
                    list_levels.append(x0)
                indent = "    " * (len(list_levels) - 1)
                text = indent + ("- " if style == "-" else "") + text.replace("\n", "\n" + indent + "    ")
                if fresh:
                    out.append(text)
                else:
                    out[-1] += "\n" + text
                current = []
                return
            else:
                out.append(text)
        list_levels = []
        current = []

    for _top, _x0, item in items:
        if not isinstance(item, dict):
            flush()
            list_levels = []
            out.append(item)
            continue
        text = item["text"]
        if not any(c.isprintable() for c in text):
            continue
        previous = current[-1] if current else None
        gap = item["top"] - previous["bottom"] if previous else 0
        ends = shifted = wraps = False
        if previous:
            closes = style and previous["text"].endswith(";") or _SENTENCE_END.search(previous["text"]) and not re.search(r"(?:^|\s)[A-Z]\.$", previous["text"])
            breaks = _breaks(previous, item, previous["limit"])
            short = previous["x1"] < col_right - (col_right - col_left) * 0.12
            shifted = abs(item["x0"] - previous["x0"]) > 8
            after = following.get(id(item))
            hanging = len(current) == 1 and item["x0"] > previous["x0"] and (
                style or not short and not breaks and after and abs(after["x0"] - item["x0"]) < 1.5)  # a list of sources
            # A paragraph ends at a sentence end that leaves room or is followed by an indent change.
            ends = closes and (short or shifted or breaks) and not hanging
            # Text that hung beside a label is over when a line goes back to the place of the label.
            ends = ends or (len(current) > 1 and abs(item["x0"] - current[0]["x0"]) < 3
                            and previous["x0"] > current[0]["x0"] + 3 * item["size"])
            wraps = not (closes or breaks or gap > near)
        after = following.get(id(item))
        division = _DIVISION.match(text)
        if division and wraps and abs(item["x0"] + item["x1"] - col_left - col_right) > 20:
            division = None
        over = _DIVISION.match(current[0]["text"]) if current and kind == "heading" else None
        if item["mono"]:
            new_kind = "code"
        elif division or (over and len(current) < 4 and gap <= near
                          and abs(item["x0"] + item["x1"] - current[0]["x0"] - current[0]["x1"]) < 6
                          and (over.lastindex or item["x0"] > col_left + 0.15 * (col_right - col_left)
                               and not _SENTENCE_END.search(text))):  # "BAB I" and its centred title
            new_kind = "heading"
        elif item["gaps"] > 1:  # labels side by side: a figure or a form, not a heading
            new_kind = "text"
        elif item["size"] >= body_size * 1.15:
            new_kind = "heading"
        elif item["bold"] and len(text) <= 120 and not (
            # A bold stretch inside a paragraph can fill a whole line.
            (wraps and kind == "text") or (after and not after["bold"] and after["text"][:1].islower()
                                           and not _breaks(item, after, item["limit"]))
        ):
            new_kind = "heading"
        else:
            new_kind = "text"
        marker = LIST_MARKER_PATTERN.match(text) if new_kind == "text" else None
        new_style = "-" if item.get("bullet") else ""
        outdented = shifted and len(current) > 1 and item["x0"] < previous["x0"]
        if marker and not new_style and (not wraps or (style or outdented) and not _REFERS.search(previous["text"])):
            new_style = re.sub(r"\d+", "1", marker.group().strip())
            if new_style in ("·", "–", "-", "*"):
                new_style = "-"
                item["text"] = text[marker.end():]
        if previous and (
            new_kind != kind
            or division
            or (kind == "heading" and (abs(item["size"] - previous["size"]) >= 0.5
                                       or _NUMBERED_HEADING.match(text)))
            or gap > (2.5 * line_height if kind == "code" else near)
            or gap < -line_height  # the next column or a line beside this one
            or (kind == "text" and (ends or new_style))
        ):
            flush()
        if not current:
            kind, style = new_kind, new_style if new_kind == "text" else ""
        current.append(item)
    flush()
    return out


def _heading_levels(headings, body_size):
    """Map heading sizes to levels: numbering decides first, then the size ranking."""
    sizes = sorted({round(h.size * 2) for h in headings if h.size >= body_size * 1.15}, reverse=True)
    levels = {size: rank for rank, size in enumerate(sizes, 1)}
    for heading in headings:
        number = _NUMBERED_HEADING.match(heading.text)
        if number and round(heading.size * 2) in levels:
            levels[round(heading.size * 2)] = number.group(1).count(".") + 2
    return levels


def _heading_markdown(heading, levels):
    number = _NUMBERED_HEADING.match(heading.text)
    if number:
        level = number.group(1).count(".") + 2
    else:  # bold text at body size sits below every larger heading
        level = levels.get(round(heading.size * 2), max(2, len(levels) + 1))
    return "#" * min(level, 6) + " " + heading.text


def _drop_running_lines(pages):
    """Remove page numbers, and margin lines repeated on three or more pages after their first use.

    A line also counts as repeated when the number at its start or end follows the page
    count on three or more pages: running heads change their text with each section.
    """
    def place(entry, page):
        return re.sub(rf"(?<!\d){page.number}(?!\d)", "#", entry[2]["text"]).casefold(), round(entry[2]["top"] / 3)

    # A tall head (a coat of arms, "PRESIDEN", "- 2 -") reaches below the margin: it stands at the same place on every page.
    places = Counter(key for page in pages for key in {
        place(entry, page) for group in page.groups for entry in group
        if isinstance(entry[2], dict) and entry[2]["bottom"] < 0.2 * page.height})

    def margins(page):
        """Lines from each page edge inwards, up to the first one outside the margin."""
        lines = sorted(((entry, group) for group in page.groups for entry in group if isinstance(entry[2], dict)),
                       key=lambda pair: pair[0][2]["top"])
        for side, ordered in (("top", lines), ("bottom", lines[::-1])):
            margin = []
            for entry, group in ordered:
                line = entry[2]
                inside = (line["bottom"] < page.height * 0.1 or places[place(entry, page)] >= 3 if side == "top"
                          else line["top"] > page.height * 0.88)
                if not inside or line["size"] >= 1.15 * page.body_size:
                    gap = max(line["top"] - margin[-1][0][2]["bottom"], margin[-1][0][2]["top"] - line["bottom"]) if margin else 0
                    if gap < 0.8 * line["size"]:
                        margin = []  # these lines run on into the text
                    break
                margin.append((entry, group))
            for entry, group in margin:
                text = entry[2]["text"]
                keys = [(side, re.sub(rf"(?<!\d){page.number}(?!\d)", "#", text).casefold())]
                number = re.search(r"^\d{1,4}\b(?!\.\d)|(?<![.\d])\d{1,4}$", text)
                if number and len(text) <= 80 and (entry[2]["gaps"] or not re.search(r"[^\W\d_]{2}", text) or re.search(r"\b(?:page|hal(?:aman)?|seite)\b|^[A-Z]{1,5}[-–]\d+$", text, re.I)):
                    keys.append((side, int(number.group()) - page.number))
                yield entry, group, keys

    seen = Counter(key for page in pages for key in {key for *_line, keys in margins(page) for key in keys})
    kept, dropped = set(), 0
    # The first lines of the page after each page: one of them starts with the catchword ("Pasal 5 . . .").
    first = {page.number: [entry[2]["text"] for group in after.groups for entry in group if isinstance(entry[2], dict)][:8]
             for page, after in zip(pages, pages[1:])}
    for page in pages:
        lines = list(margins(page))
        if len(lines) == sum(map(len, page.groups)):
            continue  # never empty a page
        for entry, group, keys in lines:
            text = entry[2]["text"]
            # A bare number that does not count the pages may be an amount.
            alone = text.isdecimal() and int(text) != page.number and seen[keys[-1]] < 2
            number = _PAGE_NUMBER.match(text) and not alone and (keys[0][0] == "bottom" or seen[keys[-1]] >= 3 or _DASHED_NUMBER.match(text))
            catchword = keys[0][0] == "bottom" and _CATCHWORD.match(text)
            if number or (catchword and any(line.startswith(catchword[1]) for line in first.get(page.number, ()))) or (seen[keys[0]] >= 3 and keys[0] in kept) or (len(keys) > 1 and seen[keys[1]] >= 3):
                group.remove(entry)
                dropped += 1
            else:
                kept.add(keys[0])
    seen = Counter(line for page in pages for line in {text for *_place, text in page.angled})
    kept = set()
    for page in pages:  # a watermark
        for entry in [entry for entry in page.angled if seen[entry[2]] >= 3]:
            if entry[2] in kept:
                page.angled.remove(entry)
                dropped += 1
            kept.add(entry[2])
    return dropped


def _drawn_once(chars):
    """The characters without the copies that draw a shadow or a bold look: the same letter again, almost in its place."""
    places, kept = {}, []
    for c in chars:
        x, y, reach = c["x0"], c["top"], 0.08 * c["size"] or 0.1
        letter, step = (c["text"], c["fontname"]), 2 * reach  # a place in reach is in one of at most four squares
        left, right, high, low = (x - reach) // step, (x + reach) // step, (y - reach) // step, (y + reach) // step
        beside = min(reach, 0.4 * (c["x1"] - x))
        for square in {(letter, left, high), (letter, right, high), (letter, left, low), (letter, right, low)}:
            other = places.get(square)
            if other and abs(other[0] - x) <= beside and abs(other[1] - y) <= reach:
                break
        else:
            places[letter, x // step, y // step] = x, y
            kept.append(c)
    return kept


class PdfConverter:
    def __init__(self, options):
        self.options = options

    def convert(self, source):
        from pdfminer.psexceptions import PSException
        from pdfplumber.utils.exceptions import MalformedPDFException, PdfminerException
        try:
            result = self._layout(source)
        except (PdfminerException, MalformedPDFException, PSException, TypeError, AttributeError, IndexError):
            # pdfminer and pdfplumber reject some files PDFium reads (missing MediaBox, Brotli, odd dicts, damaged notes).
            import pypdfium2 as pdfium
            try:
                result = self._plain_text(source)
            except pdfium.PdfiumError:
                raise UnsupportedSource(DAMAGED_MESSAGE) from None
        return append_attached_files(result, source, self.options)

    def _plain_text(self, source):
        import pypdfium2 as pdfium
        document = pdfium.PdfDocument(str(source))
        sections = []
        unreadable = []
        try:
            if len(document) > self.options.max_pdf_pages:
                raise ValueError("PDF exceeds max_pdf_pages")
            for number in range(1, len(document) + 1):
                text = pdfium_page_text(document, number - 1)
                if text is None:
                    unreadable.append(number)
                    continue
                body = escape_page_text(text.strip())
                if body:
                    marker = (f"## Page {number}" if self.options.metadata_mode == "embedded"
                              else f"<!-- Page {number} -->")
                    sections.append(f"{marker}\n\n{body}")
            if unreadable and len(unreadable) == len(document):
                raise pdfium.PdfiumError("no page could be loaded")
        finally:
            document.close()
        warnings = ["PDF layout analysis failed on this file; plain text was extracted "
                    "without tables, headings, or reading-order repair."]
        if unreadable:
            warnings.append(f"PDF page(s) {', '.join(map(str, unreadable))} could not be loaded and were left out.")
        if not sections:
            warnings.append(NO_TEXT_MESSAGE)
        return ConversionResult(source, "pdf", resolve_private_marks("\n\n".join(sections)), tuple(warnings))

    @staticmethod
    def _pdfium_text(document, index, groups):
        """PDFium's text for a page whose layout output holds under half of PDFium's words."""
        text = pdfium_page_text(document, index) if document is not None else None
        if text is None:
            return None
        expected = {word.lower() for word in WORD_PATTERN.findall(text)}
        produced = set()
        for group in groups:
            for _top, _left, item in group:
                content = (item["text"] if isinstance(item, dict) else item if isinstance(item, str)
                           else " ".join(cell.text for row in item.rows for cell in row))
                produced.update(word.lower() for word in WORD_PATTERN.findall(PRIVATE_MARKS_PATTERN.sub("", content)))
        # Both readers can mis-decode a font; switch only when the layout output is
        # short of words, not merely different from PDFium's.
        if (len(expected) < 10 and produced) or 2 * len(expected & produced) >= len(expected) or 2 * len(produced) >= len(expected):
            return None
        return "\n\n".join(escape_page_text(line.strip()) for line in text.split("\n") if line.strip())

    def _read_page(self, page, number, pdfium_document, counts, media_slots, turned=False):
        page._objects = read_page_objects(page)
        chars = [c for c in page.chars if c.get("text", "")]
        scan = not turned and pdfium_document is not None and is_scan(page, chars, pdfium_document)
        if scan:
            read = recognize_page_text(page, pdfium_document, number - 1, counts)
            counts["ocr_pages"] += read
            scan = read or is_covered_by_pictures(page) and not any(c["text"].strip() for c in chars)
            chars = page.chars
        turn = 0 if turned or scan else page_rotation(chars)
        if turn:  # a page set sideways: read it the way a reader would turn it
            counts["rotated_pages"] += 1
            slots = len(media_slots)
            page.page_obj.rotate = page.page_obj.attrs["Rotate"] = (page.rotation + turn) % 360
            upright = type(page)(page.pdf, page.page_obj, page.page_number, page.initial_doctop)
            result = self._read_page(upright, number, pdfium_document, counts, media_slots, turned=True)
            media_slots[slots:] = [replace(slot, bbox=rotate_box_back(slot.bbox, turn, page.width, page.height))
                                   if slot.bbox else slot for slot in media_slots[slots:]]
            return result
        unseen = False
        if not scan and not is_covered_by_pictures(page):
            left, top, right, bottom = page.cropbox
            outside = sum(not (left <= (c["x0"] + c["x1"]) / 2 <= right and top <= (c["top"] + c["bottom"]) / 2 <= bottom)
                          for c in chars if c["text"].isalnum()) if right > left and bottom > top else 0
            # Invisible letters on a picture are the text layer of what it shows.
            hidden = sum(off or not any(i["x0"] <= (c["x0"] + c["x1"]) / 2 <= i["x1"] and i["top"] <= (c["top"] + c["bottom"]) / 2 <= i["bottom"]
                                 for i in page.images[:300]) for c, off in page.unseen[:5000])
            unseen = hidden + outside >= 5
        chars = _drawn_once(chars)
        for c in chars:
            if c["text"] == "\xad":  # a drawn hyphen; some fonts map it to the invisible one
                c["text"] = "-"
            elif c["text"] in TEX_LIGATURES and TEX_TEXT_FONT_PATTERN.search(c.get("fontname", "")):
                c["text"] = TEX_LIGATURES[c["text"]]
            elif c["text"].startswith("(cid:") and re.search("wingding|dingbat", c.get("fontname", ""), re.I):
                c["text"] = "•"
            if c["matrix"][1] and is_slanted(c):
                c["upright"] = False
        fixed: dict[str, list] = {}
        for c in chars:
            if c["text"].strip() and c["size"] > 0 and font_style(c.get("fontname", ""))[1]:
                fixed.setdefault(c["fontname"], []).append(c)
        for members in fixed.values():  # the text layer of a scan: Courier by name, each word squeezed to the picture
            widths = sorted((c["x1"] - c["x0"]) / c["size"] for c in members)
            if len(widths) > 20 and widths[len(widths) * 9 // 10] - widths[len(widths) // 10] > 0.03:
                for c in members:
                    c["fontname"] = "Text layer"
        align_baselines(chars)
        page._objects["char"] = chars = repair_word_spaces(chars)
        mark_superscripts(chars)
        # The lines of very small print stand closer than pdfplumber's 3 points.
        line_step = min(3, 0.4 * statistics.median([c["size"] for c in chars])) if chars else 3
        words = [w for w in text_words(page.chars, line_step) if w.get("upright", True)]
        table_blocks, aligned = find_ruled_tables(page, number, words, counts, self.options)

        image_blocks: list[tuple[float, float, str]] = []
        if self.options.pdf_mode == "images" and not scan:
            for image in page.images:
                bbox = (
                    float(image["x0"]),
                    float(image["top"]),
                    float(image["x1"]),
                    float(image["bottom"]),
                )
                token = "HYBRIDPAGE" + uuid4().hex.upper()
                center_x = (bbox[0] + bbox[2]) / 2
                center_y = (bbox[1] + bbox[3]) / 2
                target_cell = next((
                    cell
                    for table in table_blocks
                    for row in table.rows
                    for cell in row
                    if cell.bbox is not None
                    and cell.bbox[0] <= center_x <= cell.bbox[2]
                    and cell.bbox[1] <= center_y <= cell.bbox[3]
                ), None)
                if target_cell is not None:
                    target_cell.media_tokens.append(token)
                    media_slots.append(PageMediaSlot(token, number, bbox, True))
                else:
                    image_blocks.append((bbox[1], bbox[0], token))
                    media_slots.append(PageMediaSlot(token, number, bbox))

        taken = [table.bbox for table in table_blocks]

        def free(items):
            """The characters or words outside every table found so far."""
            if not taken:
                return items
            return [item for item in items if not any(
                box[0] <= (item["x0"] + item["x1"]) / 2 <= box[2] and box[1] <= (item["top"] + item["bottom"]) / 2 <= box[3]
                for box in taken)]

        text = free(page.chars)
        # Sideways and slanted characters would be read as reversed lines, or into the lines they cross.
        sideways = [c for c in text if not c.get("upright", True) and c.get("text", "")]
        taken.extend(bbox for bbox, _text in aligned)
        text = [c for c in free(text) if c.get("upright", True)]
        text = [((c["x0"] + c["x1"]) / 2, (c["top"] + c["bottom"]) / 2, c) for c in text]
        words = free(words)
        counters = find_margin_line_numbers(words, page.width, page.height)
        if counters:
            words = [w for w in words if w not in counters]
            text = [(x, y, c) for x, y, c in text if not any(
                w["x0"] <= x <= w["x1"] and w["top"] <= y <= w["bottom"] for w in counters)]
        inked = [c for c in chars if c["text"].strip()]
        rows: dict[int, set] = {}
        bold = 0
        for c in inked:
            style = font_style(c.get("fontname", ""))
            rows.setdefault(round(c["bottom"]), set()).add(style)
            bold += style[0]
        bold_rows = {row for row, styles in rows.items() if all(style[0] for style in styles)}
        mono_rows = {row for row, styles in rows.items() if all(style[1] for style in styles)}
        bold_page = 2 * bold > len(inked)

        # Across the page first: column detection would cut such a table in two. Long
        # cells there are more likely the columns of the page.
        unruled = find_aligned_tables(words, bold_rows, mono_rows, 3, 5, lambda box: (
            is_text_in_columns(words, box) or crosses_text_columns(words, box)))
        aligned += unruled
        taken.extend(bbox for bbox, _text in unruled)
        words = free(words)
        pairs = find_name_value_lists(words, bold_rows, mono_rows)
        aligned += pairs
        taken.extend(bbox for bbox, _text in pairs)
        words = free(words)

        page_left, page_top, page_right, page_bottom = page.bbox
        if self.options.pdf_columns == 1:
            boxes = [(page_left, page_right, page_top, page_bottom)]
        elif self.options.pdf_columns == 2:
            middle = (page_left + page_right) / 2
            boxes = [(page_left, middle, page_top, page_bottom), (middle, page_right, page_top, page_bottom)]
        else:
            # A table across the gutter separates the columns above it from those below.
            blocks = [dict(zip(("x0", "top", "x1", "bottom"), box), text="") for box in taken]
            boxes = split_into_columns(words + blocks, page_left, page_right, page_top, page_bottom)
        counts["two_column_pages"] += any(left > page_left for left, *_rest in boxes)
        groups: list[list] = []
        for left, right, region_top, region_bottom in boxes:
            def inside(obj, left=left, right=right, region_top=region_top, region_bottom=region_bottom):
                x = (obj["x0"] + obj["x1"]) / 2
                y = (obj["top"] + obj["bottom"]) / 2
                return left <= x < right and region_top <= y < region_bottom

            narrow = find_aligned_tables([w for w in words if inside(w)], bold_rows, mono_rows, 2, 6)
            taken.extend(bbox for bbox, _text in narrow)
            paired = find_two_column_lines([w for w in free(words) if inside(w)], mono_rows)
            taken.extend(bbox for bbox, _text in paired)
            # Their first line can reach over the edge of this box; the box before it is already written.
            aligned.extend(((max(bbox[0], left), max(bbox[1], region_top), *bbox[2:]), block) for bbox, block in narrow + paired)
            lines = text_lines(free([c for x, y, c in text if left <= x < right and region_top <= y < region_bottom]), line_step)
            items: list[tuple[float, float, object]] = []
            for line in lines:
                facts = _line_facts(line)
                facts["bold"] = facts["bold"] and not bold_page
                items.append((line["top"], line["x0"], facts))
            blocks = [(table.bbox, table) for table in table_blocks] + aligned
            # A rule can lie outside the page; its table still belongs to the box at that corner.
            blocks = [((min(max(bbox[0], page_left), page_right - 1), min(max(bbox[1], page_top), page_bottom - 1)), block)
                      for bbox, block in blocks]
            items.extend(
                (bbox[1], bbox[0], block) for bbox, block in blocks
                if left <= bbox[0] < right and region_top <= bbox[1] < region_bottom
            )
            items.extend(
                block for block in image_blocks
                if left <= block[1] < right and region_top <= block[0] < region_bottom
            )
            items.sort(key=lambda item: (item[0], item[1]))
            groups.append(items)

        def without_text():
            return [[item for item in group if isinstance(item[2], TableBlock)
                     or (isinstance(item[2], str) and item[2].startswith("HYBRIDPAGE"))] for group in groups]

        if counters:
            groups.append([(page.height, 0.0, " ".join(w["text"] for w in counters))])
        angled = [(page.height, 0.0, line) for line in read_rotated_text(sideways, page.width, page.height)]
        if angled:
            counts["rotated_pages"] += not turned
            groups.append(angled)
        try:
            annots = reduce_annotations(page)
        except (KeyError, TypeError, ValueError):  # an annotation without /Rect
            annots = []
            counts["bad_annotations"] += 1
        counts["unseen_pages"] += unseen or getattr(page, "hidden_comment", False)
        counts["media"] += getattr(page, "media", False)
        extras = annotations_to_markdown(annots, page) if annots else ""
        fallback = None if scan else self._pdfium_text(pdfium_document, number - 1, groups)
        if fallback is not None:
            counts["fallback_pages"] += 1
            groups = [[(0.0, 0.0, fallback)]] + without_text()
        if extras:
            counts["annotated_pages"] += 1
            groups.append([(page.height, 0.0, extras)])
        token = None
        if self.options.pdf_mode == "pages" or (scan and self.options.pdf_mode == "images"):
            token = "HYBRIDPAGE" + uuid4().hex.upper()
            media_slots.append(PageMediaSlot(token, number))
        sizes = [float(c["size"]) for c in inked]
        # A size that sets a quarter of the page is text, not headings. Too little text
        # (a title page) cannot tell.
        common = Counter(round(size * 2) / 2 for size in sizes)
        body_size = (max([statistics.median(sizes)] + [size for size, n in common.items() if 4 * n >= len(sizes)])
                     if len(sizes) >= 400 else 0.0)
        return _PageRecord(number, float(page.height), body_size, groups, table_blocks, token, angled), Counter(
            round(size, 1) for size in sizes)

    def _layout(self, source):
        from pdfminer.psexceptions import PSException
        from pdfplumber.utils.exceptions import MalformedPDFException, PdfminerException
        warnings: list[str] = []
        media_slots: list[PageMediaSlot] = []
        damaged: list[int] = []
        pages: list[_PageRecord] = []
        counts: Counter = Counter()
        sizes: Counter = Counter()
        import pypdfium2 as pdfium
        try:
            pdfium_document = pdfium.PdfDocument(str(source))
        except pdfium.PdfiumError:
            pdfium_document = None
        with pdfplumber.open(open_readable_pdf(source, pdfium_document)) as document:
            for number, page in enumerate(document.pages, 1):
                if number > self.options.max_pdf_pages:
                    raise ValueError("PDF exceeds max_pdf_pages")
                slots, lost = len(media_slots), fast_pdf_objects.damaged_stream_count[0]
                try:
                    record, page_sizes = self._read_page(page, number, pdfium_document, counts, media_slots)
                    sizes.update(page_sizes)
                    if fast_pdf_objects.damaged_stream_count[0] > lost:
                        damaged.append(number)
                except (PdfminerException, MalformedPDFException, PSException, TypeError):
                    text = pdfium_page_text(pdfium_document, number - 1) if pdfium_document is not None else None
                    if text is None or len(document.pages) == 1:
                        raise
                    counts["fallback_pages"] += 1
                    del media_slots[slots:]
                    record = _PageRecord(number, 0.0, 0.0, [[(0.0, 0.0, escape_page_text(text.strip()))]], [], None)
                pages.append(record)
                page.close()
                progress.report(number, len(document.pages))

        total = sum(sizes.values())
        middle = accumulated = 0
        for middle in sorted(sizes):
            accumulated += sizes[middle]
            if 2 * accumulated >= total:
                break
        for page in pages:
            page.body_size = max(page.body_size, middle)
        running = _drop_running_lines(pages)
        gaps = [gap for page in pages for group in page.groups
                for gap in _line_gaps([item for _top, _x, item in group if isinstance(item, dict)])]
        usual_gap = statistics.median(gaps) if len(gaps) > 5 else 0
        contents = [[_blocks(group, page.body_size, usual_gap) for group in page.groups] for page in pages]
        levels = _heading_levels([item for columns in contents for column in columns for item in column
                                  if isinstance(item, _Heading)], middle)
        joined = join_continued_tables(pages)
        repaired = sum(
            table.repair_count
            for page in pages
            for table in page.tables
            if not table.suppressed
        )
        if repaired:
            warnings.append(
                f"{repaired} word(s) or number(s) broken across lines in table cells were joined. Check them."
            )
        if joined:
            warnings.append(
                f"Joined table continuations across {joined} PDF page "
                "boundary/boundaries using matching column geometry."
            )

        sections: list[str] = []
        for page, columns in zip(pages, contents):
            rendered_columns = []
            for column in columns:
                blocks = []
                for item in column:
                    if isinstance(item, TableBlock):
                        if item.suppressed:
                            continue
                        blocks.append(render_table(item, self.options.metadata_mode))
                    elif isinstance(item, _Heading):
                        blocks.append(_heading_markdown(item, levels))
                    else:
                        blocks.append(item)
                rendered_columns.append("\n\n".join(blocks))
            body = "\n\n".join(column for column in rendered_columns if column)
            if page.media_token is not None:
                body = body + ("\n\n" if body else "") + page.media_token
            if body:
                # Readable exports keep page boundaries out of the heading outline.
                marker = (f"## Page {page.number}" if self.options.metadata_mode == "embedded"
                          else f"<!-- Page {page.number} -->")
                sections.append(f"{marker}\n\n{body}")

        if pdfium_document is not None:
            pdfium_document.close()
        if counts["fallback_pages"]:
            warnings.append(
                f"The layout reader missed most text on {counts['fallback_pages']} PDF page(s); PDFium's plain "
                "text was used there, without headings or tables."
            )
        if counts["dropped_tables"]:
            warnings.append(
                f"{counts['dropped_tables']} PDF table grid(s) could not hold their text and were read as plain text."
            )
        if counts["annotated_pages"]:
            warnings.append(
                f"Links, filled form fields, and comments from {counts['annotated_pages']} PDF page(s) "
                "are listed after each page's text."
            )
        if counts["rotated_pages"]:
            warnings.append(
                f"Rotated text on {counts['rotated_pages']} PDF page(s) was re-ordered line by line; check it."
            )
        if counts["media"]:
            warnings.append("Embedded audio and video were left out.")
        if counts["bad_annotations"]:
            warnings.append("Some PDF annotations are malformed and were skipped.")
        if running:
            warnings.append(
                f"Left out {running} page number(s) and repeated header/footer line(s); "
                "a repeated line is kept where it first appears."
            )
        if damaged:
            warnings.append(f"PDF page(s) {', '.join(map(str, damaged[:20]))} are damaged: part of their text may be missing. "
                            "Compare them with the original.")
        if counts["unseen_pages"]:
            warnings.append(f"{counts['unseen_pages']} page(s) hold text that is not visible in the PDF (hidden, or outside the page). "
                            "It is in the result too.")
        if counts["ocr_pages"]:
            warnings.append(
                f"{counts['ocr_pages']} page(s) are pictures of text and were read by text recognition (OCR). "
                "Check names, numbers and amounts against the pictures."
            )
        if counts["unread_pages"]:
            warnings.append(
                f"Text recognition could not read much of {counts['unread_pages']} page(s): the text is faint, handwritten, "
                "or in a script other than Latin, Chinese or Japanese. See the pictures."
            )
        if counts["failed_pages"]:
            warnings.append(
                f"Text recognition did not work for {counts['failed_pages']} page(s): too little memory is free, or this computer "
                "is too old for it. They are kept as pictures; close other programs and convert again."
            )
        if not sizes:
            warnings.append(NO_TEXT_MESSAGE)
        if counts["two_column_pages"]:
            warnings.append(
                f"{counts['two_column_pages']} page(s) have several columns. Check that their text is in the right order."
            )
        markdown = resolve_private_marks("\n\n".join(sections))
        unmapped = len(re.findall(r"\(cid:\d+\)", markdown))
        if unmapped:
            warnings.append(
                f"{unmapped} PDF character(s) have no Unicode mapping in their font and appear "
                "as (cid:N); that text could not be recovered."
            )
        return ConversionResult(
            source,
            "pdf",
            markdown,
            tuple(warnings),
            page_media_slots=tuple(media_slots),
        )
