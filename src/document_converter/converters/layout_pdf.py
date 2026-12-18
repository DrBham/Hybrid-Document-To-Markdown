"""Page-aware PDF text and geometric tables, without speculative cleanup."""

from __future__ import annotations

from dataclasses import dataclass, field
import html
import json
import re
import statistics
import unicodedata
from uuid import uuid4

import pdfplumber

from ..core.models import ConversionResult, PageMediaSlot
from ..core.serialization import TAG_LIKE, escape_inline, fenced, markdown_link, metadata_section, note_lists


@dataclass
class _Cell:
    text: str
    colspan: int = 1
    rowspan: int = 1
    bbox: tuple[float, float, float, float] | None = None
    media_tokens: list[str] = field(default_factory=list)


@dataclass
class _TableBlock:
    page: int
    page_height: float
    bbox: tuple[float, float, float, float]
    columns: tuple[float, ...]
    rows: list[list[_Cell]]
    geometry: dict
    repair_count: int = 0
    suppressed: bool = False
    merged_into: _TableBlock | None = None
    segments: list[dict] = field(default_factory=list)

    def root(self) -> _TableBlock:
        return self.merged_into.root() if self.merged_into is not None else self


@dataclass
class _PageRecord:
    number: int
    columns: list[list[tuple[float, float, str | _TableBlock]]]
    tables: list[_TableBlock]
    media_token: str | None


def _repair_cell_text(value: str) -> tuple[str, int]:
    """Repair line wraps that split one structured token inside a table cell."""
    lines = value.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    if len(lines) < 2:
        return value, 0
    repaired = lines[0]
    changes = 0
    for right in lines[1:]:
        left = repaired.rstrip()
        right_stripped = right.lstrip()
        if not left or not right_stripped:
            repaired += "\n" + right
            continue
        left_char, right_char = left[-1], right_stripped[0]
        digit_fragment = left_char.isdigit() and right_char.isdigit()
        punctuation_fragment = (
            left_char in "._:@=-{[("
            or right_char in "._:@=,;)]}"
            or (left_char == "/" and len(left) > 1 and not left[-2].isspace())
        )
        if digit_fragment or punctuation_fragment:
            repaired = left + right_stripped
            changes += 1
        else:
            repaired += "\n" + right
    return repaired, changes


def _same_columns(first: _TableBlock, second: _TableBlock) -> bool:
    return len(first.columns) == len(second.columns) and all(
        abs(left - right) <= 3.0
        for left, right in zip(first.columns, second.columns)
    )


def _row_text(row: list[_Cell]) -> tuple[str, ...]:
    return tuple(" ".join(cell.text.split()).casefold() for cell in row)


def _repeated_header(first: _TableBlock, second: _TableBlock) -> bool:
    if not first.root().rows or not second.rows:
        return False
    original = _row_text(first.root().rows[0])
    candidate = _row_text(second.rows[0])
    return bool(original) and original == candidate and any(original)


def _continuation_row(previous: list[_Cell], current: list[_Cell]) -> bool:
    if len(previous) != len(current):
        return False
    previous_text = [cell.text.strip() for cell in previous]
    current_text = [cell.text.strip() for cell in current]
    if current_text and not current_text[0] and any(current_text[1:]):
        return True
    return any(
        left and right and left.rstrip().endswith(("/", "-", "_", ":", ","))
        for left, right in zip(previous_text, current_text)
    ) and any(not value for value in current_text)


def _join_fragments(left: str, right: str) -> str:
    left, right = left.rstrip(), right.lstrip()
    if not left:
        return right
    if not right:
        return left
    repaired, changes = _repair_cell_text(left + "\n" + right)
    return repaired if changes else left + " " + right


def _merge_table(root: _TableBlock, continuation: _TableBlock) -> None:
    if root.rows and continuation.rows and _continuation_row(
        root.rows[-1], continuation.rows[0]
    ):
        previous = root.rows[-1]
        current = continuation.rows.pop(0)
        for left, right in zip(previous, current):
            left.text = _join_fragments(left.text, right.text)
    root.rows.extend(continuation.rows)
    root.segments.append(continuation.geometry)
    root.repair_count += continuation.repair_count
    continuation.suppressed = True
    continuation.merged_into = root


def _stitch_continued_tables(pages: list[_PageRecord]) -> int:
    joined = 0
    for previous_page, current_page in zip(pages, pages[1:]):
        if not previous_page.tables or not current_page.tables:
            continue
        previous = previous_page.tables[-1]
        current = current_page.tables[0]
        if (
            previous.bbox[3] < previous.page_height * 0.80
            or current.bbox[1] > current.page_height * 0.20
            or not _same_columns(previous, current)
            or _repeated_header(previous, current)
        ):
            continue
        _merge_table(previous.root(), current)
        joined += 1
    return joined


def _render_table(table: _TableBlock, metadata_mode: str) -> str:
    content = ["<table>"]
    for row in table.rows:
        content.append("<tr>")
        for cell in row:
            text = html.escape(cell.text).replace("\n", "<br>")
            if cell.media_tokens:
                separator = "<br>" if text else ""
                text += separator + "<br>".join(cell.media_tokens)
            content.append(
                f'<td colspan="{cell.colspan}" rowspan="{cell.rowspan}">{text}</td>'
            )
        content.append("</tr>")
    content.append("</table>")
    if metadata_mode == "embedded":
        geometry = table.geometry if len(table.segments) == 1 else {
            "pages": [segment["page"] for segment in table.segments],
            "segments": table.segments,
        }
        content.append(metadata_section(
            "Table source geometry",
            fenced(json.dumps(geometry, ensure_ascii=False), "json"),
            "pdf-table-geometry",
        ))
    return "\n".join(content)


# Word gap relative to font size; pdfplumber's fixed 3 pt glues LaTeX words together.
WORD_GAP = {"x_tolerance_ratio": 0.15}

# Bullets, [n], 1. / 1) and a. / a); not initials ("A.") or abbreviations ("no.", "vol.").
_LIST_MARKER = re.compile(r"^(?:\[\d+\]|[•∙▪◦·\-–*]|\(?\d{1,2}[.)]|\(?[a-z][.)])\s")
_NUMBERED_HEADING = re.compile(r"^(\d+(?:\.\d+)*)\.?\s+\S")


def _column_regions(words, left, right, top, bottom):
    """Split a page into full-width and two-column bands from word geometry.

    The gutter is the x near the middle where the most text rows have a
    clear 5 pt gap with text close on either side. Words crossing it mark
    full-width bands; a band between them becomes two columns only when
    both sides hold at least three lines, so a chance gap in single-column
    text never splits it.
    """
    if not words:
        return [(top, bottom, None)]
    rows: dict[int, list] = {}
    for word in words:
        rows.setdefault(round(word["top"] / 2), []).append(word)
    lo, hi = int(left + (right - left) * 0.35), int(left + (right - left) * 0.65)

    def clear_rows(x):
        return sum(
            1 for row in rows.values()
            if not any(w["x0"] < x + 2.5 and w["x1"] > x - 2.5 for w in row)
            and any(x - 30 <= w["x1"] <= x or x <= w["x0"] <= x + 30 for w in row)
        )

    scores = [clear_rows(x) for x in range(lo, hi + 1)]
    best = max(scores)
    if best < 8:
        return [(top, bottom, None)]
    # Use the middle of the longest run of best positions; averaging two separate
    # gutters would land inside the column between them.
    runs: list[list[int]] = []
    for index, score in enumerate(scores):
        if score == best:
            if runs and runs[-1][-1] == lo + index - 1:
                runs[-1].append(lo + index)
            else:
                runs.append([lo + index])
    widest = max(runs, key=len)
    gutter = (widest[0] + widest[-1]) / 2

    spacings = [
        b["x0"] - a["x1"]
        for row in rows.values()
        for a, b in zip(sorted(row, key=lambda w: w["x0"]), sorted(row, key=lambda w: w["x0"])[1:])
        if 0 < b["x0"] - a["x1"] < 8
    ]
    word_space = statistics.median(spacings) if spacings else 3.0
    spans = []
    for row in rows.values():
        left_side = [w["x1"] for w in row if w["x1"] <= gutter]
        right_side = [w["x0"] for w in row if w["x0"] >= gutter]
        crosses = any(w["x0"] < gutter < w["x1"] for w in row)
        # A gap at the gutter no wider than a few word spaces is ordinary prose
        # that happens to break there, so the row still spans the page.
        narrow = left_side and right_side and min(right_side) - max(left_side) < word_space * 3
        if crosses or narrow:
            spans.append((min(w["top"] for w in row), max(w["bottom"] for w in row)))
    spans.sort()
    merged: list[list[float]] = []
    for span_top, span_bottom in spans:
        if merged and span_top <= merged[-1][1] + 2:
            merged[-1][1] = max(merged[-1][1], span_bottom)
        else:
            merged.append([span_top, span_bottom])

    bands, cursor = [], top
    for span_top, span_bottom in merged:
        if span_top > cursor:
            bands.append((cursor, span_top, gutter))
        bands.append((span_top, span_bottom, None))
        cursor = span_bottom
    if cursor < bottom:
        bands.append((cursor, bottom, gutter))

    def side_lines(band_top, band_bottom, keep):
        return len({round(w["top"]) for w in words
                    if band_top <= (w["top"] + w["bottom"]) / 2 < band_bottom and keep(w)})

    regions: list[tuple[float, float, float | None]] = []
    for band_top, band_bottom, band_gutter in bands:
        if band_gutter is not None and (
            side_lines(band_top, band_bottom, lambda w: w["x1"] <= band_gutter) < 3
            or side_lines(band_top, band_bottom, lambda w: w["x0"] >= band_gutter) < 3
        ):
            band_gutter = None
        if regions and regions[-1][2] is None and band_gutter is None:
            regions[-1] = (regions[-1][0], band_bottom, None)
        else:
            regions.append((band_top, band_bottom, band_gutter))
    return regions


def _split_columns(words, left, right, band_top, band_bottom, depth=0):
    """Split one column side again when it holds further columns (3 or 4 total)."""
    inside = [w for w in words if left <= (w["x0"] + w["x1"]) / 2 < right
              and band_top <= (w["top"] + w["bottom"]) / 2 < band_bottom]
    if depth >= 1 or not inside:
        return [(left, right)]
    for start, end, gutter in _column_regions(inside, left, right, band_top, band_bottom):
        if gutter is None or end - start < (band_bottom - band_top) * 0.6:
            continue
        parts = [
            [w for w in inside if w["x1"] <= gutter],
            [w for w in inside if w["x0"] >= gutter],
        ]
        gap = min(w["x0"] for w in parts[1]) - max(w["x1"] for w in parts[0]) if all(parts) else 0
        # Require a real gutter and prose on both sides, so a hanging "[1]"
        # number column or a table column is never split off.
        if gap >= 12 and all(len(part) >= 2 * len({round(w["top"]) for w in part}) for part in parts):
            return (_split_columns(words, left, gutter, band_top, band_bottom, depth + 1)
                    + _split_columns(words, gutter, right, band_top, band_bottom, depth + 1))
    return [(left, right)]


def _rotated_lines(page):
    """Rebuild reading lines when a page shows its text sideways or upside down."""
    chars = [c for c in page.chars if c.get("text", "")]
    if not chars or sum(1 for c in chars if c.get("upright", True)) >= len(chars) / 2:
        return None
    return _sideways_lines(chars, page.width, page.height)


def _sideways_lines(chars, width, height):
    """Read rotated characters along their own direction; each char's matrix decides."""
    mapped = []
    for c in chars:
        a, b = c["matrix"][0], c["matrix"][1]
        if b < 0:  # reads top to bottom
            along, across = (c["top"], c["bottom"]), (width - c["x1"], width - c["x0"])
        elif b > 0:  # reads bottom to top
            along, across = (height - c["bottom"], height - c["top"]), (c["x0"], c["x1"])
        elif a < 0:  # upside down
            along, across = (width - c["x1"], width - c["x0"]), (height - c["bottom"], height - c["top"])
        else:
            continue
        mapped.append({**c, "x0": along[0], "x1": along[1], "top": across[0], "bottom": across[1],
                       "doctop": across[0], "upright": True, "width": along[1] - along[0]})
    rows: dict[int, list] = {}
    for c in sorted(mapped, key=lambda c: (c["top"], c["x0"])):
        rows.setdefault(round(c["top"] / 3), []).append(c)
    lines = []
    for key in sorted(rows):
        row = sorted(rows[key], key=lambda c: c["x0"])
        text = row[0]["text"]
        for previous, current in zip(row, row[1:]):
            if current["x0"] - previous["x1"] > float(current.get("size", 10)) * 0.15:
                text += " "
            text += current["text"]
        lines.append(" ".join(text.split()))
    return [TAG_LIKE.sub(r"\\<", line) for line in lines if line]


def _annotation_markdown(annots, page):
    """List links, filled form fields and comments; they live outside the page text."""
    from pdfminer.pdftypes import resolve1
    from pdfminer.psparser import PSLiteral
    from pdfminer.utils import decode_text

    def text(value):
        value = resolve1(value)
        if isinstance(value, PSLiteral):
            value = value.name
        elif isinstance(value, bytes):
            value = decode_text(value)
        elif not isinstance(value, (str, int, float)):
            value = ""
        return " ".join(str(value).split())

    escape = escape_inline
    words = None
    links, fields, notes = [], [], []
    for annot in annots:
        data = resolve1(annot.get("data")) or {}
        if not isinstance(data, dict):
            continue
        kind = text(data.get("Subtype"))
        uri = annot.get("uri")
        if kind == "Link" and uri and markdown_link("", str(uri)):
            if words is None:
                words = page.extract_words(**WORD_GAP)
            anchor = " ".join(w["text"] for w in words
                              if annot["x0"] <= (w["x0"] + w["x1"]) / 2 <= annot["x1"]
                              and annot["top"] <= (w["top"] + w["bottom"]) / 2 <= annot["bottom"])
            links.append(markdown_link(anchor, str(uri)))
        elif kind == "Widget":
            parent = resolve1(data.get("Parent")) or {}
            parent = parent if isinstance(parent, dict) else {}
            value = text(data.get("V", parent.get("V")))
            name = text(data.get("TU") or parent.get("TU") or data.get("T") or parent.get("T")) or "Field"
            if value and value != "Off":
                fields.append(f"{escape(name)}: {escape(value)}")
        elif kind not in {"Popup", "Link"} and text(data.get("Contents")):
            author = text(data.get("T"))
            notes.append((escape(author) + ": " if author else "") + escape(text(data.get("Contents"))))
    return note_lists((("Links", links), ("Form fields", fields), ("Comments", notes)))


_WORD = re.compile(r"[^\W_]{3,}")
_RTL = re.compile("[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc]")
_PRESENTATION = re.compile("[\ufb00-\ufdff\ufe70-\ufefe]+")
_LTR_RUN = re.compile(r"[0-9A-Za-z](?:[0-9A-Za-z.,:%/-]*[0-9A-Za-z])?")


def _logical_text(text):
    """pdfminer returns right-to-left lines in visual order, often as presentation forms."""
    letters = [c for c in text if c.isalpha()]
    if letters and 2 * sum(1 for c in letters if _RTL.match(c)) >= len(letters):
        # Reverse into reading order, then turn Latin and digit runs back around.
        text = _LTR_RUN.sub(lambda match: match.group()[::-1], text[::-1])
    # After reversing: a lam-alef ligature expands to two letters already in order.
    return _PRESENTATION.sub(lambda match: unicodedata.normalize("NFKC", match.group()), text)


def _table_keeps_text(table, rows, page):
    """Reject a detected table whose cells hold under half the text lying beneath it."""
    x0, top, x1, bottom = table.bbox
    beneath = sum(1 for c in page.chars if not c["text"].isspace()
                  and x0 <= (c["x0"] + c["x1"]) / 2 <= x1 and top <= (c["top"] + c["bottom"]) / 2 <= bottom)
    held = sum(len("".join((value or "").split())) for row in rows for value in row)
    return held * 2 >= beneath


def _line_style(line, body_size):
    chars = [c for c in line.get("chars", []) if c.get("text", "").strip()]
    if not chars:
        return "text", 0.0
    fonts = [c.get("fontname", "") for c in chars]
    size = max(float(c.get("size", body_size)) for c in chars)
    if all(re.search(r"courier|mono|consol", f, re.I) for f in fonts):
        return "code", size
    bold = sum(1 for f in fonts if re.search(r"bold|black|heavy", f, re.I)) / len(fonts)
    text = line["text"].strip()
    short = len(text) <= 120 and not text.endswith((".", ",", ";"))
    if short and (size >= body_size * 1.15 or bold >= 0.8):
        return "heading", size
    return "text", size


def _heading_markdown(text, size, body_size):
    if size >= body_size * 1.15:
        return "# " + text
    numbered = _NUMBERED_HEADING.match(text)
    depth = len(numbered.group(1).split(".")) if numbered else 1
    return "#" * min(depth + 1, 6) + " " + text


def _blocks(items, body_size, page_height):
    """Merge sorted lines into paragraphs, headings and code blocks.

    ``items`` are (top, x0, line-dict | _TableBlock | media token). A new
    paragraph starts after a short line, a wider vertical gap, a style
    change, a list marker, or any table or image between two lines.
    """
    lines = [item for _top, _x, item in items if isinstance(item, dict)]
    if lines:
        col_left = min(line["x0"] for line in lines)
        col_right = max(line["x1"] for line in lines)
        heights = sorted(line["bottom"] - line["top"] for line in lines)
        line_height = heights[len(heights) // 2]
    out: list[tuple[float, float, str | _TableBlock]] = []
    current = None  # [kind, top, x0, parts, last_line, size]

    def flush():
        nonlocal current
        if current is None:
            return
        kind, top, x0, parts, _last, size = current
        if kind == "code":
            text = fenced("\n".join(parts)).rstrip("\n")
        elif kind == "heading":
            text = _heading_markdown(TAG_LIKE.sub(r"\\<", " ".join(parts)), size, body_size)
        else:
            text = parts[0]
            for part in parts[1:]:
                text = text + part if text.endswith("-") and part[:1].isalpha() else text + " " + part
            text = TAG_LIKE.sub(r"\\<", text)
        out.append((top, x0, text))
        current = None

    for top, x0, item in items:
        if not isinstance(item, dict):
            flush()
            out.append((top, x0, item))
            continue
        text = _logical_text(item["text"].strip())
        if not text:
            continue
        if text.isdigit() and item["top"] > page_height * 0.88:
            continue  # page number in the footer
        kind, size = _line_style(item, body_size)
        if current is not None:
            previous = current[4]
            gap = item["top"] - previous["bottom"]
            short = previous["x1"] < col_right - (col_right - col_left) * 0.12
            ending = previous["text"].rstrip()
            # A trailing initial ("S.") is a name, not the end of a sentence.
            closes = ending.endswith((".", ":", "?", "!")) and not re.search(r"(?:^|\s)[A-Z]\.$", ending)
            shifted = abs(item["x0"] - previous["x0"]) > 8
            centered = (
                previous["x0"] > col_left + 8
                and abs((previous["x0"] + previous["x1"]) / 2 - (col_left + col_right) / 2) < 6
            )
            # Ragged-right text and hanging indents keep wrapping; a paragraph ends at
            # a sentence end that is short or followed by an indent change, or after
            # a centred line such as a caption.
            ends_paragraph = (closes and (short or shifted)) or (short and centered)
            same = kind == current[0] and (kind != "heading" or abs(size - current[5]) < 0.5)
            new_text_block = kind == "text" and (ends_paragraph or _LIST_MARKER.match(text))
            new_heading = kind == "heading" and _NUMBERED_HEADING.match(text)
            max_gap = line_height * (2.5 if kind == "code" else 0.8)
            if not same or gap > max_gap or new_text_block or new_heading:
                flush()
        if current is None:
            current = [kind, item["top"], item["x0"], [text], item, size]
        else:
            current[3].append(item["text"].rstrip() if kind == "code" else text)
            current[4] = item
    flush()
    return out


class LayoutPdfConverter:
    def __init__(self, options):
        self.options = options

    def convert(self, source):
        from pdfplumber.utils.exceptions import MalformedPDFException, PdfminerException
        try:
            return self._layout(source)
        except (PdfminerException, MalformedPDFException, TypeError) as exc:
            # pdfminer rejects some files PDFium reads (missing MediaBox, Brotli, odd dicts).
            import pypdfium2 as pdfium
            try:
                return self._plain_text(source)
            except pdfium.PdfiumError:
                raise exc from None

    def _plain_text(self, source):
        import pypdfium2 as pdfium
        document = pdfium.PdfDocument(str(source))
        sections = []
        try:
            if len(document) > self.options.max_pdf_pages:
                raise ValueError("PDF exceeds max_pdf_pages")
            for number in range(1, len(document) + 1):
                page = document[number - 1]
                try:
                    text_page = page.get_textpage()
                    body = TAG_LIKE.sub(r"\\<", text_page.get_text_range().replace("\r\n", "\n").strip())
                    text_page.close()
                finally:
                    page.close()
                if body:
                    marker = (f"## Page {number}" if self.options.metadata_mode == "embedded"
                              else f"<!-- Page {number} -->")
                    sections.append(f"{marker}\n\n{body}")
        finally:
            document.close()
        warnings = ["PDF layout analysis failed on this file; plain text was extracted "
                    "without tables, headings, or reading-order repair."]
        if not sections:
            warnings.append("No PDF text layer was extracted. Images are not OCR text.")
        return ConversionResult(source, "pdf", "\n\n".join(sections), tuple(warnings))

    @staticmethod
    def _pdfium_text(document, index, items):
        """PDFium's text for a page whose layout output holds under half of PDFium's words."""
        if document is None:
            return None
        import pypdfium2 as pdfium
        try:
            pdfium_page = document[index]
            try:
                text_page = pdfium_page.get_textpage()
                text = text_page.get_text_range().replace("\r\n", "\n").replace("\r", "\n")
                text_page.close()
            finally:
                pdfium_page.close()
        except pdfium.PdfiumError:
            return None
        expected = {word.lower() for word in _WORD.findall(text)}
        produced = set()
        for _top, _left, item in items:
            content = item if isinstance(item, str) else " ".join(cell.text for row in item.rows for cell in row)
            produced.update(word.lower() for word in _WORD.findall(content))
        # Both readers can mis-decode a font; switch only when the layout output is
        # short of words, not merely different from PDFium's.
        if len(expected) < 10 or 2 * len(expected & produced) >= len(expected) or 2 * len(produced) >= len(expected):
            return None
        return "\n\n".join(TAG_LIKE.sub(r"\\<", line.strip()) for line in text.split("\n") if line.strip())

    def _layout(self, source):
        warnings: list[str] = []
        media_slots: list[PageMediaSlot] = []
        pages: list[_PageRecord] = []
        has_text = False
        two_column_pages = 0
        rotated_pages = 0
        annotated_pages = 0
        fallback_pages = 0
        dropped_tables = 0
        import pypdfium2 as pdfium
        try:
            pdfium_document = pdfium.PdfDocument(str(source))
        except pdfium.PdfiumError:
            pdfium_document = None
        with pdfplumber.open(source) as document:
            for number, page in enumerate(document.pages, 1):
                if number > self.options.max_pdf_pages:
                    raise ValueError("PDF exceeds max_pdf_pages")
                detected_tables = page.find_tables()
                if sum(len(table.cells) for table in detected_tables) > self.options.max_cells:
                    raise ValueError("PDF tables exceed max_cells on a page")
                # A grid that captures text it cannot place in cells would remove that text.
                extracted = [(table, table.extract(**WORD_GAP)) for table in detected_tables]
                kept = [(table, rows) for table, rows in extracted if _table_keeps_text(table, rows, page)]
                dropped_tables += len(extracted) - len(kept)
                detected_tables = [table for table, _rows in kept]

                table_blocks: list[_TableBlock] = []
                for detected, raw_rows in kept:
                    repaired_rows: list[list[str]] = []
                    repair_count = 0
                    for row in raw_rows:
                        repaired_row = []
                        for value in row:
                            repaired, changes = _repair_cell_text(value or "")
                            repaired_row.append(repaired)
                            repair_count += changes
                        repaired_rows.append(repaired_row)

                    xs = sorted({value for cell in detected.cells for value in (cell[0], cell[2])})
                    ys = sorted({value for cell in detected.cells for value in (cell[1], cell[3])})
                    rows: list[list[_Cell]] = []
                    for detected_row, values in zip(detected.rows, repaired_rows):
                        cells = []
                        for cell, value in zip(detected_row.cells, values):
                            if cell is None:
                                continue
                            x0, y0, x1, y1 = cell
                            cells.append(_Cell(
                                value,
                                xs.index(x1) - xs.index(x0),
                                ys.index(y1) - ys.index(y0),
                                tuple(cell),
                            ))
                        rows.append(cells)

                    geometry = {
                        "page": number,
                        "bbox": list(detected.bbox),
                        "cells": [list(cell) for cell in detected.cells],
                        "rows": repaired_rows,
                    }
                    if repair_count:
                        geometry["raw_rows"] = raw_rows
                    table_blocks.append(_TableBlock(
                        page=number,
                        page_height=page.height,
                        bbox=tuple(detected.bbox),
                        columns=tuple(xs),
                        rows=rows,
                        geometry=geometry,
                        repair_count=repair_count,
                        segments=[geometry],
                    ))

                image_blocks: list[tuple[float, float, str]] = []
                if self.options.pdf_mode == "images":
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

                def outside_tables(obj):
                    if obj.get("object_type") != "char":
                        return True
                    x = (obj["x0"] + obj["x1"]) / 2
                    y = (obj["top"] + obj["bottom"]) / 2
                    return not any(
                        table.bbox[0] <= x <= table.bbox[2]
                        and table.bbox[1] <= y <= table.bbox[3]
                        for table in detected_tables
                    )

                text_page = page.filter(outside_tables)
                rotated = _rotated_lines(text_page)
                sideways = [c for c in text_page.chars if not c.get("upright", True) and c.get("text", "")]
                if rotated is None and sideways:
                    # A few sideways chars (margin labels) would be read as one reversed line.
                    text_page = text_page.filter(lambda obj: obj.get("object_type") != "char" or obj.get("upright", True))
                page_left, page_top, page_right, page_bottom = page.bbox
                if self.options.pdf_columns == 1:
                    regions = [(page_top, page_bottom, None)]
                elif self.options.pdf_columns == 2:
                    regions = [(page_top, page_bottom, (page_left + page_right) / 2)]
                else:
                    words = text_page.extract_words(**WORD_GAP)
                    regions = _column_regions(words, page_left, page_right, page_top, page_bottom)
                    two_column_pages += any(gutter is not None for *_bounds, gutter in regions)
                sizes = [float(char["size"]) for char in text_page.chars if char.get("text", "").strip()]
                body_size = statistics.median(sizes) if sizes else 10.0
                ordered_page: list[tuple[float, float, str | _TableBlock]] = []
                for region_top, region_bottom, gutter in regions:
                    if gutter is None:
                        sides = [(page_left, page_right)]
                    elif self.options.pdf_columns == "auto":
                        sides = (_split_columns(words, page_left, gutter, region_top, region_bottom)
                                 + _split_columns(words, gutter, page_right, region_top, region_bottom))
                    else:
                        sides = [(page_left, gutter), (gutter, page_right)]
                    for left, right in sides:
                        def in_region(obj, left=left, right=right, region_top=region_top, region_bottom=region_bottom):
                            if obj.get("object_type") != "char":
                                return True
                            x = (obj["x0"] + obj["x1"]) / 2
                            y = (obj["top"] + obj["bottom"]) / 2
                            return left <= x < right and region_top <= y < region_bottom

                        lines = text_page.filter(in_region).extract_text_lines(
                            layout=False, strip=False, **WORD_GAP
                        )
                        items: list[tuple[float, float, object]] = [
                            (line["top"], line["x0"], line) for line in lines
                        ]
                        items.extend(
                            (table.bbox[1], table.bbox[0], table)
                            for table in table_blocks
                            if left <= table.bbox[0] < right and region_top <= table.bbox[1] < region_bottom
                        )
                        items.extend(
                            block for block in image_blocks
                            if left <= block[1] < right and region_top <= block[0] < region_bottom
                        )
                        items.sort(key=lambda item: (item[0], item[1]))
                        ordered_page.extend(_blocks(items, body_size, page.height))
                if rotated is None and sideways:
                    rotated_pages += 1
                    ordered_page.append((page.height, 0.0, "\n\n".join(_sideways_lines(sideways, page.width, page.height))))
                elif rotated is not None:
                    rotated_pages += 1
                    ordered_page = [(0.0, 0.0, "\n".join(rotated))] + [
                        item for item in ordered_page if not isinstance(item[2], str)
                        or item[2].startswith("HYBRIDPAGE")
                    ]
                try:
                    annots = page.annots
                except (KeyError, TypeError, ValueError):  # an annotation without /Rect
                    annots = []
                    warnings.append("Some PDF annotations are malformed and were skipped.")
                extras = _annotation_markdown(annots, page) if annots else ""
                fallback = self._pdfium_text(pdfium_document, number - 1, ordered_page)
                if fallback is not None:
                    fallback_pages += 1
                    ordered_page = [(0.0, 0.0, fallback)] + [
                        item for item in ordered_page if not isinstance(item[2], str)
                        or item[2].startswith("HYBRIDPAGE")
                    ]
                if extras:
                    annotated_pages += 1
                    ordered_page.append((page.height, 0.0, extras))
                page_columns = [ordered_page]

                has_text = has_text or bool(text_page.chars) or any(
                    cell.text
                    for table in table_blocks
                    for row in table.rows
                    for cell in row
                )
                token = None
                if self.options.pdf_mode == "pages":
                    token = "HYBRIDPAGE" + uuid4().hex.upper()
                    media_slots.append(PageMediaSlot(token, number))
                pages.append(_PageRecord(number, page_columns, table_blocks, token))
                page.close()

        joined = _stitch_continued_tables(pages)
        repaired = sum(
            table.repair_count
            for page in pages
            for table in page.tables
            if not table.suppressed
        )
        if repaired:
            warnings.append(
                f"Repaired {repaired} structured token wrap(s) inside PDF table cells; "
                "verify source values."
            )
        if joined:
            warnings.append(
                f"Joined table continuations across {joined} PDF page "
                "boundary/boundaries using matching column geometry."
            )

        sections: list[str] = []
        for page in pages:
            rendered_columns = []
            for column in page.columns:
                blocks = []
                for _top, _left, item in column:
                    if isinstance(item, _TableBlock):
                        if item.suppressed:
                            continue
                        blocks.append(_render_table(item, self.options.metadata_mode))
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
        if fallback_pages:
            warnings.append(
                f"The layout reader missed most text on {fallback_pages} PDF page(s); PDFium's plain "
                "text was used there, without headings or tables."
            )
        if dropped_tables:
            warnings.append(
                f"{dropped_tables} PDF table grid(s) could not hold their text and were read as plain text."
            )
        if annotated_pages:
            warnings.append(
                f"Links, filled form fields, and comments from {annotated_pages} PDF page(s) "
                "are listed after each page's text."
            )
        if rotated_pages:
            warnings.append(
                f"Rotated text on {rotated_pages} PDF page(s) was re-ordered line by line; check it."
            )
        if not has_text:
            warnings.append("No PDF text layer was extracted. Images are not OCR text.")
        if two_column_pages:
            warnings.append(
                f"Detected multiple text columns on {two_column_pages} PDF page(s) from page "
                "geometry; review the reading order for irregular layouts."
            )
        markdown = "\n\n".join(sections)
        unmapped = len(re.findall(r"\(cid:\d+\)", markdown))
        if unmapped:
            warnings.append(
                f"{unmapped} PDF character(s) have no Unicode mapping in their font and appear "
                "as (cid:N); that text cannot be recovered without OCR."
            )
        return ConversionResult(
            source,
            "pdf",
            markdown,
            tuple(warnings),
            page_media_slots=tuple(media_slots),
        )
