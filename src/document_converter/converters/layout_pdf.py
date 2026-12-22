"""Page-aware PDF text and geometric tables, without speculative cleanup."""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field
import html
import json
import math
import re
import statistics
import unicodedata
from uuid import uuid4

import pdfplumber

from ..core.models import ConversionResult, PageMediaSlot
from ..core.serialization import (
    TAG_LIKE, escape_inline, fenced, markdown_link, metadata_section, note_lists, table as pipe_table,
)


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
class _Heading:
    text: str
    size: float


@dataclass
class _PageRecord:
    number: int
    height: float
    body_size: float
    # One list per reading region; items are (top, x0, line dict | _TableBlock | text).
    groups: list[list[tuple[float, float, dict | str | _TableBlock]]]
    tables: list[_TableBlock]
    media_token: str | None


_PLAIN_NUMBER = re.compile(r"[\d.,:/%+$€£()-]+")


def _repair_cell_text(value: str) -> tuple[str, int]:
    """Repair line wraps that split one structured token inside a table cell.

    Stacked values ("73.2", "76.4") and sentences or labels that end a line are
    separate lines, not halves of one token, so they are never glued together.
    """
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
        left_token, right_token = left.split()[-1], right_stripped.split()[0]
        left_char, right_char = left[-1], right_stripped[0]
        stacked = _PLAIN_NUMBER.fullmatch(left_token) or _PLAIN_NUMBER.fullmatch(right_token)
        digit_fragment = left_char.isdigit() and right_char.isdigit() and not _PLAIN_NUMBER.fullmatch(left_token)
        structured = len(left_token) > 5 and re.search(r"[._:@=/{\"]", left_token[:-1])
        punctuation_fragment = (
            left_char in "_@={[("
            or (left_char in ".:" and structured and (right_char.islower() or right_char.isdigit()))
            or (left_char in "-/" and len(left_token) > 1)
            or right_char in ",;)]}"
            or (right_char in "._:@=" and not stacked)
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
        cells = []
        for cell in row:
            text = html.escape(cell.text).replace("\n", "<br>")
            if cell.media_tokens:
                separator = "<br>" if text else ""
                text += separator + "<br>".join(cell.media_tokens)
            spans = (f' colspan="{cell.colspan}" rowspan="{cell.rowspan}"'
                     if cell.colspan > 1 or cell.rowspan > 1 else "")
            cells.append(f"<td{spans}>{text}</td>")
        content.append("<tr>" + "".join(cells) + "</tr>")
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

# Private marks carried through text extraction and resolved in _finish(). Unicode
# noncharacters: a document has no legitimate use for them.
_HYPHEN, _SUP, _SUP_END, _SUB, _SUB_END = "\ufdd0", "\ufdd1", "\ufdd2", "\ufdd3", "\ufdd4"
_MARKS = re.compile("[\ufdd0-\ufdd4]")

_BULLETS = "•∙▪◦●○■□‣⁃➢➤►✓✔\uf0b7\uf0a7\uf0d8\uf0fc\uf076\uf0a8"
# [n], (1) / 1. / 1) and a. / a); not initials ("A.") or abbreviations ("no.", "vol.").
_LIST_MARKER = re.compile(r"^(?:\[\d+\]|[·\-–*]|\(?\d{1,2}[.)]|\(?[a-z][.)])\s")
_NUMBERED_HEADING = re.compile(r"^(\d{1,2}(?:\.\d+)*)\.?\s+\S")
_PAGE_NUMBER = re.compile(
    r"^(?:page|hal(?:aman)?\.?|seite|p\.)?\s*[-–—]?\s*\d{1,4}(?:\s*(?:/|of|dari|von|de|sur)\s*\d{1,4})?\s*[-–—]?$", re.I)
_SENTENCE_END = re.compile("[.:?!。？！][\")”’\\]]*(?:\ufdd1[^\ufdd2]*\ufdd2)?$")
_LEADERS = re.compile(r"(?:\.\s?){5,}")
_CJK = re.compile("[\u3000-\u30ff\u3400-\u9fff\uf900-\ufaff\uff00-\uffef]")
_BOLD = re.compile(r"bold|black|heavy|demi|medi(?!um)|cmbx|sfbx|cmssbx", re.I)
# Old TeX text fonts name no Unicode for their ligatures; the slots are the same in all of them.
_TEX_TEXT = re.compile(r"(?:^|\+)cm(?:r|bx|ti|sl|ss)[a-z]*\d", re.I)
_TEX_LIGATURES = {"(cid:11)": "ff", "(cid:12)": "fi", "(cid:13)": "fl", "(cid:14)": "ffi", "(cid:15)": "ffl"}
_MONO = re.compile(r"courier|mono(?!type)|consol|cmtt|menlo|typewriter", re.I)


def _settle_baselines(chars):
    """Give every upright character the same box around its baseline.

    A font's declared descent can be wildly off (TeX symbol fonts: a full line), which
    puts "∈" or "{" on the neighbouring line. The text matrix holds the true baseline;
    the per-font median keeps text rise, which the matrix leaves out.
    """
    fonts: dict[str, list] = {}
    for c in chars:
        if c.get("upright", True) and c["matrix"][3] > 0 and c["size"] > 0:
            fonts.setdefault(c["fontname"], []).append(c)
    for members in fonts.values():
        descent = statistics.median((c["y0"] - c["matrix"][5]) / c["size"] for c in members)
        if abs(descent + 0.2) < 0.03 or abs(descent) > 2:
            continue
        for c in members:
            shift = (descent + 0.2) * c["size"]
            for key in ("top", "bottom", "doctop"):
                c[key] += shift


def _mark_scripts(chars):
    """Mark raised and lowered small characters and put them on their base line.

    Without this "10²⁰" reads as 1020, and a subscript becomes a line of its own.
    """
    base_of: dict[int, dict] = {}
    index = 0
    while index < len(chars):
        c = chars[index]
        start, index = index, index + 1
        if not c["text"].strip() or not c.get("upright", True):
            continue
        previous = chars[start - 1] if start else None
        base = base_of.get(start - 1, previous)
        if not (base is not None and base["text"].strip() and c["size"] < 0.8 * base["size"]
                and -0.3 * base["size"] < c["x0"] - previous["x1"] < 0.3 * base["size"]
                and c["top"] < base["bottom"] and c["bottom"] > base["top"]):
            base = None
        end = start
        while (index < len(chars) and abs(chars[index]["size"] - c["size"]) < 0.1 * c["size"]
               and abs(chars[index]["bottom"] - c["bottom"]) < 0.2 * c["size"]
               and -c["size"] < chars[index]["x0"] - chars[index - 1]["x1"] < 0.5 * c["size"]):
            if chars[index]["text"].strip():
                end = index
            index += 1
        if base is None and index < len(chars):  # a note mark in front of its text
            following = chars[index]
            if (c["size"] < 0.8 * following["size"] and following["text"].strip()
                    and -0.1 * c["size"] < following["x0"] - chars[end]["x1"] < 0.3 * following["size"]
                    and c["bottom"] < following["bottom"] - 0.2 * following["size"]
                    and c["bottom"] > following["top"]):
                base = following
        if base is None or end - start > 15:
            continue
        if c["bottom"] < base["bottom"] - 0.2 * base["size"]:
            marks = _SUP, _SUP_END
        elif c["bottom"] > base["bottom"] - 0.03 * base["size"] and c["top"] > base["top"] + 0.25 * base["size"]:
            marks = _SUB, _SUB_END
        else:  # small capitals on the same baseline
            marks = "", ""
        for position in range(start, end + 1):
            base_of[position] = base
            for key in ("top", "bottom", "doctop"):
                chars[position][key] = base[key]
        chars[start]["text"] = marks[0] + chars[start]["text"]
        chars[end]["text"] += marks[1]


def _literal(text):
    """Page text that must not turn into tags, links or (invisible) link definitions."""
    return re.sub(r"\](?=[(:])", r"\\]", TAG_LIKE.sub(r"\\<", text))


def _finish(markdown):
    """Resolve the private marks now that the whole document's vocabulary is known."""
    broken = re.compile(rf"([^\W\d_]*)-{_HYPHEN}([^\W\d_]*)")
    rest = broken.sub(" ", markdown).lower()
    words = set(re.findall(r"[^\W\d_]+", rest))
    compounds = set(re.findall(r"[^\W\d_]+-[^\W\d_]+", rest))

    def join(match):
        left, right = match.groups()
        low = left.lower(), right.lower()
        # Keep the hyphen of a compound; drop the one a line break put inside a word.
        if not left or not right or "".join(low) not in words and (
            right[0].isupper() or "-".join(low) in compounds or (low[0] in words and low[1] in words)
        ):
            return left + "-" + right
        return left + right

    markdown = broken.sub(join, markdown)
    markdown = markdown.replace(_SUP_END + _SUP, "").replace(_SUB_END + _SUB, "")
    for mark, tag in ((_SUP, "<sup>"), (_SUP_END, "</sup>"), (_SUB, "<sub>"), (_SUB_END, "</sub>")):
        markdown = markdown.replace(mark, tag)
    return _MARKS.sub("", markdown)


def _join_lines(left, right):
    """Join two lines of one paragraph; a line-end hyphen is judged later in _finish()."""
    if re.search(r"\w-$", left) and right[:1].isalnum():
        return left + _HYPHEN + right
    if left and right and _CJK.match(left[-1]) and _CJK.match(right[0]):
        return left + right
    return left + " " + right


def _light_annotations(page):
    """Keep only the annotation keys this converter reads.

    pdfplumber resolves annotations recursively and fails the whole page on tagged
    PDFs whose annotations point back into the structure tree.
    """
    from pdfminer.pdftypes import resolve1
    from pdfminer.psparser import LIT

    light = []
    for annot in resolve1(page.page_obj.annots) or []:
        annot = resolve1(annot)
        if not isinstance(annot, dict):
            continue
        kept = {key: annot[key] for key in ("Rect", "Subtype", "T", "TU", "V", "Contents", "Parent") if key in annot}
        action = resolve1(annot.get("A"))
        if isinstance(action, dict) and "URI" in action:
            kept["A"] = {"URI": action["URI"]}
        light.append({**kept, "Type": LIT("Annot")})  # pdfplumber leaves /Parent of an Annot alone
    page.page_obj.annots = light
    return page.annots


def _ruled_tables(page, words):
    """Tables from drawn lines, without the grids that only decorate or cut through text."""
    from pdfplumber.table import Table

    def visible(obj):
        # White boxes without an outline sit behind pasted text; nobody sees a grid there.
        if obj.get("object_type") not in ("rect", "curve") or obj.get("stroke") or not obj.get("fill"):
            return True
        color = obj.get("non_stroking_color")
        color = tuple(color) if isinstance(color, (list, tuple)) else (color,)
        return color not in {(1,), (1, 1, 1), (0, 0, 0, 0)}

    found = []
    for table in page.filter(visible).find_tables():
        cells = []
        for row in table.rows:
            line = [cell for cell in row.cells if cell is not None]
            for cell in line:
                last = cells[-1] if cells else None
                # A word running across a cell edge shows that edge is not a border.
                if last and cell is not line[0] and last[1::2] == cell[1::2] and last[2] == cell[0] and any(
                    word["x0"] < cell[0] - 1 and word["x1"] > cell[0] + 1
                    and cell[1] < (word["top"] + word["bottom"]) / 2 < cell[3] for word in words
                ):
                    cells[-1] = (last[0], last[1], cell[2], cell[3])
                else:
                    cells.append(cell)
        # Cells that lie inside other cells would repeat their text; that grid is not a table.
        nested = any(a != b and b[0] - 1 < a[0] and a[2] < b[2] + 1 and b[1] - 1 < a[1] and a[3] < b[3] + 1
                     for a in cells for b in cells)
        found.append((Table(page, cells), nested))
    strips = [table.cells for table, _nested in found if len(table.rows) == 1]
    for cells in _row_rule_grids(page, words, strips):
        x0, top, x1, bottom = Table(page, cells).bbox
        inside = [table for table, _nested in found
                  if table.bbox[0] < x1 and table.bbox[2] > x0 and table.bbox[1] < bottom and table.bbox[3] > top]
        if all(len(table.rows) == 1 for table in inside):  # nothing, or only the header strip
            found = [entry for entry in found if entry[0] not in inside] + [(Table(page, cells), False)]
    return found


def _row_rule_grids(page, words, strips):
    """Cells of tables whose rows are parted by horizontal rules alone, the usual invoice layout.

    The columns are those of a boxed header row, else the white gaps through every row.
    """
    levels: list[list] = []
    for edge in sorted((e for e in page.edges if e["orientation"] == "h"), key=lambda e: e["top"]):
        if levels and edge["top"] - levels[-1][0] < 3:
            levels[-1][1].append((edge["x0"], edge["x1"]))
        else:
            levels.append([edge["top"], [(edge["x0"], edge["x1"])]])
    stacks: list[list] = []
    for y, spans in levels:
        merged = _merge_spans(spans, 2)
        if len(merged) != 1:
            continue
        x0, x1 = merged[0]
        if stacks and abs(stacks[-1][-1][1] - x0) < 4 and abs(stacks[-1][-1][2] - x1) < 4:
            stacks[-1].append((y, x0, x1))
        else:
            stacks.append([(y, x0, x1)])
    for stack in stacks:
        bands = []
        for (top, x0, x1), (bottom, *_rest) in zip(stack, stack[1:]):
            held = [w for w in words if top < (w["top"] + w["bottom"]) / 2 < bottom
                    and x0 < (w["x0"] + w["x1"]) / 2 < x1]
            if held:
                bands.append((top, bottom, held))
            elif len(bands) > 1:
                break
            else:
                bands = []
        if len(bands) < 3:
            continue
        height = statistics.median(w["bottom"] - w["top"] for *_edges, held in bands for w in held)
        columns = _merge_spans([(w["x0"], w["x1"]) for *_edges, held in bands for w in held], 0.6 * height)
        for strip in strips:
            if abs(strip[0][1] - bands[0][0]) < 4 and len(strip) > len(columns) and not any(
                w["x0"] < cell[0] - 1 and w["x1"] > cell[0] + 1 for cell in strip for *_edges, held in bands for w in held
            ):
                columns = [(cell[0], cell[2]) for cell in strip]
        texts = [[[w for w in held if x0 < (w["x0"] + w["x1"]) / 2 < x1] for x0, x1 in columns] for *_edges, held in bands]
        # Two columns with several lines each are several rows between two rules.
        if any(sum(max(w["bottom"] for w in cell) - min(w["bottom"] for w in cell) > 0.5 * height
                   for cell in row if cell) > 1 for row in texts):
            continue
        if len(columns) < 3 or sum(bool(cell) for row in texts for cell in row) < 0.6 * len(bands) * len(columns):
            continue
        left, right = stack[0][1:]
        edges = [left, *((a[1] + b[0]) / 2 for a, b in zip(columns, columns[1:])), right]
        yield [(x0, top, x1, bottom) for top, bottom, _held in bands for x0, x1 in zip(edges, edges[1:])]


def _merge_spans(spans, gap):
    """Join spans that overlap or lie within ``gap`` of each other."""
    merged: list[tuple[float, float]] = []
    for start, end in sorted(spans):
        if merged and start - merged[-1][1] <= gap:
            merged[-1] = (merged[-1][0], max(merged[-1][1], end))
        else:
            merged.append((start, end))
    return merged


def _segments(row):
    """Split one text row into cells at gaps wider than a letter height."""
    row = sorted(row, key=lambda w: w["x0"])
    height = statistics.median(w["bottom"] - w["top"] for w in row)
    cells = [[row[0]]]
    for word in row[1:]:
        marker = len(cells) == len(cells[0]) == 1 and (
            row[0]["text"] in _BULLETS or _LIST_MARKER.match(row[0]["text"] + " "))
        dots = word["text"] == "." or all(w["text"] == "." for w in cells[-1])  # leaders are not cells
        if word["x0"] - cells[-1][-1]["x1"] > height and not marker and not dots:
            cells.append([word])
        else:
            cells[-1].append(word)
    return [(cell[0]["x0"], max(w["x1"] for w in cell), " ".join(w["text"] for w in cell), len(cell)) for cell in cells]


def _aligned_tables(words, bold_rows, mono_rows, min_columns, max_words):
    """Find tables set only by alignment, as (bbox, Markdown).

    Rows that split at wide gaps into cells form a table when the cells of at least
    three rows (two for four or more columns) line up into shared columns.
    """
    rows: list[list] = []
    for word in sorted(words, key=lambda w: w["bottom"]):
        if rows and word["bottom"] - rows[-1][0]["bottom"] <= 2:
            rows[-1].append(word)
        else:
            rows.append([word])
    runs: list[list] = [[]]
    for row in rows:
        top, bottom = min(w["top"] for w in row), max(w["bottom"] for w in row)
        height = statistics.median(w["bottom"] - w["top"] for w in row)
        cells = _segments(row)
        single = len(cells) == 1
        if single and all(len(before["cells"]) == 1 for before in runs[-1][-2:]):
            runs.append([])  # three lines in a row without cells are a paragraph
        if runs[-1]:
            before = runs[-1][-1]
            if top - before["bottom"] > 2 * height or height > 1.3 * before["height"]:
                runs.append([])
        if round(bottom) in mono_rows or (single and (cells[0][3] > 12 or round(bottom) in bold_rows)):
            runs.append([])
        elif runs[-1] or not single:
            runs[-1].append({"top": top, "bottom": bottom, "height": height, "cells": cells})
    found = []
    for run in runs:
        result = _aligned_table(run, min_columns, max_words)
        if result is None:
            continue
        (x0, top, x1, bottom), text, held = result
        # The text under the table leaves the page: it must all be in the table.
        if held == sum(x0 <= (w["x0"] + w["x1"]) / 2 <= x1 and top <= (w["top"] + w["bottom"]) / 2 <= bottom
                       for w in words):
            found.append(((x0, top, x1, bottom), text))
    return found


def _aligned_table(run, min_columns, max_words):
    many = [row for row in run if len(row["cells"]) > 1]
    if len(many) < 2:
        return None

    def overlaps(cell, start, end):
        return min(cell[1], end) - max(cell[0], start) > min(1, (cell[1] - cell[0]) / 2)

    def spanning(cell):
        return any(sum(overlaps(cell, *other[:2]) for other in row["cells"]) > 1 for row in many)

    narrow = [cell for row in many for cell in row["cells"] if not spanning(cell)]
    if len(narrow) < 0.75 * sum(len(row["cells"]) for row in many):
        return None
    columns: list[list[float]] = []
    for cell in sorted(narrow):
        if columns and cell[0] < columns[-1][1] - 1:
            columns[-1][1] = max(columns[-1][1], cell[1])
        else:
            columns.append([cell[0], cell[1]])
    if len(columns) < min_columns or len(many) < (2 if len(columns) >= 4 else 3):
        return None
    if len(many) == 2 and len(many[0]["cells"]) != len(many[1]["cells"]):
        return None
    members = [[cell for cell in narrow if overlaps(cell, *column)] for column in columns]
    if not all(members) or len(narrow) < 0.35 * len(many) * len(columns) or sum(len(m) > 1 for m in members) < min_columns:
        return None
    lengths = [statistics.median(cell[3] for cell in m) for m in members]
    if min(lengths) > 2:  # columns of text, not of values
        return None
    for column, cells, length in zip(columns, members, lengths):
        # Long cells that fill their column are lines of prose; ragged ones are labels.
        filled = sum(cell[1] > column[1] - 2 * many[0]["height"] for cell in cells)
        if length > max_words and (length > 12 or 2 * filled >= len(cells)):
            return None
    # Chance gaps in prose do not share a left edge, right edge or centre.
    aligned = sum(
        any(other is not cell and min(abs(cell[0] - other[0]), abs(cell[1] - other[1]),
                                      abs(cell[0] + cell[1] - other[0] - other[1]) / 2) < 2.5 for other in m)
        for m in members for cell in m)
    if aligned < 0.7 * len(narrow):
        return None

    def column_of(cell):
        return next((n for n, column in enumerate(columns) if overlaps(cell, *column)), None)

    while run and len(run[0]["cells"]) == 1:
        run = run[1:]
    while len(run[-1]["cells"]) == 1 and not column_of(run[-1]["cells"][0]):
        run = run[:-1]
    # Baseline steps between rows that have a first cell: the pitch of real rows.
    steps = [b["bottom"] - a["bottom"] for a, b in zip(run, run[1:]) if column_of(b["cells"][0]) == 0]
    pitch = statistics.median(steps) if steps else 0
    grid: list[list[str]] = []
    crowded = 0
    for index, row in enumerate(run):
        texts = [""] * len(columns)
        for cell in row["cells"]:
            at = column_of(cell)
            if at is None:
                at = max((n for n, column in enumerate(columns) if column[0] <= cell[0] + 1), default=0)
            crowded += bool(texts[at])
            texts[at] = (texts[at] + " " + cell[2]).strip()
        # A row with no first cell that hugs the row above holds that row's wrapped text.
        if grid and not texts[0] and row["bottom"] - run[index - 1]["bottom"] < 0.75 * pitch:
            grid[-1] = [_join_lines(old, new) if old and new else old or new for old, new in zip(grid[-1], texts)]
        else:
            grid.append(texts)
    if len(grid) < 2 or crowded > 0.1 * len(run):
        return None
    bbox = (min(cell[0] for row in run for cell in row["cells"]) - 1, run[0]["top"] - 0.5,
            max(cell[1] for row in run for cell in row["cells"]) + 1, run[-1]["bottom"] + 0.5)
    # A bracket is only live Markdown in front of "(": keep citations such as [41] readable.
    text = re.sub(r"&#91;([^&]*)&#93;(?!\()", r"[\1]", pipe_table(grid))
    return bbox, text.rstrip("\n"), sum(cell[3] for row in run for cell in row["cells"])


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


def _slanted(char):
    a, b = abs(char["matrix"][0]), abs(char["matrix"][1])
    return min(a, b) > 0.2 * max(a, b)


def _rotated_lines(page):
    """Rebuild reading lines when a page shows its text sideways or upside down."""
    chars = [c for c in page.chars if c.get("text", "")]
    if not chars or sum(1 for c in chars if c.get("upright", True)) >= len(chars) / 2:
        return None
    return _sideways_lines(chars, page.width, page.height)


def _sideways_lines(chars, width, height):
    """Read rotated characters along their own direction; each char's matrix decides."""
    mapped = []
    slanted: list[str] = []
    before = None
    for c in chars:
        a, b = c["matrix"][0], c["matrix"][1]
        if _slanted(c):  # slanted labels cross each other's rows: keep the order they were drawn in
            near = before is not None and math.dist(before["matrix"][4:], c["matrix"][4:]) < 2 * c["size"]
            slanted = [*slanted[:-1], slanted[-1] + c["text"]] if near else [*slanted, c["text"]]
            before = c
            continue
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
    lines += [" ".join(text.split()) for text in slanted]
    return [_literal(line) for line in lines if line]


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
    """Reject a detected table whose cells hold under half the text lying beneath it, or mostly sideways text."""
    x0, top, x1, bottom = table.bbox
    under = [c for c in page.chars if not c["text"].isspace()
             and x0 <= (c["x0"] + c["x1"]) / 2 <= x1 and top <= (c["top"] + c["bottom"]) / 2 <= bottom]
    beneath = len(under)
    if 2 * sum(not c.get("upright", True) for c in under) > beneath:
        return False  # cells would hold reversed fragments; _sideways_lines() reads such text
    held = sum(len("".join((value or "").split())) for row in rows for value in row)
    return held * 2 >= beneath


def _line_facts(line):
    """Reduce a pdfplumber line to what paragraph building needs; its characters are large."""
    chars = [c for c in line["chars"] if c.get("text", "").strip()]
    sizes = sorted(float(c.get("size", 10)) for c in chars)
    size = sizes[len(sizes) // 2]
    fonts = [c.get("fontname", "") for c in chars]
    facts = {key: line[key] for key in ("x0", "x1", "top", "bottom")}
    facts["size"] = size
    facts["bold"] = sum(1 for f in fonts if _BOLD.search(f)) / len(fonts) >= 0.8
    facts["mono"] = all(_MONO.search(f) for f in fonts)
    text = line["text"].strip()
    if facts["mono"]:
        # Fixed-width text: rebuild indentation and column gaps from the character grid.
        width = statistics.median(c["x1"] - c["x0"] for c in chars) or 1
        text, end, space = "", chars[0]["x0"], 0
        for c in sorted(line["chars"], key=lambda c: c["x0"]):
            if not c["text"].strip():
                space = 1 if text else 0
                continue
            text += " " * max(space, round((c["x0"] - end) / width)) + _MARKS.sub("", c["text"])
            end, space = c["x1"], 0
        facts["pitch"] = width
    else:
        text = _logical_text(text)
        lead, symbol = text[:1], re.search(r"wingding|symbol|dingbat", fonts[0], re.I)
        if lead in _BULLETS or (text[1:2] == " " and (symbol or lead == "o" and "ourier" in fonts[0])):
            facts["bullet"] = True
            text = text[1:].strip()
    facts["text"] = text
    first = end = None
    for c in line["chars"]:
        if first is not None and (not c["text"].strip() or c["x0"] - end > 0.15 * size):
            break
        if c["text"].strip():
            first = c["x0"] if first is None else first
            end = c["x1"]
            if _CJK.match(c["text"]):
                break
    facts["first"] = end - first
    marks = sorted(chars, key=lambda c: c["x0"])
    facts["gaps"] = sum(b["x0"] - a["x1"] > 1.5 * size for a, b in zip(marks, marks[1:]))
    return facts


def _wrap_limits(lines, right, line_height):
    """Set the right edge each line could have filled, so a deliberate break is recognizable.

    That is the edge of the region, or the edge of an inset paragraph whose lines
    are long and mostly wrap there.
    """
    runs: list[list[dict]] = []
    for line in lines:
        if runs and -line_height < line["top"] - runs[-1][-1]["bottom"] <= 0.8 * line_height:
            runs[-1].append(line)
        else:
            runs.append([line])
    for run in runs:
        edge = max(line["x1"] for line in run)
        wrapped = sum(not _breaks(a, b, edge) for a, b in zip(run, run[1:]))
        inset = sum(len(line["text"]) for line in run) >= 40 * len(run) and 2 * wrapped >= len(run) - 1
        for line in run:
            line["limit"] = edge if inset else right


def _breaks(line, following, limit):
    """True when the next line's first word would have fitted on this line, or both are set flush right."""
    # Prose pasted with its own line ends is ragged, but it goes on in lower case.
    prose = line["text"].count(" ") > 2 and following["text"][:1].islower() and re.match(
        r"[^\W\d_]+[,;.]?(?:\s|$)", following["text"])
    return not prose and (
        line["x1"] + 0.75 * line["size"] + following["first"] < limit
        or (abs(line["x1"] - following["x1"]) < 2 and following["x0"] - line["x0"] > 3 * line["size"])
    )


def _blocks(items, body_size):
    """Merge sorted lines into paragraphs, headings, lists and code blocks.

    ``items`` are (top, x0, line facts | _TableBlock | text); the result holds
    text, _Heading and _TableBlock entries in reading order.
    """
    lines = [item for _top, _x, item in items if isinstance(item, dict)]
    if lines:
        col_left = min(line["x0"] for line in lines)
        col_right = max(line["x1"] for line in lines)
        line_height = statistics.median_high([line["bottom"] - line["top"] for line in lines])
        _wrap_limits(lines, col_right, line_height)
    following = {id(a): b for a, b in zip(lines, lines[1:])}
    out: list[str | _Heading | _TableBlock] = []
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
            out.append(fenced("\n".join(
                " " * round((line["x0"] - left) / pitch) + line["text"] for line in current)).rstrip("\n"))
        else:
            for line, after in zip(current, current[1:]):
                if kind != "heading" and (_LEADERS.search(line["text"] + "\n" + after["text"]) or _breaks(line, after, line["limit"])):
                    text += "  \n" + after["text"]
                else:
                    text = _join_lines(text, after["text"])
            text = _literal(text)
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
            closes = _SENTENCE_END.search(previous["text"]) and not re.search(r"(?:^|\s)[A-Z]\.$", previous["text"])
            breaks = _breaks(previous, item, previous["limit"])
            short = previous["x1"] < col_right - (col_right - col_left) * 0.12
            shifted = abs(item["x0"] - previous["x0"]) > 8
            hanging = len(current) == 1 and style and item["x0"] > previous["x0"]
            # A paragraph ends at a sentence end that leaves room or is followed by an indent change.
            ends = closes and (short or shifted or breaks) and not hanging
            wraps = not (closes or breaks or gap > 0.8 * line_height)
        after = following.get(id(item))
        if item["mono"]:
            new_kind = "code"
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
        marker = _LIST_MARKER.match(text) if new_kind == "text" else None
        new_style = "-" if item.get("bullet") else ""
        outdented = shifted and len(current) > 1 and item["x0"] < previous["x0"]
        if marker and not new_style and (not wraps or style or outdented):
            new_style = re.sub(r"\d+", "1", marker.group().strip())
            if new_style in ("·", "–", "-", "*"):
                new_style = "-"
                item["text"] = text[marker.end():]
        if previous and (
            new_kind != kind
            or (kind == "heading" and (abs(item["size"] - previous["size"]) >= 0.5
                                       or _NUMBERED_HEADING.match(text)))
            or gap > line_height * (2.5 if kind == "code" else 0.8)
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
    def margins(page):
        """Lines from each page edge inwards, up to the first one outside the margin."""
        lines = sorted(((entry, group) for group in page.groups for entry in group if isinstance(entry[2], dict)),
                       key=lambda pair: pair[0][2]["top"])
        for side, ordered in (("top", lines), ("bottom", lines[::-1])):
            margin = []
            for entry, group in ordered:
                line = entry[2]
                inside = line["bottom"] < page.height * 0.1 if side == "top" else line["top"] > page.height * 0.88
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
                if number and len(text) <= 80:
                    keys.append((side, int(number.group()) - page.number))
                yield entry, group, keys

    seen = Counter(key for page in pages for key in {key for *_line, keys in margins(page) for key in keys})
    kept, dropped = set(), 0
    for page in pages:
        lines = list(margins(page))
        if len(lines) == sum(map(len, page.groups)):
            continue  # never empty a page
        for entry, group, keys in lines:
            number = _PAGE_NUMBER.match(entry[2]["text"]) and (keys[0][0] == "bottom" or seen[keys[-1]] >= 3)
            if number or (seen[keys[0]] >= 3 and keys[0] in kept) or (len(keys) > 1 and seen[keys[1]] >= 3):
                group.remove(entry)
                dropped += 1
            else:
                kept.add(keys[0])
    return dropped


def _pdfium_page_text(document, index):
    """PDFium's own text for one page; None when PDFium cannot load it."""
    import pypdfium2 as pdfium
    try:
        page = document[index]
        try:
            text_page = page.get_textpage()
            text = text_page.get_text_range().replace("\r\n", "\n").replace("\r", "\n")
            text_page.close()
        finally:
            page.close()
    except pdfium.PdfiumError:
        return None
    # PDFium writes U+FFFE for a line-end hyphen and swallows the line break.
    return re.sub("\ufffe\n?", "-" + _HYPHEN, text)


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
        unreadable = []
        try:
            if len(document) > self.options.max_pdf_pages:
                raise ValueError("PDF exceeds max_pdf_pages")
            for number in range(1, len(document) + 1):
                text = _pdfium_page_text(document, number - 1)
                if text is None:
                    unreadable.append(number)
                    continue
                body = _literal(text.strip())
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
            warnings.append("No PDF text layer was extracted. Images are not OCR text.")
        return ConversionResult(source, "pdf", _finish("\n\n".join(sections)), tuple(warnings))

    @staticmethod
    def _pdfium_text(document, index, groups):
        """PDFium's text for a page whose layout output holds under half of PDFium's words."""
        text = _pdfium_page_text(document, index) if document is not None else None
        if text is None:
            return None
        expected = {word.lower() for word in _WORD.findall(text)}
        produced = set()
        for group in groups:
            for _top, _left, item in group:
                content = (item["text"] if isinstance(item, dict) else item if isinstance(item, str)
                           else " ".join(cell.text for row in item.rows for cell in row))
                produced.update(word.lower() for word in _WORD.findall(content))
        # Both readers can mis-decode a font; switch only when the layout output is
        # short of words, not merely different from PDFium's.
        if (len(expected) < 10 and produced) or 2 * len(expected & produced) >= len(expected) or 2 * len(produced) >= len(expected):
            return None
        return "\n\n".join(_literal(line.strip()) for line in text.split("\n") if line.strip())

    def _table_blocks(self, page, number, words, counts):
        """The ruled tables of a page as blocks."""
        detected_tables = _ruled_tables(page, words)
        if sum(len(table.cells) for table, _nested in detected_tables) > self.options.max_cells:
            raise ValueError("PDF tables exceed max_cells on a page")
        table_blocks: list[_TableBlock] = []
        for detected, nested in detected_tables:
            x0, top, x1, bottom = detected.bbox
            if any(box[0] < x0 + 5 and box[2] > x1 - 5 and box[2] - box[0] > x1 - x0 + 10 for box, _text in _aligned_tables(
                [w for w in words if top < (w["top"] + w["bottom"]) / 2 < bottom], (), (), 3, 5
            )):
                continue  # rules around the inner columns only: read the whole table by alignment
            raw_rows = detected.extract(**WORD_GAP)
            if not any(sum(bool(value) for value in row) > 1 for row in raw_rows) and not self._holds_image(page, detected):
                continue  # a box around text, not a table: the text is read with the page
            # A grid that captures text it cannot place in cells would remove that text, and
            # one whose side runs through words would tear them apart.
            torn = sum(top < (w["top"] + w["bottom"]) / 2 < bottom
                       and any(w["x0"] < side - 1.5 and w["x1"] > side + 1.5 for side in (x0, x1)) for w in words)
            if nested or torn > 1 or not _table_keeps_text(detected, raw_rows, page):
                counts["dropped_tables"] += 1
                continue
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
        return table_blocks

    def _holds_image(self, page, table):
        x0, top, x1, bottom = table.bbox
        return self.options.pdf_mode == "images" and len(table.cells) > 1 and any(
            x0 <= (image["x0"] + image["x1"]) / 2 <= x1 and top <= (image["top"] + image["bottom"]) / 2 <= bottom
            for image in page.images)

    def _read_page(self, page, number, pdfium_document, counts, media_slots):
        chars = [c for c in page.chars if c.get("text", "")]
        for c in chars:
            if c["text"] == "\xad":  # a drawn hyphen; some fonts map it to the invisible one
                c["text"] = "-"
            elif c["text"] in _TEX_LIGATURES and _TEX_TEXT.search(c.get("fontname", "")):
                c["text"] = _TEX_LIGATURES[c["text"]]
            if _slanted(c):
                c["upright"] = False
        _settle_baselines(chars)
        _mark_scripts(chars)
        words = [w for w in page.extract_words(**WORD_GAP) if w.get("upright", True)]
        table_blocks = self._table_blocks(page, number, words, counts)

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

        taken = [table.bbox for table in table_blocks]

        def free(obj):
            """Text outside every table found so far; keeps non-text objects."""
            if obj.get("object_type", "char") != "char":
                return True
            x = (obj["x0"] + obj["x1"]) / 2
            y = (obj["top"] + obj["bottom"]) / 2
            return not any(box[0] <= x <= box[2] and box[1] <= y <= box[3] for box in taken)

        text_page = page.filter(free)
        rotated = _rotated_lines(text_page)
        sideways = [c for c in text_page.chars if not c.get("upright", True) and c.get("text", "")]
        if rotated is None and sideways:
            # A few sideways chars (margin labels) would be read as one reversed line.
            text_page = text_page.filter(lambda obj: obj.get("object_type") != "char" or obj.get("upright", True))
        words = [w for w in words if free(w)]
        inked = [c for c in chars if c["text"].strip()]
        rows: dict[int, list] = {}
        for c in inked:
            rows.setdefault(round(c["bottom"]), []).append(c.get("fontname", ""))
        bold_rows = {row for row, fonts in rows.items() if all(_BOLD.search(f) for f in fonts)}
        mono_rows = {row for row, fonts in rows.items() if all(_MONO.search(f) for f in fonts)}
        bold_page = 2 * sum(1 for c in inked if _BOLD.search(c.get("fontname", ""))) > len(inked)

        aligned: list[tuple[tuple, str]] = []
        if rotated is None:
            # Across the page first: column detection would cut such a table in two. Long
            # cells there are more likely the columns of the page.
            aligned = _aligned_tables(words, bold_rows, mono_rows, 3, 5)
            taken.extend(bbox for bbox, _text in aligned)
            words = [w for w in words if free(w)]

        page_left, page_top, page_right, page_bottom = page.bbox
        if self.options.pdf_columns == 1:
            regions = [(page_top, page_bottom, None)]
        elif self.options.pdf_columns == 2:
            regions = [(page_top, page_bottom, (page_left + page_right) / 2)]
        else:
            # A table across the gutter separates the columns above it from those below.
            blocks = [dict(zip(("x0", "top", "x1", "bottom"), box), text="") for box in taken]
            regions = _column_regions(words + blocks if words else [], page_left, page_right, page_top, page_bottom)
            counts["two_column_pages"] += any(gutter is not None for *_bounds, gutter in regions)
        groups: list[list] = []
        for region_top, region_bottom, gutter in regions:
            if gutter is None:
                sides = [(page_left, page_right)]
            elif self.options.pdf_columns == "auto":
                sides = (_split_columns(words, page_left, gutter, region_top, region_bottom)
                         + _split_columns(words, gutter, page_right, region_top, region_bottom))
            else:
                sides = [(page_left, gutter), (gutter, page_right)]
            for left, right in sides:
                def inside(obj, left=left, right=right, region_top=region_top, region_bottom=region_bottom):
                    x = (obj["x0"] + obj["x1"]) / 2
                    y = (obj["top"] + obj["bottom"]) / 2
                    return left <= x < right and region_top <= y < region_bottom

                if rotated is None:
                    narrow = _aligned_tables([w for w in words if inside(w)], bold_rows, mono_rows, 2, 6)
                    aligned.extend(narrow)
                    taken.extend(bbox for bbox, _text in narrow)
                lines = text_page.filter(
                    lambda obj: obj.get("object_type") != "char" or (inside(obj) and free(obj))
                ).extract_text_lines(layout=False, strip=False, **WORD_GAP)
                items: list[tuple[float, float, object]] = []
                for line in lines:
                    facts = _line_facts(line)
                    facts["bold"] = facts["bold"] and not bold_page
                    items.append((line["top"], line["x0"], facts))
                blocks = [(table.bbox, table) for table in table_blocks] + aligned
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
            return [[item for item in group if isinstance(item[2], _TableBlock)
                     or (isinstance(item[2], str) and item[2].startswith("HYBRIDPAGE"))] for group in groups]

        if rotated is None and sideways:
            counts["rotated_pages"] += 1
            groups.append([(page.height, 0.0, "\n\n".join(_sideways_lines(sideways, page.width, page.height)))])
        elif rotated is not None:
            counts["rotated_pages"] += 1
            groups = [[(0.0, 0.0, "\n".join(rotated))]] + without_text()
        try:
            annots = _light_annotations(page)
        except (KeyError, TypeError, ValueError):  # an annotation without /Rect
            annots = []
            counts["bad_annotations"] += 1
        extras = _annotation_markdown(annots, page) if annots else ""
        fallback = self._pdfium_text(pdfium_document, number - 1, groups)
        if fallback is not None:
            counts["fallback_pages"] += 1
            groups = [[(0.0, 0.0, fallback)]] + without_text()
        if extras:
            counts["annotated_pages"] += 1
            groups.append([(page.height, 0.0, extras)])
        token = None
        if self.options.pdf_mode == "pages":
            token = "HYBRIDPAGE" + uuid4().hex.upper()
            media_slots.append(PageMediaSlot(token, number))
        sizes = [float(c["size"]) for c in inked]
        # A size that sets a quarter of the page is text, not headings. Too little text
        # (a title page) cannot tell.
        common = Counter(round(size * 2) / 2 for size in sizes)
        body_size = (max([statistics.median(sizes)] + [size for size, n in common.items() if 4 * n >= len(sizes)])
                     if len(sizes) >= 400 else 0.0)
        return _PageRecord(number, float(page.height), body_size, groups, table_blocks, token), Counter(
            round(size, 1) for size in sizes)

    def _layout(self, source):
        from pdfplumber.utils.exceptions import MalformedPDFException, PdfminerException
        warnings: list[str] = []
        media_slots: list[PageMediaSlot] = []
        pages: list[_PageRecord] = []
        counts: Counter = Counter()
        sizes: Counter = Counter()
        import pypdfium2 as pdfium
        try:
            pdfium_document = pdfium.PdfDocument(str(source))
        except pdfium.PdfiumError:
            pdfium_document = None
        with pdfplumber.open(source) as document:
            for number, page in enumerate(document.pages, 1):
                if number > self.options.max_pdf_pages:
                    raise ValueError("PDF exceeds max_pdf_pages")
                slots = len(media_slots)
                try:
                    record, page_sizes = self._read_page(page, number, pdfium_document, counts, media_slots)
                    sizes.update(page_sizes)
                except (PdfminerException, MalformedPDFException, TypeError):
                    text = _pdfium_page_text(pdfium_document, number - 1) if pdfium_document is not None else None
                    if text is None or len(document.pages) == 1:
                        raise
                    counts["fallback_pages"] += 1
                    del media_slots[slots:]
                    record = _PageRecord(number, 0.0, 0.0, [[(0.0, 0.0, _literal(text.strip()))]], [], None)
                pages.append(record)
                page.close()

        total = sum(sizes.values())
        middle = accumulated = 0
        for middle in sorted(sizes):
            accumulated += sizes[middle]
            if 2 * accumulated >= total:
                break
        for page in pages:
            page.body_size = max(page.body_size, middle)
        running = _drop_running_lines(pages)
        contents = [[_blocks(group, page.body_size) for group in page.groups] for page in pages]
        levels = _heading_levels([item for columns in contents for column in columns for item in column
                                  if isinstance(item, _Heading)], middle)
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
        for page, columns in zip(pages, contents):
            rendered_columns = []
            for column in columns:
                blocks = []
                for item in column:
                    if isinstance(item, _TableBlock):
                        if item.suppressed:
                            continue
                        blocks.append(_render_table(item, self.options.metadata_mode))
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
        if counts["bad_annotations"]:
            warnings.append("Some PDF annotations are malformed and were skipped.")
        if running:
            warnings.append(
                f"Left out {running} page number(s) and repeated header/footer line(s); "
                "a repeated line is kept where it first appears."
            )
        if not sizes:
            warnings.append("No PDF text layer was extracted. Images are not OCR text.")
        if counts["two_column_pages"]:
            warnings.append(
                f"Detected multiple text columns on {counts['two_column_pages']} PDF page(s) from page "
                "geometry; review the reading order for irregular layouts."
            )
        markdown = _finish("\n\n".join(sections))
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
