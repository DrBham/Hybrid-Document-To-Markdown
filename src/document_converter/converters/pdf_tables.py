"""PDF tables: ruled grids, tables aligned by white space, and their Markdown."""
from __future__ import annotations

from bisect import bisect_left, bisect_right
from dataclasses import dataclass, field
from functools import cache
import html
import json
import re
import statistics

from ..core.serialization import fenced, metadata_section, table as pipe_table
from .pdf_text import _BULLETS, _LIST_MARKER, _join_lines
from .pdf_words import cell_texts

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


def _stitch_continued_tables(pages) -> int:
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


def _ruled_tables(page, words):
    """Tables from drawn lines, without the grids that only decorate or cut through text."""
    from pdfplumber.table import Table

    middles = sorted([((w["top"] + w["bottom"]) / 2, w["x0"], w["x1"]) for w in words])
    heights = [y for y, _x0, _x1 in middles]

    def visible(obj):
        # White boxes without an outline sit behind pasted text; nobody sees a grid there.
        if obj.get("stroke") or not obj.get("fill"):
            return True
        color = obj.get("non_stroking_color")
        color = tuple(color) if isinstance(color, (list, tuple)) else (color,)
        return color not in {(1,), (1, 1, 1), (0, 0, 0, 0)}

    drawn = page.filter(visible)
    drawn._objects = {kind: list(filter(visible, items)) if kind in ("rect", "curve") else items
                      for kind, items in page.objects.items()}
    found = []
    for table in drawn.find_tables():
        cells = []
        for row in table.rows:
            line = [cell for cell in row.cells if cell is not None]
            for cell in line:
                last = cells[-1] if cells else None
                # A word running across a cell edge shows that edge is not a border.
                if last and cell is not line[0] and last[1::2] == cell[1::2] and last[2] == cell[0] and any(
                    x0 < cell[0] - 1 and x1 > cell[0] + 1
                    for _y, x0, x1 in middles[bisect_right(heights, cell[1]):bisect_left(heights, cell[3])]
                ):
                    cells[-1] = (last[0], last[1], cell[2], cell[3])
                else:
                    cells.append(cell)
        found.append((Table(page, cells), _nested(cells)))
    strips = [table.cells for table, _nested in found if len(table.rows) == 1]
    for cells in _row_rule_grids(page, words, strips):
        x0, top, x1, bottom = Table(page, cells).bbox
        inside = [table for table, _nested in found
                  if table.bbox[0] < x1 and table.bbox[2] > x0 and table.bbox[1] < bottom and table.bbox[3] > top]
        if all(len(table.rows) == 1 for table in inside):  # nothing, or only the header strip
            found = [entry for entry in found if entry[0] not in inside] + [(Table(page, cells), False)]
    return found


def _nested(cells):
    """Whether cells lie inside other cells: they would repeat their text, so that grid is not a table."""
    rows: dict[tuple, list] = {}
    for x0, top, x1, bottom in cells:
        rows.setdefault((top, bottom), []).append((x0, x1))
    return any(
        (a != b or inner is not outer) and b[0] - 1 < a[0] and a[1] < b[1] + 1
        for (top, bottom), inner in rows.items() for (above, below), outer in rows.items()
        if above - 1 < top and bottom < below + 1 for a in inner for b in outer)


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

    spans = [[cell[:2] for cell in row["cells"]] for row in many]

    @cache
    def spanning(x0, x1):
        """Whether text from x0 to x1 lies over two cells of another row."""
        least = min(1, (x1 - x0) / 2)
        for row in spans:
            over = 0
            for start, end in row:
                if (end if end < x1 else x1) - (start if start > x0 else x0) > least:
                    over += 1
            if over > 1:
                return True
        return False

    narrow = [cell for row in many for cell in row["cells"] if not spanning(*cell[:2])]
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


def _table_blocks(page, number, words, counts, options):
    """The ruled tables of a page as blocks."""
    detected_tables = _ruled_tables(page, words)
    if sum(len(table.cells) for table, _nested in detected_tables) > options.max_cells:
        raise ValueError("PDF tables exceed max_cells on a page")
    table_blocks: list[_TableBlock] = []
    for detected, nested in detected_tables:
        x0, top, x1, bottom = detected.bbox
        if any(box[0] < x0 + 5 and box[2] > x1 - 5 and box[2] - box[0] > x1 - x0 + 10 for box, _text in _aligned_tables(
            [w for w in words if top < (w["top"] + w["bottom"]) / 2 < bottom], (), (), 3, 5
        )):
            continue  # rules around the inner columns only: read the whole table by alignment
        raw_rows = cell_texts(page.chars, detected.rows)
        if not any(sum(bool(value) for value in row) > 1 for row in raw_rows) and not (options.pdf_mode == "images" and _holds_image(page, detected)):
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


def _holds_image(page, table):
    x0, top, x1, bottom = table.bbox
    return len(table.cells) > 1 and any(
        x0 <= (image["x0"] + image["x1"]) / 2 <= x1 and top <= (image["top"] + image["bottom"]) / 2 <= bottom
        for image in page.images)
