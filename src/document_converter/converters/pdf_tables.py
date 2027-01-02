"""PDF tables: grids of drawn rules, tables that are set by alignment alone, and their Markdown.

``pdf_converter`` calls the ``find_*`` functions for each page, then ``join_continued_tables`` and ``render_table``
for the blocks that it keeps. Tables framed by horizontal rules alone are read by ``pdf_framed_tables``;
the terms used here are explained in ``pdf_table_parts``.
"""
from __future__ import annotations

from bisect import bisect_left, bisect_right
from dataclasses import dataclass, field
from functools import cache
import json
import re
import statistics
from typing import NamedTuple

from ..core.markdown_escaping import code_fence, metadata_section, pipe_table
from .pdf_framed_tables import build_framed_table, find_open_tables
from .pdf_regions import crosses_text_columns, is_text_in_columns
from .pdf_table_parts import (
    CAPTION_PATTERN, NUMBER_PATTERN, TableCell, boxes_overlap, count_aligned_spans, count_words_inside,
    group_rules_by_height, group_words_into_rows, is_amount, is_value, join_currency_signs, join_words, measure_span,
    merge_spans, render_html_table, render_pipe_table, split_at_gaps, starts_new_cell, words_between,
    words_inside,
)
from .pdf_text import BULLET_CHARACTERS, LIST_MARKER_PATTERN, join_lines
from .pdf_words import cell_texts

_MAX_SECTION_GAP = 3  # letter heights between two rows of a table with names of sections


@dataclass
class TableBlock:
    """A table on a page; one that goes on over several pages ends up in the block of its first page."""
    page: int
    page_height: float
    bbox: tuple[float, float, float, float]
    columns: tuple[float, ...]  # x of the vertical edges
    rows: list[list[TableCell]]
    geometry: dict
    repair_count: int = 0
    suppressed: bool = False  # its rows were moved to the table that it continues
    merged_into: TableBlock | None = None
    segments: list[dict] = field(default_factory=list)  # the geometry of each page
    header_row_count: int = 1
    text: str = ""  # finished Markdown of a table whose rows are not drawn
    # The numbers of the table and of its first and last row in a tagged PDF; they are the same on the next page.
    part: int = 0
    first_row: int = 0
    last_row: int = 0

    def root(self) -> TableBlock:
        """The first part of a table that continues over several pages."""
        return self.merged_into.root() if self.merged_into is not None else self


def _repair_cell_text(value: str, is_full_line=None) -> tuple[str, int]:
    """Rejoin the tokens that a line break splits inside a table cell; returns the text and the number of repairs.

    Stacked values ("73.2", "76.4") and sentences or labels that end a line are
    separate lines, not halves of one token, so they are never glued together.
    ``is_full_line`` says for each line whether it reaches the side of the cell: digits are only broken there,
    or in code.
    """
    lines = value.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    if len(lines) < 2:
        return value, 0
    repaired = lines[0]
    repair_count = 0
    for index, next_line in enumerate(lines[1:]):
        left, right = repaired.rstrip(), next_line.lstrip()
        if not left or not right:
            repaired += "\n" + next_line
            continue
        left_token, right_token = left.split()[-1], right.split()[0]
        left_char, right_char = left[-1], right[0]
        has_number = NUMBER_PATTERN.fullmatch(left_token) or NUMBER_PATTERN.fullmatch(right_token)
        is_code = len(left_token) > 5 and re.search(r"[._:@=/{\"]", left_token[:-1])
        splits_digits = (
            left_char.isdigit() and right_char.isdigit() and not NUMBER_PATTERN.fullmatch(left_token)
            and (not is_full_line or is_full_line[index] or is_code)
        )
        splits_at_punctuation = (
            left_char in "_@={[("
            or (left_char in ".:" and is_code and (right_char.islower() or right_char.isdigit()))
            # A minus at the end, but not that of a price such as "Rp 5.000,-".
            or (left_char in "-/" and len(left_token) > 1 and left_token[-2:] not in {",-", ".-"})
            or right_char in ",;)]}"
            or (right_char in "._:@=" and not has_number)
        )
        if splits_digits or splits_at_punctuation:
            repaired = left + right
            repair_count += 1
        else:
            repaired += "\n" + next_line
    return repaired, repair_count


def _find_lines_in_cell(cell, words):
    """The lines of the words whose centre lies in a cell."""
    x0, top, x1, bottom = cell
    return group_words_into_rows([word for word in words if x0 <= (word["x0"] + word["x1"]) / 2 < x1
                                  and top <= (word["top"] + word["bottom"]) / 2 < bottom])


def _order_words_by_line(value, lines):
    """The text of a cell in the word order of ``lines``, if they hold the same text.

    Words of several sizes on one line have different tops, which puts them on lines of their own in ``value``.
    """
    if len(lines) > value.count("\n"):
        return value
    line_letters = sorted(char for line in lines for word in line for char in word["text"])
    if line_letters != sorted("".join(value.split())):
        return value
    return "\n".join(" ".join(word["text"] for word in line) for line in lines)


def _measure_free_widths(value, cell, lines):
    """The lines of a cell as (words, width left free behind them); empty when they are not the lines of its text."""
    if len(lines) != value.count("\n") + 1:
        return []
    x0, _top, x1, _bottom = cell
    left, right = min(line[0]["x0"] for line in lines), max(line[-1]["x1"] for line in lines)
    height = statistics.median(word["bottom"] - word["top"] for line in lines for word in line)
    usable_width = x1 - x0 - 2 * max(0, min(left - x0, x1 - right, 0.8 * height))
    return [(line, usable_width - line[-1]["x1"] + line[0]["x0"]) for line in lines]


def _join_wrapped_lines(value, lines):
    """The text of a cell with the lines joined that only end because the next word did not fit.

    ``lines`` are those of _measure_free_widths().
    """
    texts = value.split("\n")
    joined = texts[0]
    for (line, free_width), (next_line, _free_width), text in zip(lines, lines[1:], texts[1:]):
        next_word = next_line[0]
        needed_width = 0.2 * (next_word["bottom"] - next_word["top"]) + next_word["x1"] - next_word["x0"]
        are_numbers = NUMBER_PATTERN.fullmatch(line[-1]["text"]) and NUMBER_PATTERN.fullmatch(next_word["text"])
        starts_list_item = next_word["text"] in BULLET_CHARACTERS or LIST_MARKER_PATTERN.match(text + " ")
        if needed_width < free_width or are_numbers or starts_list_item:
            joined += "\n" + text
        else:
            joined = join_lines(joined, text)
    return joined


def _have_same_columns(first: TableBlock, second: TableBlock) -> bool:
    return len(first.columns) == len(second.columns) and all(
        abs(left - right) <= 3.0
        for left, right in zip(first.columns, second.columns)
    )


def _normalize_row_text(row: list[TableCell]) -> tuple[str, ...]:
    return tuple(" ".join(cell.text.split()).casefold() for cell in row)


def _repeats_header(first: TableBlock, second: TableBlock) -> bool:
    """Whether the second table starts with the header of the first: it is a table of its own."""
    if not first.root().rows or not second.rows:
        return False
    header = _normalize_row_text(first.root().rows[0])
    return any(header) and header == _normalize_row_text(second.rows[0])


def _is_continuation_row(previous: list[TableCell], current: list[TableCell]) -> bool:
    """Whether a row at the head of a page goes on with the last row of the page before.

    Then its label is missing, or a text of the last row ends with a sign that wants more.
    """
    if len(previous) != len(current):
        return False
    previous_texts = [cell.text.strip() for cell in previous]
    current_texts = [cell.text.strip() for cell in current]
    if current_texts and not current_texts[0] and any(current_texts[1:]):
        return True
    return any(
        left and right and left.endswith(("/", "-", "_", ":", ","))
        for left, right in zip(previous_texts, current_texts)
    ) and not all(current_texts)


def _join_fragments(left: str, right: str) -> str:
    """The text of a cell that a page break cut in two."""
    left, right = left.rstrip(), right.lstrip()
    if not left:
        return right
    if not right:
        return left
    repaired, repair_count = _repair_cell_text(left + "\n" + right)
    return repaired if repair_count else left + " " + right


def _merge_table(root: TableBlock, continuation: TableBlock) -> None:
    """Move the rows of a table to the one that it continues."""
    is_cut_row = False
    if continuation.part and continuation.part == root.part:
        if _repeats_header(root, continuation):
            del continuation.rows[0]
        is_cut_row = continuation.first_row == root.last_row
        root.last_row = continuation.last_row
    if root.rows and continuation.rows and (
            is_cut_row or _is_continuation_row(root.rows[-1], continuation.rows[0])):
        for upper_cell, lower_cell in zip(root.rows[-1], continuation.rows.pop(0)):
            upper_cell.text = _join_fragments(upper_cell.text, lower_cell.text)
    root.rows.extend(continuation.rows)
    root.segments.append(continuation.geometry)
    root.repair_count += continuation.repair_count
    continuation.suppressed = True
    continuation.merged_into = root


def join_continued_tables(pages) -> int:
    """Join each table at the foot of a page with the one at the head of the next page; returns how many were joined."""
    joined_count = 0
    for previous_page, current_page in zip(pages, pages[1:]):
        if not previous_page.tables or not current_page.tables:
            continue
        previous = previous_page.tables[-1]
        current = current_page.tables[0]
        ends_at_foot = previous.bbox[3] >= previous.page_height * 0.80
        starts_at_head = current.bbox[1] <= current.page_height * 0.20
        is_same_part = previous.part and previous.root().part == current.part
        if is_same_part or (ends_at_foot and starts_at_head and _have_same_columns(previous, current)
                            and not _repeats_header(previous, current)):
            _merge_table(previous.root(), current)
            joined_count += 1
    return joined_count


def render_table(table: TableBlock, metadata_mode: str) -> str:
    """The Markdown of a table; as HTML when cells span others or hold pictures, or when its geometry is wanted."""
    if table.text:
        return table.text
    if metadata_mode != "embedded" and not any(cell.colspan > 1 or cell.rowspan > 1 or cell.media_tokens
                                               for row in table.rows for cell in row):
        return render_pipe_table([[cell.text for cell in row] for row in table.rows])
    content = [render_html_table(table.rows, table.header_row_count)]
    if metadata_mode == "embedded":
        geometry = table.geometry if len(table.segments) == 1 else {
            "pages": [segment["page"] for segment in table.segments],
            "segments": table.segments,
        }
        content.append(metadata_section(
            "Table source geometry",
            code_fence(json.dumps(geometry, ensure_ascii=False), "json"),
            "pdf-table-geometry",
        ))
    return "\n".join(content)


def _without_white_boxes(page, min_height=0):
    """The page without the boxes of at least ``min_height`` points that nobody can see.

    White boxes without an outline sit behind pasted text; nobody sees a grid there.
    """
    def is_visible(drawing):
        if drawing["bottom"] - drawing["top"] < min_height:
            return True
        if drawing.get("stroke") or not drawing.get("fill"):
            return True
        color = drawing.get("non_stroking_color")
        color = tuple(color) if isinstance(color, (list, tuple)) else (color,)
        return color not in {(1,), (1, 1, 1), (0, 0, 0, 0)}

    visible_page = page.filter(is_visible)
    # Set here so that pdfplumber does not filter every character of the page too.
    visible_page._objects = {kind: list(filter(is_visible, drawings)) if kind in ("rect", "curve") else drawings
                             for kind, drawings in page.objects.items()}
    return visible_page


def _find_ruled_grids(page, drawn, words):
    """Tables from drawn lines, without the grids that only decorate or cut through text.

    Returns (pdfplumber table, whether some of its cells lie inside others). ``drawn`` is the page without white boxes.
    """
    from pdfplumber.table import Table

    word_spans = sorted([((word["top"] + word["bottom"]) / 2, word["x0"], word["x1"]) for word in words])
    word_middles = [y for y, _x0, _x1 in word_spans]
    grids = []
    for table in drawn.find_tables():
        cells = _join_cells_cut_through_words(table.rows, word_middles, word_spans)
        cells = _merge_double_borders(cells, words)
        if _has_nested_cells(cells):
            cells = _split_enclosing_cells(cells, words)
        grids.append((Table(page, cells), _has_nested_cells(cells)))
    header_strips = [table.cells for table, _is_nested in grids if len(table.rows) == 1]
    for cells in _find_row_rule_grids(page, words, header_strips):
        row_rule_grid = Table(page, cells)
        box = row_rule_grid.bbox
        covered = [table for table, _is_nested in grids if boxes_overlap(table.bbox, box)]
        if all(len(table.rows) == 1 for table in covered):  # nothing, or only the header strip
            grids = [entry for entry in grids if entry[0] not in covered] + [(row_rule_grid, False)]
    return grids


def _join_cells_cut_through_words(rows, word_middles, word_spans):
    """The cells of these rows, joined where a word runs across the edge between two: that edge is not a border.

    ``word_spans`` are (middle height, left, right) of the words, sorted; ``word_middles`` are their first values.
    """
    cells = []
    for row in rows:
        row_cells = [cell for cell in row.cells if cell is not None]
        for index, cell in enumerate(row_cells):
            x0, top, x1, bottom = cell
            left_cell = cells[-1] if index else None
            is_adjacent = left_cell and left_cell[1::2] == (top, bottom) and left_cell[2] == x0
            if is_adjacent and any(
                word_x0 < x0 - 1 and word_x1 > x0 + 1
                for _y, word_x0, word_x1 in word_spans[
                    bisect_right(word_middles, top):bisect_left(word_middles, bottom)]
            ):
                cells[-1] = (left_cell[0], left_cell[1], x1, bottom)
            else:
                cells.append(cell)
    return cells


def _snap_positions(values, max_gap, max_shading_gap=0, text_positions=()):
    """{position: the border that it belongs to}, where positions up to ``max_gap`` apart are one border.

    The edge of a shading stands a little further from the border: up to ``max_shading_gap``, without text
    between the two.
    """
    border_by_position, border, previous = {}, None, 0
    for value in sorted(values):
        is_same_border = border is not None and (
            value - border <= max_gap
            or value - previous < 7 and value - border < max_shading_gap
            and not any(previous < x < value for x in text_positions))
        if not is_same_border:
            border = value
        border_by_position[value] = border
        previous = value
    return border_by_position


def _merge_double_borders(cells, words):
    """The cells without the slivers in a double border, and between a border and the shading behind the text."""
    top, bottom = min((cell[1] for cell in cells), default=0), max((cell[3] for cell in cells), default=0)
    text_positions = [(word["x0"] + word["x1"]) / 2 for word in words if top < word["bottom"] and word["top"] < bottom]
    border_by_x = _snap_positions({x for cell in cells for x in (cell[0], cell[2])}, 6, 15, text_positions)
    border_by_y = _snap_positions({y for cell in cells for y in (cell[1], cell[3])}, 3)
    merged = [(border_by_x[x0], border_by_y[top], border_by_x[x1], border_by_y[bottom])
              for x0, top, x1, bottom in cells]
    merged = [cell for cell in dict.fromkeys(merged) if cell[0] < cell[2] and cell[1] < cell[3]]
    return merged if 0 < len(merged) < len(cells) else cells


def _has_nested_cells(cells):
    """Whether cells lie inside other cells: they would repeat their text, so that grid is not a table."""
    spans_by_row: dict[tuple, list] = {}
    for x0, top, x1, bottom in cells:
        spans_by_row.setdefault((top, bottom), []).append((x0, x1))
    return any(
        (inner != outer or inner_spans is not outer_spans) and outer[0] - 1 < inner[0] and inner[1] < outer[1] + 1
        for (inner_top, inner_bottom), inner_spans in spans_by_row.items()
        for (outer_top, outer_bottom), outer_spans in spans_by_row.items()
        if outer_top - 1 < inner_top and inner_bottom < outer_bottom + 1
        for inner in inner_spans for outer in outer_spans)


def _split_enclosing_cells(cells, words):
    """The grid with the few cells cut up that reach around others: the rest of a row whose total alone is boxed."""
    if len(cells) > 1000:
        return cells
    word_centres = sorted([((word["top"] + word["bottom"]) / 2, (word["x0"] + word["x1"]) / 2) for word in words])
    filled_count = sum(
        any(x0 < x < x1 for _y, x in word_centres[
            bisect_right(word_centres, (top, 1e6)):bisect_left(word_centres, (bottom,))])
        for x0, top, x1, bottom in cells)
    if 2 * filled_count < len(cells):
        return cells  # a drawing
    split_cells = []
    for cell in cells:
        x0, top, x1, bottom = cell
        enclosed = [other for other in cells if other is not cell and x0 - 1 < other[0] and other[2] < x1 + 1
                    and top - 1 < other[1] and other[3] < bottom + 1]
        if not enclosed:
            split_cells.append(cell)
            continue
        if len(enclosed) > 12 or 10 * (len(cells) - len(enclosed)) < 9 * len(cells):
            return cells
        parts = _cut_cell_around(cell, enclosed, words)
        if parts is None:
            return cells
        split_cells += parts
    return split_cells


def _cut_cell_around(cell, enclosed, words):
    """The parts of a cell around the cells inside it, or None when text runs through the cuts."""
    x0, top, x1, bottom = cell
    cell_words = [word for word in words if word["x0"] < x1 and x0 < word["x1"]
                  and word["top"] < bottom and top < word["bottom"]]
    levels = sorted({top, bottom, *(y for other in enclosed for y in other[1::2])})
    parts = []
    for upper, lower in zip(levels, levels[1:]):
        beside = [other for other in enclosed if other[1] < lower - 1 and upper + 1 < other[3]]
        edges = sorted({x0, x1, *(x for other in beside for x in other[::2])})
        parts += [(left, upper, right, lower) for left, right in zip(edges, edges[1:])
                  if right - left > 1 and lower - upper > 1
                  and not any(other[0] < (left + right) / 2 < other[2] for other in beside)]
        if any(word["x0"] < x - 1 and word["x1"] > x + 1 and upper < (word["top"] + word["bottom"]) / 2 < lower
               for x in edges for word in cell_words):
            return None
        if lower < bottom and any(word["top"] < lower - 2 and word["bottom"] > lower + 2
                                  and x0 < (word["x0"] + word["x1"]) / 2 < x1 for word in cell_words):
            return None
    return parts


def _find_row_rule_grids(page, words, header_strips):
    """Yield the cells of each table whose rows are parted by horizontal rules alone, the usual invoice layout.

    ``header_strips`` are the cells of grids with a single row.
    """
    stacks: list[list] = []  # rules below each other with the same ends
    for y, spans in group_rules_by_height(page, 3):
        spans = merge_spans(spans, 2)
        if len(spans) != 1:
            continue
        left, right = spans[0]
        if stacks and abs(stacks[-1][-1][1] - left) < 4 and abs(stacks[-1][-1][2] - right) < 4:
            stacks[-1].append((y, left, right))
        else:
            stacks.append([(y, left, right)])
    for stack in stacks:
        cells = _build_row_rule_grid(stack, words, header_strips)
        if cells:
            yield cells


def _build_row_rule_grid(rules, words, header_strips):
    """The cells of a table with one row between every two of these rules, or None when the text does not look like one.

    The columns are those of a boxed header row, else the white gaps through every row.
    """
    rows = []  # (top, bottom, words)
    for (top, x0, x1), (bottom, *_rest) in zip(rules, rules[1:]):
        row_words = words_inside(words, (x0, top, x1, bottom))
        if row_words:
            rows.append((top, bottom, row_words))
        elif len(rows) > 1:
            break
        else:
            rows = []
    if len(rows) < 3:
        return None
    table_words = [word for *_edges, row_words in rows for word in row_words]
    height = statistics.median(word["bottom"] - word["top"] for word in table_words)
    columns = merge_spans([(word["x0"], word["x1"]) for word in table_words], 0.6 * height)
    for strip in header_strips:
        is_first_row = abs(strip[0][1] - rows[0][0]) < 4
        if is_first_row and len(strip) > len(columns) and not any(
            word["x0"] < cell[0] - 1 and word["x1"] > cell[0] + 1 for cell in strip for word in table_words
        ):
            columns = [(cell[0], cell[2]) for cell in strip]
    words_by_cell = [[[word for word in row_words if left < (word["x0"] + word["x1"]) / 2 < right]
                      for left, right in columns]
                     for *_edges, row_words in rows]
    for row in words_by_cell:
        bottoms_by_cell = [[word["bottom"] for word in cell] for cell in row if cell]
        # Two columns with several lines each are several rows between two rules.
        if sum(max(bottoms) - min(bottoms) > 0.5 * height for bottoms in bottoms_by_cell) > 1:
            return None
    filled_count = sum(bool(cell) for row in words_by_cell for cell in row)
    if len(columns) < 3 or filled_count < 0.6 * len(rows) * len(columns):
        return None
    _y, table_left, table_right = rules[0]
    middles = [(left[1] + right[0]) / 2 for left, right in zip(columns, columns[1:])]
    edges = [table_left, *middles, table_right]
    return [(x0, top, x1, bottom) for top, bottom, _words in rows for x0, x1 in zip(edges, edges[1:])]


# A text of a signature block: words, or the dotted line for a name.
_SIGNATURE_TEXT_PATTERN = re.compile(r"[^\W\d_]{3}|^\(?[.\u2026_\s]{6,}\)?$")


class _RowCell(NamedTuple):
    """A cell of a row of words that no rules surround."""
    x0: float
    x1: float
    text: str
    word_count: int
    last_word_x0: float


def _group_words_by_bottom(words):
    """The words in rows whose bottom edges lie at most 2 points apart; inside a row they are not sorted by place."""
    rows: list[list] = []
    for word in sorted(words, key=lambda word: word["bottom"]):
        if rows and word["bottom"] - rows[-1][0]["bottom"] <= 2:
            rows[-1].append(word)
        else:
            rows.append([word])
    return rows


def _split_into_cells(row):
    """Split one text row into cells at gaps wider than a letter height."""
    row = sorted(row, key=lambda word: word["x0"])
    height = statistics.median(word["bottom"] - word["top"] for word in row)
    starts_with_marker = row[0]["text"] in BULLET_CHARACTERS or LIST_MARKER_PATTERN.match(row[0]["text"] + " ")
    cells = [[row[0]]]
    for word in row[1:]:
        is_after_marker = starts_with_marker and len(cells) == len(cells[0]) == 1
        # Dots that lead to the next cell are not cells.
        if (starts_new_cell(cells[-1][-1], word, 1, height) and not is_after_marker and word["text"] != "."
                and not all(other["text"] == "." for other in cells[-1])):
            cells.append([word])
        else:
            cells[-1].append(word)
    return [_RowCell(*measure_span(cell), join_words(cell, cell is not cells[-1]), len(cell), cell[-1]["x0"])
            for cell in cells]


def find_aligned_tables(words, bold_rows, mono_rows, min_columns, max_words, is_refused=lambda box: False):
    """Find tables set only by alignment, as (bbox, Markdown), without those whose box ``is_refused``.

    Rows that split at wide gaps into cells form a table when the cells of at least
    three rows (two for four or more columns) line up into shared columns. ``bold_rows`` and ``mono_rows``
    are the rounded bottom edges of lines in bold and in fixed-width type; ``max_words`` is the usual limit for a cell.
    """
    words = join_currency_signs(words)
    runs = _find_runs_of_rows(words, bold_rows, mono_rows)
    found = []
    while runs:
        run = runs.pop(0)
        table = _build_aligned_table(run, min_columns, max_words)
        if table is None or is_refused(table[0]):
            runs = _find_stretches_with_cells(run, min_columns) + runs
            continue
        box, text, word_count = table
        # The text under the table leaves the page: it must all be in the table.
        if word_count == count_words_inside(words, box):
            found.append((box, text))
    return found


def find_tables_with_sections(words):
    """Tables of numbers with names of sections between their rows, such as "Europe:", as (bbox, Markdown, columns).

    The space around such a name, or a raised note sign, would cut the table into pieces.
    """
    words = join_currency_signs(words)
    lines = _group_words_by_bottom(words)
    note_signs = []
    for index in range(len(lines) - 1, 0, -1):
        mark, line = lines[index - 1], lines[index]
        height = mark[0]["bottom"] - mark[0]["top"]
        if len(mark) == 1 and mark[0]["bottom"] - min(word["top"] for word in line) > 0.4 * height:
            lines[index - 1:index + 1] = [sorted(mark + line, key=lambda word: word["x0"])]
            note_signs.append(mark[0])
    rows = []
    for row in lines:
        height = statistics.median(word["bottom"] - word["top"] for word in row)
        rows.append({"top": min(word["top"] for word in row), "bottom": max(word["bottom"] for word in row),
                     "height": height, "cells": _split_into_cells(row)})
    found = []
    first = 0
    while first < len(rows):
        last, section_count, value_x0 = _measure_sections(rows, first)
        has_note_sign = any(rows[first]["top"] <= sign["top"] < rows[last]["bottom"] for sign in note_signs)
        if (section_count or has_note_sign) and last - first - section_count > 1:
            start = _find_header_rows(rows, first, value_x0)
            table = _build_aligned_table(rows[start:last + 1], 3, 12)
            if table and table[2] == count_words_inside(words, table[0]):
                found.append((table[0], table[1], table[1].partition("\n")[0].count(" | ") + 1))
        first = last + 1
    return found


def _holds_numbers(row):
    """Whether a row is a name and two or more numbers."""
    cells = row["cells"]
    return len(cells) > 2 and not is_value(cells[0].text) and is_amount(cells[-1].text) and all(
        is_amount(cell.text) or cell.text.casefold() in {"n/a", "na", "n.a.", "nm"} for cell in cells[1:])


def _measure_sections(rows, first):
    """The last row of the numbers that start in row ``first``, how many names stand between, and where numbers start."""
    if not _holds_numbers(rows[first]):
        return first, 0, 0
    last, section_count, value_x0 = first, 0, rows[first]["cells"][1].x0
    for index in range(first + 1, len(rows)):
        row, above = rows[index], rows[index - 1]
        if row["top"] - above["bottom"] > _MAX_SECTION_GAP * row["height"]:
            break
        if _holds_numbers(row):
            section_count += index - last - 1
            last, value_x0 = index, min(value_x0, row["cells"][1].x0)
        elif index - last > 2 or not _is_section_name(row, value_x0):
            break
    return last, section_count, value_x0


def _is_section_name(row, value_x0):
    name = row["cells"][0]
    return (len(row["cells"]) == 1 and name.x1 < value_x0 and not is_value(name.text)
            and not CAPTION_PATTERN.match(name.text + " "))


def _find_header_rows(rows, first, value_x0):
    """The index of the first row of the headings above the numbers that start in row ``first``."""
    start = first
    for index in range(first - 1, max(first - 7, -1), -1):
        row = rows[index]
        if rows[index + 1]["top"] - row["bottom"] > _MAX_SECTION_GAP * row["height"]:
            break
        has_all_headings = len(row["cells"]) == len(rows[first]["cells"])
        if has_all_headings or len(row["cells"]) > 1 and all(
                cell.x0 > value_x0 - 4 * row["height"] for cell in row["cells"]):
            start = index
        elif start < first or not _is_section_name(row, value_x0):
            break
    return start


def _find_runs_of_rows(words, bold_rows, mono_rows):
    """The rows of words in runs that can each hold one table.

    A row is a dict with its top, bottom, height and cells.
    """
    runs: list[list] = [[]]
    for row in _group_words_by_bottom(words):
        top, bottom = min(word["top"] for word in row), max(word["bottom"] for word in row)
        height = statistics.median(word["bottom"] - word["top"] for word in row)
        cells = _split_into_cells(row)
        is_single = len(cells) == 1
        has_value_after_label = any(cell.text[0] == ":" for cell in cells)
        labelled_rows = [above["cells"] for above in runs[-1][-20:]
                         if any(cell.text[0] == ":" for cell in above["cells"][1:])]
        if len(labelled_rows) > 1 and not has_value_after_label and (
                not is_single or cells[0].x0 < labelled_rows[0][1].x0 - 3):
            runs.append([])  # "Label : value" lines end before a row or a line of another kind
        if is_single and all(len(above["cells"]) == 1 for above in runs[-1][-2:]):
            runs.append([])  # three lines in a row without cells are a paragraph
        if runs[-1]:
            above = runs[-1][-1]
            if top - above["bottom"] > 2 * height or height > 1.3 * above["height"]:
                runs.append([])
        is_heading_or_prose = is_single and (cells[0].word_count > 12 or round(bottom) in bold_rows)
        if round(bottom) in mono_rows or is_heading_or_prose:
            runs.append([])
        elif runs[-1] or not is_single:
            runs[-1].append({"top": top, "bottom": bottom, "height": height, "cells": cells})
    return runs


def _find_stretches_with_cells(run, min_columns):
    """The stretches of a run where hardly a row has too few cells: text above or below hides the table between."""
    stretches: list[list] = [[]]
    short_row_count = 0  # rows with too few cells, one after the other
    for row in run:
        short_row_count = 0 if len(row["cells"]) >= min_columns else short_row_count + 1
        if not short_row_count or stretches[-1] and short_row_count < 3:
            stretches[-1].append(row)
        elif stretches[-1]:
            stretches.append([])
    for stretch in stretches:
        while stretch and len(stretch[-1]["cells"]) < min_columns:
            stretch.pop()
    return [stretch for stretch in stretches if 2 < len(stretch) < len(run)]


def find_name_value_lists(words, bold_rows, mono_rows):
    """Five and more rows of short names and values far apart: the columns of the page would be cut between the two."""
    found = []
    for box, text in find_aligned_tables(words, bold_rows, mono_rows, 2, 4):
        lines = group_words_into_rows(words_inside(words, box))
        pieces_by_line = [split_at_gaps(line) for line in lines]
        gaps = [right[0]["x0"] - left[-1]["x1"] for pieces in pieces_by_line for left, right in zip(pieces, pieces[1:])]
        height = statistics.median(word["bottom"] - word["top"] for line in lines for word in line)
        if (text.count("\n") > 5 and gaps and statistics.median(gaps) > 2.5 * height
                and not is_text_in_columns(words, box) and not crosses_text_columns(words, box, needs_prose=False)):
            found.append((box, text))
    return found


def find_two_column_lines(words, mono_rows):
    """Two or more rows of two short texts far apart, such as the names below a contract, as (bbox, Markdown)."""
    found = []
    for run in _find_runs_of_pairs(words, mono_rows):
        while run and not run[-1]["cells"][1]:
            run.pop()  # a note below the block
        if sum(all(row["cells"]) for row in run) < 2:
            continue
        cells = [cell for row in run for cell in row["cells"] if cell]
        box = (min(cell.x0 for cell in cells) - 1, run[0]["top"] - 0.5,
               max(cell.x1 for cell in cells) + 1, run[-1]["bottom"] + 0.5)
        if sum(cell.word_count for cell in cells) == count_words_inside(words, box):
            texts = [[cell.text if cell else "" for cell in row["cells"]] for row in run]
            found.append((box, pipe_table(texts).rstrip("\n")))
    return found


def _find_runs_of_pairs(words, mono_rows):
    """Runs of rows with two texts, and the rows of one text that go on with them.

    A row is a dict with its top, bottom and two cells, one of which can be None.
    """
    runs: list[list] = [[]]
    for row in _group_words_by_bottom(words):
        top, bottom = min(word["top"] for word in row), max(word["bottom"] for word in row)
        height, cells, run = bottom - top, _split_into_cells(row), runs[-1]
        letter_heights = [word["bottom"] - word["top"] for word in row]
        is_pair = (len(cells) == 2 and round(bottom) not in mono_rows and cells[1].x0 - cells[0].x1 > 3 * height
                   and max(letter_heights) < 1.4 * min(letter_heights)  # a title beside small print is no pair
                   and all(cell.word_count <= 8 and _SIGNATURE_TEXT_PATTERN.search(cell.text) for cell in cells))
        is_near = run and top - run[-1]["bottom"] < 9 * height
        if is_pair:
            if not (is_near and _find_pair_column(cells[0], run) == 0 and _find_pair_column(cells[1], run) == 1):
                runs.append([])
            runs[-1].append({"top": top, "bottom": bottom, "cells": cells})
            continue
        column = _find_pair_column(cells[0], run) if is_near and len(cells) == 1 else None
        if column == 1 or column == 0 and top - run[-1]["bottom"] < height:
            run.append({"top": top, "bottom": bottom, "cells": [None, cells[0]] if column else [cells[0], None]})
        else:
            runs.append([])
    return runs


def _find_pair_column(cell, run):
    """Which of two columns, 0 or 1, has a text that shares an edge or the centre with this one, or None."""
    for column in (0, 1):
        for row in run[-20:]:
            other = row["cells"][column]
            if other and min(abs(cell.x0 - other.x0), abs(cell.x1 - other.x1),
                             abs(cell.x0 + cell.x1 - other.x0 - other.x1) / 2) < 3:
                return column
    return None


def _build_aligned_table(run, min_columns, max_words):
    """(bbox, Markdown, number of words) of a run of rows whose cells line up in columns, or None when they do not."""
    aligned = _find_aligned_columns(run, min_columns, max_words)
    if aligned is None:
        return None
    columns, cells_by_column = aligned
    while run and len(run[0]["cells"]) == 1:
        run = run[1:]
    while len(run[-1]["cells"]) == 1 and _is_line_below_table(run[-1], columns, cells_by_column):
        run = run[:-1]
    grid = _fill_aligned_grid(run, columns)
    if grid is None:
        return None
    cells = [cell for row in run for cell in row["cells"]]
    box = (min(cell.x0 for cell in cells) - 1, run[0]["top"] - 0.5,
           max(cell.x1 for cell in cells) + 1, run[-1]["bottom"] + 0.5)
    return box, render_pipe_table(grid), sum(cell.word_count for cell in cells)


def _find_aligned_columns(run, min_columns, max_words):
    """The columns of a run as [left, right] and the cells in each of them, or None when the run is no table."""
    rows = [row for row in run if len(row["cells"]) > 1]
    if len(rows) < 2:
        return None
    narrow_cells = _find_narrow_cells(rows)
    if len(narrow_cells) < 0.75 * sum(len(row["cells"]) for row in rows):
        return None
    columns: list[list[float]] = []
    for cell in sorted(narrow_cells):
        if columns and cell.x0 < columns[-1][1] - 1:
            columns[-1][1] = max(columns[-1][1], cell.x1)
        else:
            columns.append([cell.x0, cell.x1])
    if len(columns) < min_columns or len(rows) < (2 if len(columns) >= 4 else 3):
        return None
    if len(rows) == 2 and len(rows[0]["cells"]) != len(rows[1]["cells"]):
        return None
    cells_by_column = [[cell for cell in narrow_cells if _overlaps_column(cell.x0, cell.x1, column)]
                       for column in columns]
    if not all(cells_by_column) or len(narrow_cells) < 0.35 * len(rows) * len(columns):
        return None
    if sum(len(cells) > 1 for cells in cells_by_column) < min_columns:
        return None
    if _is_prose_in_columns(columns, cells_by_column, max_words, rows[0]["height"]):
        return None
    # Chance gaps in prose do not share a left edge, right edge or centre.
    aligned_count = sum(count_aligned_spans([(cell.x0, cell.x1) for cell in cells]) for cells in cells_by_column)
    if aligned_count < 0.7 * len(narrow_cells):
        return None
    return columns, cells_by_column


def _find_narrow_cells(rows):
    """The cells of these rows that do not lie over two cells of another row."""
    spans_by_row = [[(cell.x0, cell.x1) for cell in row["cells"]] for row in rows]

    @cache
    def covers_two_cells(x0, x1):
        """Whether text from x0 to x1 lies over two cells of any row."""
        min_overlap = min(1, (x1 - x0) / 2)
        for spans in spans_by_row:
            covered_count = 0
            for start, end in spans:
                if (end if end < x1 else x1) - (start if start > x0 else x0) > min_overlap:
                    covered_count += 1
            if covered_count > 1:
                return True
        return False

    return [cell for row in rows for cell in row["cells"] if not covers_two_cells(cell.x0, cell.x1)]


def _is_prose_in_columns(columns, cells_by_column, max_words, height):
    """Whether these columns hold running text instead of values and labels."""
    median_word_counts = [statistics.median(cell.word_count for cell in cells) for cells in cells_by_column]
    if min(median_word_counts) > 2:
        return True
    for (_left, right), cells, word_count in zip(columns, cells_by_column, median_word_counts):
        # Long cells that fill their column are lines of prose; ragged ones are labels.
        full_count = sum(cell.x1 > right - 2 * height for cell in cells)
        if word_count > max_words and (word_count > 12 or 2 * full_count >= len(cells)):
            return True
    return False


def _overlaps_column(x0, x1, column):
    """Whether text from x0 to x1 stands in a column, at least with half of its width or a point."""
    left, right = column
    return min(x1, right) - max(x0, left) > min(1, (x1 - x0) / 2)


def _find_column(x0, x1, columns):
    """The index of the first column that text from x0 to x1 stands in, or None."""
    return next((index for index, column in enumerate(columns) if _overlaps_column(x0, x1, column)), None)


def _is_line_below_table(row, columns, cells_by_column):
    """Whether a row with one cell is no part of the table above: it stands in the first column, in none or askew."""
    cell = row["cells"][0]
    column = _find_column(cell.x0, cell.x1, columns)
    if not column:
        return True
    others = cells_by_column[column]
    if -2.5 < cell.x0 - min(other.x0 for other in others) < 2 * row["height"]:
        return False  # a value goes on below ": value"
    return min(min(abs(cell.x0 - other.x0), abs(cell.x1 - other.x1),
                   abs((cell.x0 + cell.x1) / 2 - (other.x0 + other.x1) / 2))
               for other in others) > 2.5


def _fill_aligned_grid(run, columns):
    """The texts of a run by row and column, with wrapped lines joined; None when too many cells share a place."""
    # Baseline steps between rows that have a first cell: the pitch of real rows.
    steps = [lower["bottom"] - upper["bottom"] for upper, lower in zip(run, run[1:])
             if _find_column(lower["cells"][0].x0, lower["cells"][0].x1, columns) == 0]
    row_pitch = statistics.median(steps) if steps else 0
    grid: list[list[str]] = []
    shared_count = 0
    for row_index, row in enumerate(run):
        texts = [""] * len(columns)
        for cell in row["cells"]:
            column = _find_column(cell.x0, cell.x1, columns)
            if column is None:
                column = max((index for index, (left, _right) in enumerate(columns) if left <= cell.x0 + 1), default=0)
            label, _space, last_word = cell.text.rpartition(" ")
            last_word_column = _find_column(cell.last_word_x0, cell.x1, columns)
            if (label and column == 0 and last_word_column and not texts[last_word_column]
                    and len(row["cells"]) > 1 and is_value(last_word)):
                texts[column], texts[last_word_column] = label, last_word  # the label reaches up to the first value
                continue
            shared_count += bool(texts[column])
            texts[column] = (texts[column] + " " + cell.text).strip()
        is_wrapped_label = (
            grid and texts[0][:1].islower() and (not any(grid[-1][1:]) or not any(texts[1:])) and grid[-1][0][-1:] != ":"
            and run[row_index - 1]["cells"][0].x1 - columns[0][0] > 0.7 * (columns[0][1] - columns[0][0])
            and row["top"] - run[row_index - 1]["bottom"] < 0.6 * row["height"])
        # A row with no first cell that hugs the row above holds that row's wrapped text.
        if is_wrapped_label or grid and not texts[0] and (row["bottom"] - run[row_index - 1]["bottom"] < 0.75 * row_pitch
                                      or len(columns) == 2 and grid[-1][1][:1] == ":" != texts[1][:1]):
            grid[-1] = [join_lines(upper, lower) if upper and lower else upper or lower
                        for upper, lower in zip(grid[-1], texts)]
        else:
            grid.append(texts)
    if len(grid) < 2 or shared_count > 0.1 * len(run):
        return None
    return grid


def _table_keeps_text(table, rows, page):
    """Reject a detected table whose cells hold under half the text lying beneath it, or mostly sideways text.

    Rules that were found in a picture can have gaps, and a cell with a gap is left out: they have to hold all of it.
    """
    x0, top, x1, bottom = table.bbox
    chars = [char for char in page.chars if not char["text"].isspace()
             and x0 <= (char["x0"] + char["x1"]) / 2 <= x1 and top <= (char["top"] + char["bottom"]) / 2 <= bottom]
    if 2 * sum(not char.get("upright", True) for char in chars) > len(chars):
        return False  # cells would hold reversed fragments; read_rotated_text() reads such text
    kept_count = sum(len("".join((value or "").split())) for row in rows for value in row)
    return kept_count * (1 if getattr(page, "has_rules_of_picture", False) else 2) >= len(chars)


def is_bulleted_list(markdown):
    """Whether a table, as Markdown, is only a list: its rows hold a bullet and one text."""
    rows = [[cell.strip() for cell in line.strip("|").split("|")] for line in markdown.split("\n") if line[:1] == "|"]
    del rows[1:2]  # the line below the header
    bullet_count = sum(any(cell and cell in BULLET_CHARACTERS for cell in row) for row in rows)
    return 2 * bullet_count > len(rows) and all(
        sum(bool(cell) and cell not in BULLET_CHARACTERS for cell in row) < 2 for row in rows)


def find_ruled_tables(page, page_number, words, counts, options):
    """The ruled tables of a page as blocks, and those with horizontal rules only as (bbox, Markdown).

    Tables that would lose or tear text are left out and counted in ``counts["dropped_tables"]``.
    """
    drawn = _without_white_boxes(page)
    grids = _find_ruled_grids(page, drawn, words)
    open_tables = find_open_tables(_without_white_boxes(page, 40), drawn, words)
    if sum(len(grid.cells) for grid, _is_nested in grids) > options.max_cells:
        raise ValueError("PDF tables exceed max_cells on a page")
    grids = _without_shaded_rows(grids, words)
    for table in find_tables_with_sections(words):
        parts = [box for box in [*(grid.bbox for grid, _is_nested in grids), *(other[0] for other in open_tables)]
                 if boxes_overlap(box, table[0])]
        if all(_is_part_of(box, table[0]) for box in parts):
            grids = [item for item in grids if not boxes_overlap(item[0].bbox, table[0])]
            open_tables = [other for other in open_tables if not boxes_overlap(other[0], table[0])] + [table]
    blocks: list[TableBlock] = []
    for grid, is_nested in grids:
        if _is_part_of_open_table(grid, open_tables, words) or _is_inside_aligned_table(grid, words):
            continue
        raw_rows = cell_texts(page.chars, grid.rows)
        if _has_several_rows_per_cell(raw_rows):
            text = _rebuild_grid_from_lines(grid, words)
            if text:
                blocks.append(TableBlock(page_number, page.height, tuple(grid.bbox), (), [[TableCell(text)]], {},
                                         segments=[{}], text=text))
                continue
        has_cells_side_by_side = any(sum(bool(value) for value in row) > 1 for row in raw_rows)
        if not has_cells_side_by_side and not (options.pdf_mode == "images" and _contains_image(page, grid)):
            continue  # a box around text, not a table: the text is read with the page
        # A grid that captures text it cannot place in cells would remove that text, and
        # one whose side runs through words would tear them apart.
        if is_nested or _count_torn_words(grid, words) > 1 or not _table_keeps_text(grid, raw_rows, page):
            counts["dropped_tables"] += 1
            continue
        blocks.append(_build_ruled_table(page, page_number, grid, raw_rows, words))
    return blocks, [(box, text) for box, text, _column_count in open_tables
                    if not any(boxes_overlap(box, block.bbox) for block in blocks)]


def _is_part_of(box, outer):
    """Whether a table is only some rows of another one."""
    height = outer[3] - outer[1]
    return box[1] > outer[1] - 4 and box[3] < outer[3] + 4 and box[3] - box[1] < 0.9 * height


def _without_shaded_rows(grids, words):
    """The grids without those that only shade parts of a table set by alignment: it is read as a whole."""
    aligned_boxes = None
    kept = []
    for grid, is_nested in grids:
        x0, top, x1, bottom = grid.bbox
        # Shading and rules between some rows leave the other rows of the table outside.
        has_one_line_per_row = len(group_words_into_rows(words_inside(words, grid.bbox))) <= len(grid.rows)
        if has_one_line_per_row or _has_several_numbers_per_cell(grid, words):
            if aligned_boxes is None:
                aligned_boxes = [box for box, _markdown in find_aligned_tables(words, (), (), 3, 5)]
            height = bottom - top
            row_height = height / len(grid.rows)
            if any(box[0] < x1 and x0 < box[2] and min(box[3], bottom) - max(box[1], top) > 0.5 * height
                   and (not has_one_line_per_row or box[3] - box[1] > height + 0.6 * row_height
                        and box[1] < top + 0.5 * row_height and bottom - 0.5 * row_height < box[3]
                        and x0 - row_height < box[0] and box[2] < x1 + row_height)
                   for box in aligned_boxes):
                continue
        kept.append((grid, is_nested))
    return kept


def _has_several_numbers_per_cell(grid, words):
    """Whether many rows have a cell with numbers far apart: the shading does not show all columns."""
    words = words_inside(words, grid.bbox)
    crowded_row_count = 0
    for row in grid.rows:
        lines = [line for cell in row.cells if cell for line in group_words_into_rows(words_inside(words, cell))]
        crowded_row_count += any(
            sum(all(is_amount(word["text"]) for word in piece) for piece in split_at_gaps(line)) > 1 for line in lines)
    return 3 * crowded_row_count > len(grid.rows)


def _is_part_of_open_table(grid, open_tables, words):
    """Whether a grid is only the shaded or boxed rows of a larger table that horizontal rules frame."""
    x0, top, x1, bottom = grid.bbox
    column_count = max(len(row.cells) for row in grid.rows)

    def has_text_beside(table_left, table_right):
        return any(table_left < word["x0"] and word["x1"] < x0 or x1 < word["x0"] and word["x1"] < table_right
                   for word in words_between(words, top, bottom))

    return any(
        left < x0 + 5 and x1 - 5 < right and upper < top + 5 and bottom - 5 < lower
        and bottom - top < 0.8 * (lower - upper)
        and open_column_count >= column_count and (len(grid.rows) < 4 or has_text_beside(left, right))
        for (left, upper, right, lower), _text, open_column_count in open_tables)


def _is_inside_aligned_table(grid, words):
    """Whether the rules surround the inner columns of a table only: the whole table is read by alignment."""
    x0, top, x1, bottom = grid.bbox
    return any(left < x0 + 5 and right > x1 - 5 and right - left > x1 - x0 + 10
               for (left, _top, right, _bottom), _text in find_aligned_tables(
                   words_between(words, top, bottom), (), (), 3, 5))


def _count_torn_words(grid, words):
    """How many words the left or the right side of a grid runs through."""
    x0, top, x1, bottom = grid.bbox
    return sum(any(word["x0"] < side - 1.5 and word["x1"] > side + 1.5 for side in (x0, x1))
               for word in words_between(words, top, bottom))


def _build_ruled_table(page, page_number, grid, raw_rows, words):
    """The block of a drawn grid whose cells hold the texts ``raw_rows``."""
    repaired_rows: list[list[str]] = []
    repair_count = 0
    for raw_row, grid_row in zip(raw_rows, grid.rows):
        repaired_row = []
        for value, cell in zip(raw_row, grid_row.cells):
            text, cell_repair_count = repair_wrapped_text(value or "", cell, words)
            repaired_row.append(text)
            repair_count += cell_repair_count
        repaired_rows.append(repaired_row)
    column_edges = sorted({x for cell in grid.cells for x in (cell[0], cell[2])})
    rows = _merge_split_rows(_split_row_labels(_build_spanning_cells(grid, repaired_rows, column_edges), words))
    geometry = {
        "page": page_number,
        "bbox": list(grid.bbox),
        "cells": [list(cell) for cell in grid.cells],
        "rows": repaired_rows,
    }
    if repair_count:
        geometry["raw_rows"] = raw_rows
    return TableBlock(
        page=page_number,
        page_height=page.height,
        bbox=tuple(grid.bbox),
        columns=tuple(column_edges),
        rows=rows,
        geometry=geometry,
        repair_count=repair_count,
        segments=[geometry],
        header_row_count=count_header_rows(rows),
    )


def repair_wrapped_text(value, cell, words):
    """The text of a cell with its wrapped lines joined, and how many broken tokens were repaired."""
    lines = _find_lines_in_cell(cell, words) if "\n" in value else []
    value = _order_words_by_line(value, lines)
    lines = _measure_free_widths(value, cell, lines)
    is_full_line = [free_width < line[-1]["bottom"] - line[-1]["top"] for line, free_width in lines]
    repaired, repair_count = _repair_cell_text(value, is_full_line)
    if not repair_count and lines:
        repaired = _join_wrapped_lines(repaired, lines)
    return repaired, repair_count


def _build_spanning_cells(grid, texts_by_row, column_edges):
    """The cells of a drawn grid by row, each with the number of columns and rows that it covers."""
    row_edges = sorted({y for cell in grid.cells for y in (cell[1], cell[3])})
    column_lefts = sorted({cell[0] for cell in grid.cells})
    has_text = [any(texts) for texts in zip(*texts_by_row)]  # the other columns are slivers between borders
    covered_to: dict[float, float] = {}  # {left edge of a column: bottom of the last cell in it}
    rows: list[list[TableCell]] = []
    for grid_row, texts in zip(grid.rows, texts_by_row):
        cells = []
        row_top = grid_row.bbox[1]
        for left, column_has_text, cell, text in zip(column_lefts, has_text, grid_row.cells, texts):
            if cell is None:
                if column_has_text and covered_to.get(left, 0) <= row_top + 1:
                    cells.append(TableCell(""))  # no rules are drawn around this place, such as the corner of the table
                continue
            x0, top, x1, bottom = cell
            covered_to.update((x, bottom) for x in column_lefts if x0 <= x < x1)
            colspan = column_edges.index(x1) - column_edges.index(x0)
            rowspan = row_edges.index(bottom) - row_edges.index(top)
            cells.append(TableCell(text, colspan, rowspan, tuple(cell)))
        rows.append(cells)
    return rows


def _merge_split_rows(rows):
    """The rows without those that only go on with the row above.

    A shading that stands behind the text alone parts a row in two.
    """
    merged_rows: list[list[TableCell]] = []
    tall_cells = []  # (cell that goes on below the last row, index of the row after its last one)
    for row in rows:
        above = set()  # left and right edges of the filled cells of one row above this row
        if merged_rows:
            above = {cell.bbox[::2] for cell in merged_rows[-1] if cell.text and cell.rowspan == 1 and cell.bbox}
        tall_cells = [(cell, end) for cell, end in tall_cells if end > len(merged_rows)]
        if tall_cells and all(not cell.text and cell.bbox and cell.bbox[::2] in above for cell in row):
            for cell, _end in tall_cells:
                cell.rowspan -= 1
            tall_cells = [(cell, end - 1) for cell, end in tall_cells]
        else:
            tall_cells += [(cell, len(merged_rows) + cell.rowspan) for cell in row if cell.rowspan > 1]
            merged_rows.append(row)
    return merged_rows


def _split_row_labels(rows, words):
    """The rows with each cell over several of them cut up whose lines stand beside a row of their own.

    Only the values of such a table are boxed, not their labels.
    """
    for row_index, row in enumerate(rows):
        for cell in [cell for cell in row if cell.rowspan > 2 and "\n" in cell.text]:
            lines = _measure_free_widths(cell.text, cell.bbox, _find_lines_in_cell(cell.bbox, words))
            covered_rows = rows[row_index:row_index + cell.rowspan]
            row_tops = [min((other.bbox[1] for other in covered_row if other.bbox and other is not cell),
                            default=cell.bbox[3])
                        for covered_row in covered_rows]
            rows_of_lines = [bisect_right(row_tops, (line[0]["top"] + line[0]["bottom"]) / 2) - 1
                             for line, _free_width in lines]
            has_row_per_line = -1 not in rows_of_lines and len(set(rows_of_lines)) == len(rows_of_lines)
            if (2 * len(lines) < cell.rowspan or len(lines) < 3 or len(covered_rows) < cell.rowspan
                    or not has_row_per_line or row_tops != sorted(row_tops)):
                continue
            text_by_row = dict(zip(rows_of_lines, cell.text.split("\n")))
            x0, _top, x1, bottom = cell.bbox
            for index, (covered_row, top, next_top) in enumerate(zip(covered_rows, row_tops, [*row_tops[1:], bottom])):
                part = TableCell(text_by_row.get(index, ""), cell.colspan, 1, (x0, top, x1, next_top))
                if index:
                    covered_row.insert(sum(bool(other.bbox) and other.bbox[0] < x0 for other in covered_row), part)
                else:
                    covered_row[covered_row.index(cell)] = part
    return rows


def count_header_rows(rows):
    """How many rows of a drawn grid are headings.

    The first is one, and so is the next below an empty row or below a title over several columns.
    """
    header_row_count = 1
    for row_index, row in enumerate(rows[:4]):
        if row_index >= header_row_count:
            break
        titles = [cell for cell in row if cell.text]
        next_row = next((lower_row for lower_row in rows[row_index + 1:] if any(cell.text for cell in lower_row)), ())
        edges = {cell.bbox[0] for cell in next_row if cell.bbox}
        has_group_title = any(cell.bbox and any(cell.bbox[0] < x < cell.bbox[2] for x in edges) for cell in titles)
        if not titles or has_group_title:
            header_row_count = max([row_index + 2, *(row_index + cell.rowspan for cell in titles)])
    return min(header_row_count, 5, max(1, len(rows) - 1))


def _has_several_rows_per_cell(rows):
    """Whether a drawn row holds several rows of values: only the outline and the columns have rules."""
    for row in rows:
        tall_cells = [value.split("\n") for value in row if value and value.count("\n") > 1]
        if len(tall_cells) < 2:
            continue
        for lines in tall_cells:
            number_line_count = sum(all(map(NUMBER_PATTERN.fullmatch, line.split())) for line in lines)
            if number_line_count > 0.8 * len(lines) and any(
                    abs(len(other) - len(lines)) < 2 for other in tall_cells if other is not lines):
                return True
    return False


def _rebuild_grid_from_lines(grid, words):
    """Markdown of a drawn grid with one row for every line of text, or None."""
    x0, top, x1, bottom = grid.bbox
    grid_words = words_inside(words, grid.bbox)
    levels = sorted({y for row in grid.rows for y in (row.bbox[1], row.bbox[3])})
    bands = [group_words_into_rows(words_between(grid_words, upper, lower))
             for upper, lower in zip(levels, levels[1:])]
    bands = [band for band in bands if band]
    if not bands:
        return None
    inner_cells = [cell for cell in grid.cells if cell[2] - cell[0] < x1 - x0 - 8]
    short_rules = [(cell[3], cell[0], cell[2]) for cell in inner_cells]
    borders = {x for cell in inner_cells for x in (cell[0], cell[2]) if x0 + 4 < x < x1 - 4}
    text, _column_count = build_framed_table(bands, short_rules, borders)
    return text


def _contains_image(page, grid):
    """Whether a grid of several cells has a picture in it."""
    x0, top, x1, bottom = grid.bbox
    return len(grid.cells) > 1 and any(
        x0 <= (image["x0"] + image["x1"]) / 2 <= x1 and top <= (image["top"] + image["bottom"]) / 2 <= bottom
        for image in page.images)
