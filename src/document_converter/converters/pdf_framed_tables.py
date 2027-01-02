"""PDF tables that are framed by horizontal rules alone: books, papers and reports set them so.

``pdf_tables`` calls ``find_open_tables`` for each page, and ``build_framed_table`` for a drawn grid whose cells
hold several rows. Besides the terms of ``pdf_table_parts`` these are used:

- band: the lines of text between two rules
- gutter: the white gap between two columns, as (left, right)
- border: the x of a vertical line drawn between two columns
"""
from __future__ import annotations

from bisect import bisect_right
from dataclasses import dataclass
import re
import statistics
from typing import NamedTuple

from .pdf_regions import is_text_in_columns
from .pdf_table_parts import (
    NUMBER_PATTERN, TableCell, boxes_overlap, count_aligned_spans, count_words_inside, group_rules_by_height,
    group_words_into_rows, is_amount, is_price, is_prose_between_rules, is_value, join_currency_signs, join_words,
    measure_span, merge_spans, render_html_table, render_pipe_table, split_at_gaps, words_between, words_inside,
)
from .pdf_text import BULLET_CHARACTERS, LIST_MARKER_PATTERN, font_style, join_lines


class _Band(NamedTuple):
    """The text between two horizontal rules."""
    top: float
    bottom: float
    lines: list


class _PageRules(NamedTuple):
    horizontal: list  # (y, left, right)
    vertical: list  # (x, top, bottom)
    visible_heights: set  # every whole y at which a visible horizontal rule is drawn, and the ones next to it


def find_open_tables(page, drawn, words):
    """Tables framed by horizontal rules alone: books, papers and reports set them so.

    Returns (bbox, Markdown, number of columns) of each. ``drawn`` is the page without any white boxes,
    ``page`` may still have the low ones.
    """
    if sum(map(len, page.objects.values())) - len(page.chars) > 5000:
        return []  # a drawing
    words = join_currency_signs(words)
    horizontal = [(y, left, right) for y, spans in group_rules_by_height(page, 2)
                  for left, right in merge_spans(spans, 2)]
    if len(horizontal) > 400:
        return []
    vertical = [(round(edge["x0"]), edge["top"], edge["bottom"]) for edge in page.edges
                if edge["orientation"] == "v" and edge["bottom"] - edge["top"] > 5]
    visible_heights = {round(edge["top"]) + step for edge in drawn.edges if edge["orientation"] == "h"
                       for step in (-1, 0, 1)}
    rules = _PageRules(horizontal, vertical, visible_heights)
    candidates = []
    for stack in _stack_rules(horizontal, page.width):
        for frame, x0, x1 in _find_frames(stack, words):
            for bands in _split_frame_into_tables(frame):
                table = _read_open_table(page, bands, x0, x1, words, rules)
                if table:
                    candidates.append(table)
    tables: list[tuple] = []
    for column_count, _band_count, box, text in sorted(candidates, reverse=True):
        # Frames of several widths can hold the same text.
        if not any(boxes_overlap(box, other_box) for other_box, *_rest in tables):
            tables.append((box, text, column_count))
    return tables


def _stack_rules(rules, page_width):
    """The rules in groups with the same left and right end, from top to bottom."""
    stacks: list[list] = []
    for rule in rules:
        _y, left, right = rule
        if right - left < 90 or right - left > 0.97 * page_width:  # short, or the edge of a slide
            continue
        for stack in stacks:
            _last_y, last_left, last_right = stack[-1]
            if abs(last_left - left) < 4 and abs(last_right - right) < 4:
                stack.append(rule)
                break
        else:
            stacks.append([rule])
    return stacks


def _find_frames(stack, words):
    """Yield (bands, left, right) for each run of neighbouring bands between these rules that can be one table."""
    x0, x1 = min(left for _y, left, _right in stack), max(right for _y, _left, right in stack)
    bands: list[_Band] = []
    for (top, *_), (bottom, *_rest) in zip(stack, stack[1:]):
        box = (x0, top, x1, bottom)
        band_words = words_inside(words, box)
        lines = group_words_into_rows(band_words)
        is_table = _can_be_table_band(lines, band_words, box, bands, words)
        if is_table and not (bands and _CAPTION_PATTERN.match(lines[0][0]["text"])):
            bands.append(_Band(top, bottom, lines))
            continue
        is_double_rule = bottom - top < 6 and bands
        if is_double_rule:
            continue
        if bands:
            yield bands, x0, x1
        bands = [_Band(top, bottom, lines)] if is_table else []
    if bands:
        yield bands, x0, x1


def _can_be_table_band(lines, band_words, box, bands_above, words):
    """Whether the text of a band can belong to a table: text over the sides, prose and the columns of a page do not."""
    x0, top, x1, bottom = box
    if not lines or is_prose_between_rules(lines, x1 - x0):
        return False
    if _runs_over_sides(words_between(words, top, bottom), x0, x1):
        return False
    return not (len(lines) > 8 and _has_few_numbers(band_words) and is_text_in_columns(band_words, box)
                and not (bands_above and _has_heading_per_column(bands_above[-1].lines, lines)))


def _read_open_table(page, bands, x0, x1, words, rules):
    """Read the table in a frame: (number of columns, number of bands, bbox, Markdown), or None when it is none."""
    bands = _without_title_bands(bands)
    top, bottom = bands[0].top, bands[-1].bottom
    if len(bands) == 1 and bottom - top > 0.6 * page.height:
        return None  # the border of the page, or its head and foot rule
    if sum(round(y) in rules.visible_heights for y in {y for band in bands for y in (band.top, band.bottom)}) < 2:
        return None  # white boxes behind the lines of pasted text
    inner_words = words_between(words, top, bottom)
    if _runs_over_sides(inner_words, x0, x1):
        return None  # the rules do not frame the text
    borders = _find_column_borders(bands, x0, x1, inner_words, rules.vertical)
    if borders is None:
        return None  # boxes or a chart

    bands = _add_lines_outside_rules(bands, x0, x1, words, rules.horizontal)
    top, bottom = bands[0].top, bands[-1].bottom
    table_words = [word for line in _lines_of(bands) for word in line]
    short_rules = [(y, left, right) for y, left, right in rules.horizontal if top + 3 < y < bottom - 3
                   and left > x0 - 3 and right < x1 + 3 and right - left < x1 - x0 - 8]
    is_fixed_width = [font_style(char.get("fontname", ""))[1] for char in page.chars
                      if x0 < char["x0"] < x1 and top < char["top"] < bottom and char["text"].strip()]
    if 2 * sum(is_fixed_width) > len(is_fixed_width) and _has_few_numbers(table_words):
        return None  # code, not a table typed with a typewriter
    if len(bands) == 1:
        bands = _split_headings_from_rows(bands[0], short_rules, x1 - x0)

    text, column_count = build_framed_table([band.lines for band in bands], short_rules, borders)
    bbox = (x0 - 1, top, x1 + 1, bottom)
    if not text or len(table_words) != count_words_inside(words, bbox):
        return None
    if _has_few_numbers(table_words) and is_text_in_columns(words, (x0, top, x1, bottom)) and not (
            len(bands) > 1 and _has_heading_per_column(bands[0].lines, _lines_of(bands[1:]))):
        return None
    return column_count, len(bands), bbox, text


def _without_title_bands(bands):
    """The bands without the first ones that only hold a title between rules."""
    while len(bands) > 1:
        lines = bands[0].lines
        is_title = all(len(split_at_gaps(line)) == 1 for line in lines) or _CAPTION_PATTERN.match(lines[0][0]["text"])
        if not is_title:
            break
        bands = bands[1:]
    return bands


def _find_column_borders(bands, x0, x1, words, vertical_rules):
    """The x of the vertical lines between the columns of a frame, or None when they are those of boxes or a chart."""
    top, header_bottom, bottom = bands[0].top, bands[0].bottom, bands[-1].bottom
    spans_by_x: dict[int, list] = {}
    for x, start, end in vertical_rules:
        if x0 + 4 < x < x1 - 4 and header_bottom + 2 < end < bottom + 2 and top - 2 < start:
            spans_by_x.setdefault(x, []).append((start, end))
    spans_by_x = {x: merge_spans(spans, 2) for x, spans in spans_by_x.items()}
    unbroken = {x for x, spans in spans_by_x.items() if len(spans) == 1 and spans[0][0] < header_bottom + 3}
    drawn_share = {x: sum(end - start for start, end in spans) / (bottom - top) for x, spans in spans_by_x.items()}
    if any(share < 0.3 and x not in unbroken for x, share in drawn_share.items()):
        return None
    borders: list[float] = []
    for x in sorted(unbroken.union(x for x, share in drawn_share.items() if share > 0.6)):
        if borders and x - borders[-1] <= 4:
            continue
        if not any(word["x0"] < x - 2 and word["x1"] > x + 2 for word in words if word["top"] > header_bottom):
            borders.append(x)
    return borders


def _add_lines_outside_rules(bands, x0, x1, words, rules):
    """The bands with the lines of cells right outside the rules: only some rows of such a table are shaded or ruled."""
    gutters = _find_gutters(_lines_of(bands))
    if not gutters:
        return bands
    top, bottom = bands[0].top, bands[-1].bottom
    inner_words = words_between(words, top, bottom)
    height = statistics.median(word["bottom"] - word["top"] for word in inner_words) if inner_words else 0
    outer_lines = group_words_into_rows([word for word in words if x0 < (word["x0"] + word["x1"]) / 2 < x1
                                         and not top < (word["top"] + word["bottom"]) / 2 < bottom])
    lines_above = [line for line in outer_lines if line[0]["bottom"] < top + 0.4 * height]
    lines_below = [line for line in outer_lines if line[0]["top"] > bottom - 0.4 * height]
    group_rules = [(y, left, right) for y, left, right in rules if x0 - 3 < left and right < x1 + 3]
    return [*_find_band_above(lines_above, top, height, gutters, group_rules), *bands,
            *_find_bands_below(lines_below, bottom, height, gutters)]


def _find_band_above(lines, top, height, gutters, group_rules):
    """The lines that belong to a table and stand above its first rule, as a list with one band or none."""
    taken: list[list] = []
    for line in reversed(lines):
        distance = top - line[0]["bottom"]
        middle = (line[0]["x0"] + line[-1]["x1"]) / 2
        # A title over a rule names the group of the columns below it.
        is_group_title = taken and distance < 2.5 * height and any(
            line[0]["bottom"] - 2 < y < top and left < middle < right for y, left, right in group_rules)
        is_row = distance <= 1.5 * height and (_fits_columns(line, gutters) or taken and len(split_at_gaps(line)) > 2)
        if not is_group_title and not is_row:
            break
        top = min(word["top"] for word in line) - 0.5
        taken.insert(0, line)
    return [_Band(top, taken[-1][0]["bottom"], taken)] if taken else []


def _find_bands_below(lines, bottom, height, gutters):
    """The lines that belong to a table and stand below its last rule, as bands of one row."""
    taken: list[list] = []
    row_line_count = 0  # lines up to the last one that is surely a row
    end = bottom
    for line in lines:
        if line[0]["top"] > end + height or _crosses_gutter(line, gutters):
            break
        taken.append(line)
        end = max(word["bottom"] for word in line)
        if _fits_columns(line, gutters) or row_line_count and line[0]["x0"] > gutters[0][0]:
            row_line_count = len(taken)
    taken = taken[:row_line_count]
    # A row whose cells have no common lines counts as a whole.
    rows = [[line] for line in taken] if all(_fits_columns(line, gutters) for line in taken) else [taken]
    return [_Band(row[0][0]["top"], max(word["bottom"] for word in row[-1]) + 0.5, row) for row in rows]


def _fits_columns(line, gutters):
    """Whether a line has its gaps where the gutters of a table are."""
    pieces = split_at_gaps(line)
    if len(pieces) > max(2, 0.8 * len(gutters)):
        columns = {sum(left + right < piece[0]["x0"] + piece[-1]["x1"] for left, right in gutters) for piece in pieces}
        if len(columns) == len(pieces):
            return True  # titles in the middle over values at the right
    open_count = sum(any(word["x1"] - 1 <= left and right <= next_word["x0"] + 1
                         for word, next_word in zip(line, line[1:]))
                     for left, right in gutters)
    return open_count >= max(1, len(gutters) / 2)


def _crosses_gutter(line, gutters):
    return any(piece[0]["x0"] < left - 1 and right + 1 < piece[-1]["x1"]
               for piece in split_at_gaps(line) for left, right in gutters)


def _split_headings_from_rows(band, short_rules, width):
    """The band cut in two below its headings, when rules under each group of columns part them from the rows."""
    top, bottom, lines = band
    for y in sorted({y for y, _left, _right in short_rules}, reverse=True):
        spans = [(left, right) for other_y, left, right in short_rules if abs(other_y - y) < 1]
        ruled_width = sum(right - left for left, right in merge_spans(spans, 0))
        header_lines = [line for line in lines if line[0]["top"] < y]
        if ruled_width > 0.8 * width and 0 < len(header_lines) < 5 and len(header_lines) < len(lines):
            return [_Band(top, y, header_lines), _Band(y, bottom, lines[len(header_lines):])]
    return [band]


def _has_heading_per_column(header_lines, lines):
    """Whether columns of text are those of a table: each has its heading, and one holds short labels."""
    gutters = _find_gutters(lines)
    if len(gutters) < 2 or len(header_lines) > 3:
        return False

    def find_filled_columns(line):
        return {sum((left + right) / 2 < (piece[0]["x0"] + piece[-1]["x1"]) / 2 for left, right in gutters)
                for piece in split_at_gaps(line)}

    if any(piece[0]["x0"] < left and right < piece[-1]["x1"]
           for line in header_lines for piece in split_at_gaps(line) for left, right in gutters):
        return False  # a heading reaches over two columns
    filled_columns = [find_filled_columns(line) for line in lines]
    titled_columns = set().union(*map(find_filled_columns, header_lines))
    return len(titled_columns) >= len(gutters) and any(
        sum(column in filled for filled in filled_columns) < 0.7 * len(lines) for column in range(len(gutters) + 1))


def _runs_over_sides(words, x0, x1):
    """Whether a word runs across the left or the right side of a frame."""
    return any(word["x0"] < side - 3 and word["x1"] > side + 3 for side in (x0, x1) for word in words)


def _has_few_numbers(words):
    """Whether less than a quarter of the words hold a digit."""
    return 4 * sum(any(char.isdigit() for char in word["text"]) for word in words) < len(words)


def _lines_of(bands):
    return [line for band in bands for line in band.lines]


# So many bands show the columns around a place: to look at all of them each time takes minutes for a few hundred.
_NEARBY_BAND_COUNT = 20


def _split_frame_into_tables(bands):
    """Yield the bands of each table in a frame.

    A frame is parted at a title between rules when other columns follow below it, and at text that runs
    across the columns.
    """
    start = 0
    for index in range(1, len(bands)):
        lines = bands[index].lines
        bands_above = bands[max(start, index - _NEARBY_BAND_COUNT):index]
        gutters = _find_gutters(_lines_of(bands_above)) if len(lines) > 4 else ()
        if len(gutters) > 1 and 2 * sum(_crosses_gutter(line, gutters) for line in lines) > len(lines):
            yield bands[start:index]
            start = index
        elif index < len(bands) - 1 and all(len(split_at_gaps(line)) == 1 for line in lines):
            bands_below = bands[index + 1:index + 1 + _NEARBY_BAND_COUNT]
            if not _have_same_gutters(_find_gutters(_lines_of(bands_above)), _find_gutters(_lines_of(bands_below))):
                yield bands[start:index]
                start = index
    yield bands[start:]


def _have_same_gutters(above, below):
    """Whether two parts of a frame have the same columns; a row of years has no label in the first one."""
    return len(above) == len(below) or above and len(above) + 1 == len(below) and all(
        below_left < right and left < below_right
        for (left, right), (below_left, below_right) in zip(above, below[1:]))


_CAPTION_PATTERN = re.compile(r"(?:Table|Tabel|TABLE|TABEL|Tab\.)$")


def _find_gutters(lines, titles=()):
    """The white gaps that part the columns, as (left, right): hardly any line with several pieces crosses them.

    ``titles`` are the pieces of header lines. One inside a gap shows that a column with few entries stands there.
    """
    # A narrow gap that stands open through many lines is no space between words.
    max_gap = 0.6 if len(lines) < 6 else 0.35
    rows = [pieces for pieces in (split_at_gaps(line, max_gap) for line in lines) if len(pieces) > 1]
    if not rows:
        return []
    height = statistics.median(word["bottom"] - word["top"] for pieces in rows for piece in pieces for word in piece)
    spans_by_row = [[measure_span(piece) for piece in pieces] for pieces in rows]
    title_spans = [measure_span(piece) for title_line in titles for piece in split_at_gaps(title_line)]
    # Where a piece starts (1) and ends (-1), from left to right.
    events = sorted(event for spans in spans_by_row for left, right in spans for event in ((left, 1), (right, -1)))
    text_left = events[0][0]

    gutters = list(_find_gaps(events, spans_by_row, title_spans, height, len(rows) // 10))
    # Titles over a group of rows cross a gap that most rows leave open.
    for left, right in _find_gaps(events, spans_by_row, title_spans, height, len(rows) // 4):
        crossing_count = sum(any(x0 < left - 1 and x1 > right + 1 for x0, x1 in spans) for spans in spans_by_row)
        open_count = sum(any(before[1] <= left + 1 and after[0] >= right - 1 and after[0] - before[1] < 12 * height
                             for before, after in zip(spans, spans[1:])) for spans in spans_by_row)
        if open_count > max(4, 3 * crossing_count) and not any(
                left < other_right + 1 and other_left - 1 < right for other_left, other_right in gutters):
            gutters.append((left, right))
    # Labels over several lines beside values set in their middle have a line of their own.
    label_rights = [max(word["x1"] for word in line) for line in lines
                    if len(split_at_gaps(line)) == 1 and line[-1]["x1"] < text_left]
    if len(label_rights) > 1 and max(label_rights) + 0.4 * height < text_left:
        gutters.append((max(label_rights), text_left))
    return sorted(gutters)


def _find_gaps(events, spans_by_row, title_spans, height, max_crossing_count):
    """Yield the stretches (left, right) that at most ``max_crossing_count`` rows cross.

    Text that stands in such a stretch is left out of it.
    """
    text_right = events[-1][0]
    depth, start = 0, events[0][0]  # depth: how many pieces reach over the current place
    is_first = True  # no full column stands on the left side of this stretch
    for x, step in [*events, (text_right, max_crossing_count + 1)]:
        depth += step
        if depth <= max_crossing_count and start is None:
            start = x
        elif depth > max_crossing_count and start is not None:
            is_last = x == text_right
            # Text that stands inside the gap is a column with few entries.
            spans_inside = []
            for spans, margin in ((title_spans, height), *((spans, 0.4 * height) for spans in spans_by_row)):
                min_left, max_right = start + (-1 if is_first else margin), x + (1 if is_last else -margin)
                spans_inside += [(left, right) for left, right in spans if min_left < left and right < max_right]
            edges = [edge for span in merge_spans(spans_inside, 0) for edge in span]
            edges = edges[1:] if is_first else [start, *edges]
            if not is_last:
                edges.append(x)
            yield from ((left, right) for left, right in zip(edges[::2], edges[1::2]) if right - left > 0.4 * height)
            start, is_first = None, False


class _ColumnLayout:
    """The columns of a framed table, to find out in which of them the text of its lines stands.

    The header lines and the short rules below them tell how many columns a title covers.
    """

    def __init__(self, gutters, borders, header_lines, short_rules):
        self.gutters = gutters
        self.borders = borders
        self.header_lines = header_lines
        self.short_rules = short_rules
        self.gutter_middles = [(left + right) / 2 for left, right in gutters]
        self.column_count = len(gutters) + 1
        lefts = [-1e6, *(right for _left, right in gutters)]
        rights = [*(left for left, _right in gutters), 1e6]
        self.column_spans = [*zip(lefts, rights)]

    def column_at(self, x):
        return sum(middle < x for middle in self.gutter_middles)

    def place_line(self, line, is_header):
        """The cells of a line as {first column: [last column, text]}."""
        cells: dict[int, list] = {}
        pieces = split_at_gaps(line)
        piece_centres = [sum(measure_span(piece)) / 2 for piece in pieces]
        for piece in pieces:
            for words in self._split_at_columns(piece, is_header):
                x0, x1 = measure_span(words)
                first, last = self._find_covered_columns(x0, x1)
                if is_header:
                    first, last = self._widen_title(words, first, last, piece_centres)
                text = join_words(words, words[-1] is not line[-1])
                if first in cells:
                    cells[first] = [max(last, cells[first][0]), cells[first][1] + " " + text]
                else:
                    cells[first] = [last, text]
        for first, next_first in zip(sorted(cells), sorted(cells)[1:]):
            cells[first][0] = min(cells[first][0], next_first - 1)
        return cells

    def _split_at_columns(self, piece, is_header):
        """Cut a piece of a line at the borders and, below the header, at the gutters between two of its words."""
        parts = [[piece[0]]]
        for previous, word in zip(piece, piece[1:]):
            left, right = previous["x1"], word["x0"]
            is_gap = right - left > 0.3 * (word["bottom"] - word["top"])
            if is_gap and (any(left < border < right for border in self.borders)
                           or not is_header and self._has_gutter_between(left, right, word["x1"])):
                parts.append([word])
            else:
                parts[-1].append(word)
        return parts

    def _has_gutter_between(self, left, right, word_right):
        """Whether a gutter lies in the gap between two words, or around it: a word in a gutter ends a long label."""
        return any(
            left - 1 <= gutter_left and gutter_right <= right + 1
            or left <= (gutter_left + gutter_right) / 2 <= right and word_right > gutter_right
            for gutter_left, gutter_right in self.gutters)

    def _find_covered_columns(self, x0, x1):
        """The first and the last column that text from x0 to x1 covers; in a gutter it belongs to the nearer one."""
        covered = [column for column, (left, right) in enumerate(self.column_spans)
                   if min(right, x1) - max(left, x0) > min(2, (x1 - x0) / 4)]
        if covered:
            return covered[0], covered[-1]
        nearest = self.column_at((x0 + x1) / 2)
        return nearest, nearest

    def _widen_title(self, words, first, last, piece_centres):
        """The columns that a title stands for: those of the rule below it, and those beside a border below it."""
        x0, x1 = measure_span(words)
        for rule in self.short_rules:
            _y, left, right = rule
            if (self._is_rule_below_title(rule, words[0]["bottom"]) and left - 3 < (x0 + x1) / 2 < right + 3
                    and right - left > x1 - x0 - 4 and sum(left < centre < right for centre in piece_centres) == 1):
                first, last = min(first, self.column_at(left + 2)), max(last, self.column_at(right - 2))
                break
        crossed = [index for index, (left, right) in enumerate(self.gutters) for border in self.borders
                   if left - 2 < border < right + 2 and x0 + 2 < border < x1 - 2]
        if crossed:
            first, last = min(first, crossed[0]), max(last, crossed[-1] + 1)
        return first, last

    def _is_rule_below_title(self, rule, title_bottom):
        """Whether a rule is that of the title above it; the rule under a heading of two lines counts for both lines."""
        y, left, right = rule
        distance = y - title_bottom
        if -2 < distance < 12:
            return True
        if not 0 < distance < 30:
            return False
        lines_between = [line for line in self.header_lines if title_bottom + 2 < line[0]["bottom"] < y + 2]
        return bool(lines_between) and all(_count_pieces_over(line, left, right) < 2 for line in lines_between)


def _count_pieces_over(line, left, right):
    """How many pieces of a line have their centre between the two ends of a rule."""
    return sum(left < (piece[0]["x0"] + piece[-1]["x1"]) / 2 < right for piece in split_at_gaps(line))


def build_framed_table(bands, short_rules, borders=()):
    """Markdown and number of columns of the lines between the rules of a table, or (None, 0) when they are no table.

    ``bands`` holds the lines of each band: the first of several is the header. ``short_rules`` are the rules
    that stand under some of the columns only.
    """
    header_lines = bands[0] if len(bands) > 1 else []
    body_lines = [line for band in bands[1:] for line in band] if header_lines else bands[0]
    if header_lines and not _can_be_header(header_lines, body_lines):
        header_lines, body_lines = [], header_lines + body_lines
    body_bands = bands[1:] if header_lines else bands

    gutters = _find_column_gutters(header_lines, body_lines, short_rules, borders)
    if not _can_have_columns(header_lines, body_lines, len(gutters) + 1):
        return None, 0
    layout = _ColumnLayout(gutters, borders, header_lines, short_rules)
    header_rows = _read_header_rows(layout)
    body_rows = _BodyRows(body_bands, layout, has_inner_rules=len(bands) > 2).build()
    if not _is_plausible_table(header_rows, body_rows, body_lines, layout):
        return None, 0
    return _render_framed_table(header_rows, body_rows, layout.column_count), layout.column_count


def _can_be_header(header_lines, body_lines):
    """Whether the lines above the first inner rule are headings, not rows: too many, with labels or with numbers."""
    spans = [(piece[0]["x0"], piece[-1]["x1"]) for line in header_lines for piece in split_at_gaps(line)]
    if len(header_lines) > 15 or len(spans) > 200:
        return False
    if any(sum(left < (x0 + x1) / 2 < right for left, right in spans) > 6 for x0, x1 in spans):
        return False  # more than six titles below each other
    text_left = min(line[0]["x0"] for line in header_lines + body_lines)
    label_count = sum(len(split_at_gaps(line)) > 1 and line[0]["x0"] < text_left + 9 for line in header_lines)
    number_line_count = sum(2 * sum(bool(NUMBER_PATTERN.fullmatch(word["text"])) for word in line) > len(line)
                            for line in header_lines)
    has_prices = any(sum(len(piece) == 1 and is_price(piece[0]) for piece in split_at_gaps(line)) > 1
                     for line in header_lines)
    return label_count <= 2 and number_line_count <= 1 and not has_prices


def _find_column_gutters(header_lines, body_lines, short_rules, borders):
    """The gutters between the columns of a framed table: the white gaps and the places of the borders."""
    titles = [piece for index, line in enumerate(header_lines) for piece in split_at_gaps(line)
              if not _is_group_title(piece, [*header_lines[index + 1:], *body_lines[:1]], short_rules)]
    gutters = _find_gutters(body_lines, titles) or _find_gutters(header_lines + body_lines)
    for border, previous_border in zip(borders, [-1e6, *borders]):
        index = next((index for index, (left, right) in enumerate(gutters) if left - 2 < border < right + 2), None)
        if index is None:
            gutters.append((border, border))
            continue
        left, right = gutters[index]
        if left - 2 < previous_border and any(previous_border < piece[0]["x0"] and piece[-1]["x1"] < border
                                              for line in header_lines for piece in split_at_gaps(line)):
            gutters[index:index + 1] = [(left, previous_border), (border, right)]  # only a title stands between the two
    gutters.sort()
    return _drop_gutters_inside_columns(gutters, header_lines, body_lines, borders) if header_lines else gutters


def _is_group_title(piece, lines_below, short_rules):
    """Whether a title stands over a rule with several titles below it: it names their group, not a column."""
    middle, bottom = (piece[0]["x0"] + piece[-1]["x1"]) / 2, piece[0]["bottom"]
    return any(-2 < y - bottom < 12 and left < middle < right
               and any(_count_pieces_over(line, left, right) > 1 for line in lines_below)
               for y, left, right in short_rules)


def _drop_gutters_inside_columns(gutters, header_lines, body_lines, borders):
    """The gutters without those between two columns that no line fills both: a title beside the values of its column.

    Where borders are drawn between the columns, the titles do not prove any other gutter.
    """
    header_centres, body_centres = (
        [[(piece[0]["x0"] + piece[-1]["x1"]) / 2 for piece in split_at_gaps(line)] for line in lines]
        for lines in (header_lines, body_lines))

    def find_filled_columns(centres_by_line):
        middles = [(left + right) / 2 for left, right in gutters]
        return [{bisect_right(middles, centre) for centre in centres} for centres in centres_by_line]

    has_borders = len(borders) > 1
    is_drawn = [has_borders and any(left - 2 < border < right + 2 for border in borders) for left, right in gutters]
    for checks_drawn in (False, True):  # first the gutters without a border, then those with one
        index = 0 if has_borders else 1  # many a label stands beside no value, and its values one line lower
        while index < len(gutters):
            neighbours = {index, index + 1}
            titles_count = checks_drawn or not has_borders
            if (is_drawn[index] != checks_drawn
                    or titles_count and neighbours <= set().union(*find_filled_columns(header_centres))
                    or any(neighbours <= columns for columns in find_filled_columns(body_centres))):
                index += 1
            else:
                del gutters[index], is_drawn[index]
    return gutters


def _can_have_columns(header_lines, body_lines, column_count):
    """Whether there are enough lines for so many columns, and they are not the text of a form or of two columns."""
    if column_count < 2:
        return False
    min_line_count = 2 if column_count > 2 or header_lines else 3
    if len(body_lines) < min_line_count and not (header_lines and column_count > 2):
        return False
    if not header_lines and column_count == 2:
        lines_with_digits = sum(any(char.isdigit() for word in line for char in word["text"]) for line in body_lines)
        if 2 * lines_with_digits < len(body_lines):
            return False
    pieces = [piece for line in body_lines for piece in split_at_gaps(line)]
    leader_count = sum(all(set(word["text"]) <= {"."} for word in piece) for piece in pieces)
    return 4 * leader_count <= len(pieces)  # the dotted lines of a form


def _read_header_rows(layout):
    """The rows of headings, each as {first column: [last column, text]}.

    Titles over several columns get a row of their own.
    """
    rows: list[dict] = []
    column_titles: dict[int, list] = {}  # the row in progress, of titles over one column each
    for line in layout.header_lines:
        cells = layout.place_line(line, True)
        group_titles = {first: cell for first, cell in cells.items() if cell[0] > first}
        if not group_titles:
            for first, (last, text) in cells.items():
                if first in column_titles:
                    text = join_lines(column_titles[first][1], text)
                column_titles[first] = [last, text]
            continue
        is_second_line = rows and not column_titles and {first: last for first, (last, _text) in rows[-1].items()} == {
            first: last for first, (last, _text) in group_titles.items()}
        if is_second_line:
            for first, (_last, text) in group_titles.items():
                rows[-1][first][1] = join_lines(rows[-1][first][1], text)
        else:
            if column_titles:
                rows.append(column_titles)
            rows.append(group_titles)
        column_titles = {first: cell for first, cell in cells.items() if cell[0] == first}
    if column_titles:
        rows.append(column_titles)
    return rows


@dataclass
class _BodyLine:
    """A line in the body of a framed table."""
    y: float
    text_by_column: dict[int, str]
    span_by_column: dict[int, tuple[float, float, float]]  # left end, right end and width of the first word
    starts_band: bool
    gap_above: float | None = None  # to the nearest line above in one of its columns
    had_room_above: bool = False  # its first word would have fitted on that line
    is_surely_row: bool = False


class _BodyRows:
    """Joins the lines in the body of a framed table to rows: an entry can have several lines."""

    def __init__(self, bands, layout, has_inner_rules):
        self.column_count = layout.column_count
        self.bands = [[self._place_line(line, layout, starts_band=line is band[0]) for line in band] for band in bands]
        self.lines = [line for band in self.bands for line in band]
        self.height = statistics.median(
            word["bottom"] - word["top"] for band in bands for line in band for word in line)
        steps = [lower.y - upper.y for upper, lower in zip(self.lines, self.lines[1:])]
        self.line_pitch = statistics.median(steps) if steps else 0
        self.left_edges = [self._find_left_edge(column) for column in range(self.column_count)]
        self._measure_gaps()
        self._compare_gaps()
        # Between rules that part single rows, everything in a band is one row.
        self.has_row_per_band = has_inner_rules and all(
            sum(len(line.text_by_column) > 1 for line in band) < 2 or self._is_single_row(band) for band in self.bands)

    @staticmethod
    def _place_line(line, layout, starts_band):
        """The line with its texts and the places of its pieces by column."""
        text_by_column = {first: text for first, (_last, text) in layout.place_line(line, False).items()}
        span_by_column: dict[int, tuple] = {}
        for piece in split_at_gaps(line):
            left, right = measure_span(piece)
            span_by_column.setdefault(layout.column_at(left + 1), (left, right, piece[0]["x1"] - left))
        return _BodyLine(line[0]["bottom"], text_by_column, span_by_column, starts_band)

    def _find_left_edge(self, column):
        """Where the entries of a column start if most of them start at one place, else a place far outside the page."""
        starts = [round(line.span_by_column[column][0]) for line in self.lines if column in line.span_by_column]
        most_common = statistics.mode(starts or [0])
        return most_common if 2 * starts.count(most_common) > len(starts) else 1e6

    def _measure_gaps(self):
        """Measure how far each line stands below the last one of its columns, and if its first word had room there."""
        right_edges = [max((line.span_by_column[column][1] for line in self.lines if column in line.span_by_column),
                           default=0)
                       for column in range(self.column_count)]
        last_by_column: dict[int, tuple] = {}  # {column: (y, right end) of its last line so far}
        for line in self.lines:
            above = {column: last_by_column[column] for column in line.span_by_column if column in last_by_column}
            line.gap_above = min((line.y - y for y, _right in above.values()), default=None)
            line.had_room_above = any(
                line.y - y < line.gap_above + 1
                and right + 0.25 * self.height + line.span_by_column[column][2] < right_edges[column]
                for column, (y, right) in above.items())
            for column, (_left, right, _first_word_width) in line.span_by_column.items():
                last_by_column[column] = line.y, right

    def _compare_gaps(self):
        """Find out whether the gaps between rows are wider than those between the lines of one entry.

        Lines set closer than the rows are, where the next word had no room or the label is missing, go on with
        the row above.
        """
        gaps = [line.gap_above for line in self.lines if line.gap_above]
        smallest_gap = min(gaps, default=0)
        self.max_entry_gap = 1.15 * smallest_gap  # between two lines of one entry
        close_lines = [line for line in self.lines if line.gap_above and line.gap_above <= self.max_entry_gap]
        value_count = sum(any(column and is_value(text) for column, text in line.text_by_column.items())
                          for line in close_lines)
        room_count = sum(line.had_room_above for line in close_lines)
        label_count = sum(0 in line.text_by_column for line in close_lines)
        are_gaps_distinct = not any(1.06 * smallest_gap < gap <= self.max_entry_gap for gap in gaps)
        min_row_gap = (1 if are_gaps_distinct else 1.2) * self.max_entry_gap
        self.has_wider_row_gaps = (
            sum(gap > min_row_gap for gap in gaps) > 0.25 * len(gaps)
            and 2 * value_count <= len(close_lines)
            and 5 * min(room_count, label_count) <= len(close_lines))
        if not are_gaps_distinct:  # the gaps alone do not tell rows from lines
            for line in close_lines:
                line.is_surely_row = line.had_room_above

    def _is_single_row(self, band):
        """Whether the cells of a band have no common lines: most of them are set in the middle beside a longer one."""
        full_line_count = sum(len(line.span_by_column) > 0.8 * self.column_count for line in band)
        if 2 * full_line_count > len(band) > 2:
            return False
        heights_by_column = [[line.y for line in band if column in line.span_by_column]
                             for column in range(self.column_count)]
        heights_by_column = [heights for heights in heights_by_column if heights]
        centres = [heights[0] + heights[-1] for heights in heights_by_column]  # twice the middle of each cell
        most_lines = max(map(len, heights_by_column))
        shorter_count = sum(len(heights) < most_lines for heights in heights_by_column)
        return max(centres) - min(centres) < 1.2 * self.height and 2 * shorter_count >= len(heights_by_column)

    def build(self):
        """The rows as {column: text}."""
        rows: list[dict[int, str]] = []
        last_y_by_column: dict[int, float] = {}  # of the last row
        for index, line in enumerate(self.lines):
            row = rows[-1] if rows else None
            if row and self._continues_row(index, row, last_y_by_column):
                for column, text in line.text_by_column.items():
                    row[column] = join_lines(row[column], text) if column in row else text
            else:
                rows.append(dict(line.text_by_column))
                last_y_by_column = {}
            last_y_by_column.update(dict.fromkeys(line.text_by_column, line.y))
        return rows

    def _continues_row(self, index, row, last_y_by_column):
        """Whether a line goes on with the row above it instead of starting a new one."""
        line = self.lines[index]
        if self.has_row_per_band:
            return not line.starts_band
        cells = line.text_by_column
        label, row_label = cells.get(0, ""), row.get(0, "")
        step = line.y - self.lines[index - 1].y
        if 0 in cells and 0 not in row and step < 0.6 * self.line_pitch:
            return True  # the label stands a little lower than its values
        if (step >= 1.3 * self.line_pitch or self._starts_above_label(index, step)
                or self._has_value_below_value(cells, row)):
            return False
        entry_gap = max((line.y - last_y_by_column[column] for column in cells if column in last_y_by_column),
                        default=step)
        return (
            self.has_wider_row_gaps and not line.is_surely_row and entry_gap <= self.max_entry_gap
            or self._is_indented(line)
            or 0 not in cells and step < 0.8 * self.line_pitch
            or cells.keys() < row.keys() and (label[:1].islower() or label[:1] == "(" or row_label[-1:] == "-")
            or 0 in cells and list(row) == [0] and label[:1].islower()
        )

    def _starts_above_label(self, index, step):
        """Whether a line is the first of a cell of two lines that is set in the middle beside its label."""
        line, next_line = self.lines[index], self.lines[index + 1] if index + 1 < len(self.lines) else None
        return (0 not in line.text_by_column and next_line is not None and 0 in next_line.text_by_column
                and next_line.y - line.y < 0.6 * min(step, self.line_pitch))

    @staticmethod
    def _has_value_below_value(cells, row):
        """Whether numbers stand below numbers: a new row, but for a list that goes on or an error in brackets."""
        return any(is_value(text) and column in row and is_value(row[column]) and row[column][-1] not in ",;-\u2013"
                   and (text[0] != "(" or "(" in row[column]) for column, text in cells.items())

    def _is_indented(self, line):
        """Whether a line stands further right than the entries of its columns, as the second line of an entry can."""
        return (max(line.span_by_column) > 0
                and all(0.4 * self.height < left - self.left_edges[column] < 3 * self.height
                        for column, (left, _right, _width) in line.span_by_column.items())
                and not any(map(is_value, line.text_by_column.values())))


def _is_plausible_table(header_rows, body_rows, body_lines, layout):
    """Whether the rows are those of a table, not prose, a list or a drawing with gaps below each other by chance."""
    column_count = layout.column_count
    has_heading_per_column = header_rows and column_count > 3 and len(header_rows[-1]) > 0.8 * column_count
    filled_count = sum(map(len, body_rows))
    # A chart of crosses may be sparse.
    min_filled_share = 0.15 if has_heading_per_column else 0.45 if len(body_lines) > 2 else 0.7
    if filled_count < min_filled_share * column_count * len(body_rows):
        return False
    rows = header_rows + body_rows
    if column_count > 2 and 5 * sum(len(row) > 1 for row in rows) < 2 * len(rows):
        return False  # a flow chart
    labels = [row[0] for row in body_rows if 0 in row]
    marker_count = sum(label in BULLET_CHARACTERS or bool(LIST_MARKER_PATTERN.fullmatch(label + " "))
                       for label in labels)
    if column_count == 2 and 2 * marker_count >= len(labels):
        return False  # a list
    if len(body_lines) > 2 and (_hold_cells_several_numbers(body_lines, layout)
                                or not _are_entries_aligned(body_lines, layout)):
        return False
    word_counts = [[len(row[column].split()) for row in body_rows if column in row] for column in range(column_count)]
    if not all(word_counts) and not header_rows:
        return False  # a column without any entry
    return min(statistics.median(counts) for counts in word_counts if counts) <= 4


def _hold_cells_several_numbers(body_lines, layout):
    """Whether the gaps between some columns of numbers were not found, as below a label that runs across them."""
    crowded_line_count = 0
    for line in body_lines:
        columns = [layout.column_at((piece[0]["x0"] + piece[-1]["x1"]) / 2)
                   for piece in split_at_gaps(line) if all(is_amount(word["text"]) for word in piece)
                   and piece[0]["text"][0] != "("]  # "28 (65)", a number and its share, is one entry
        crowded_line_count += len(columns) > len(set(columns))
    return 3 * crowded_line_count > len(body_lines)


def _are_entries_aligned(body_lines, layout):
    """Whether most entries share an edge or the centre with others of their column.

    Chance gaps in prose and labels of a drawing do not.
    """
    spans_by_column: list[list] = [[] for _ in range(layout.column_count)]
    for line in body_lines:
        for piece in split_at_gaps(line):
            left, right = measure_span(piece)
            column = layout.column_at(left + 1)
            if column == layout.column_at(right - 1):
                spans_by_column[column].append((left, right))
    return sum(map(count_aligned_spans, spans_by_column)) >= 0.7 * sum(map(len, spans_by_column))


def _render_framed_table(header_rows, body_rows, column_count):
    """The Markdown of a framed table; as HTML when a title stands over several columns."""
    rows = [*header_rows, *({column: (column, text) for column, text in row.items()} for row in body_rows)]
    if not any(last > first for row in header_rows for first, (last, _text) in row.items()):
        return render_pipe_table(
            [[row.get(column, (column, ""))[1] for column in range(column_count)] for row in rows])
    cell_rows = []
    for row in rows:
        cells, column = [], 0
        while column < column_count:
            last, text = row.get(column, (column, ""))
            cells.append(TableCell(text, last - column + 1))
            column = last + 1
        cell_rows.append(cells)
    return render_html_table(cell_rows, len(header_rows))
