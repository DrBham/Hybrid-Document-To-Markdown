"""Regions of a PDF page: its columns of text, and text that runs sideways or at an angle.

``split_into_columns`` gives ``pdf_converter`` the boxes of a page in reading order; the other functions tell
running text in columns from tables, and read turned pages and turned text. Words are the dicts of
``pdf_words.text_words``.
"""
from bisect import bisect_left
import math
import re
import statistics
from typing import NamedTuple

from .pdf_table_parts import group_words_into_rows, is_prose_between_rules
from .pdf_text import escape_page_text
from .pdf_words import text_lines

_AMOUNT_PATTERN = re.compile(r"(?:Rp|[$\u20ac\u00a3@(])*\.?[-+]?\d[\d.,:/%xX)-]*")


class _LineExtent(NamedTuple):
    left: float
    right: float
    word_count: int
    words_width: float  # without the gaps between the words


def _measure_lines(words):
    """The extent of each text line among these words."""
    extents: dict[int, tuple] = {}
    for word in words:
        line = round((word["top"] + word["bottom"]) / 4)
        left, right, word_count, words_width = extents.get(line, (word["x0"], word["x1"], 0, 0))
        extents[line] = (min(left, word["x0"]), max(right, word["x1"]), word_count + 1,
                         words_width + word["x1"] - word["x0"])
    return [_LineExtent(*extent) for extent in extents.values()]


def _is_prose(lines):
    """Whether lines fill their column as running text does; table cells, list numbers and labels do not."""
    if len(lines) < 5 or sum(line.word_count for line in lines) < 3 * len(lines):
        return False
    if sum(line.words_width for line in lines) < 0.6 * sum(line.right - line.left for line in lines):
        return False  # wide gaps between short words: half of a table
    column_width = max(line.right for line in lines) - min(line.left for line in lines)
    return 2 * sum(line.right - line.left >= 0.6 * column_width for line in lines) >= len(lines)


def _is_mostly_amounts(words):
    """Whether most lines among these words hold nothing but numbers."""
    has_only_numbers: dict[int, bool] = {}  # by line
    for word in words:
        line = round((word["top"] + word["bottom"]) / 4)
        has_only_numbers[line] = has_only_numbers.get(line, True) and bool(_AMOUNT_PATTERN.fullmatch(word["text"]))
    return 2 * sum(has_only_numbers.values()) > len(has_only_numbers)


def _middle_height(word):
    return (word["top"] + word["bottom"]) / 2


def _group_into_rows(words, edge="top"):
    """The words in rows: those of a row have the same top (or other ``edge``), rounded to 2 points."""
    rows: dict[int, list] = {}
    for word in words:
        rows.setdefault(round(word[edge] / 2), []).append(word)
    return list(rows.values())


def _find_column_edges(words, left, right):
    """Positions where many lines start after white space: the left edges of further columns, at most 12."""
    start_count: dict[int, int] = {}  # {x: how many stretches of text start there}
    for row in _group_into_rows(words, "bottom"):
        row.sort(key=lambda word: word["x0"])
        for previous, word in zip([None, *row], row):
            if previous is None or word["x0"] - previous["x1"] >= 0.4 * (word["bottom"] - word["top"]):
                x = round(word["x0"])
                start_count[x] = start_count.get(x, 0) + 1
    nearby_count = {x: start_count.get(x - 1, 0) + count + start_count.get(x + 1, 0)
                    for x, count in start_count.items()}
    margin = 0.12 * (right - left)
    edges: list[int] = []
    for x in sorted(nearby_count, key=lambda x: (-nearby_count[x], x)):
        if nearby_count[x] < 6 or len(edges) == 12:
            break
        if left + margin < x < right - margin and all(abs(x - edge) > 3 for edge in edges):
            edges.append(x)
    return edges


def _find_crossing_rows(rows, gutter, edge, word_space):
    """The stretches of the page (top, bottom) whose text crosses the gutter, from top to bottom."""
    stretches = []
    for row in rows:
        left_ends = [word["x1"] for word in row if word["x1"] <= gutter]
        right_starts = [word["x0"] for word in row if word["x0"] >= gutter]
        # A gap no wider than a few word spaces is ordinary prose that happens to break there,
        # unless the line goes on exactly at the edge of the next column.
        is_word_space = (left_ends and right_starts and min(right_starts) - max(left_ends) < word_space * 3
                         and (edge is None or abs(min(right_starts) - edge) > 1.6))
        if is_word_space or any(word["x0"] < gutter < word["x1"] for word in row):
            stretches.append((min(word["top"] for word in row), max(word["bottom"] for word in row)))
    merged: list[list[float]] = []
    for start, end in sorted(stretches):
        if merged and start <= merged[-1][1] + 2:
            merged[-1][1] = max(merged[-1][1], end)
        else:
            merged.append([start, end])
    return merged


def _has_two_columns(band_words, gutter):
    """Whether the text of a band stands in two columns beside the gutter."""
    band_words = [word for word in band_words if word["text"]]
    right_words = [word for word in band_words if word["x0"] >= gutter]
    left_tops = {round(word["top"]) for word in band_words if word["x1"] <= gutter}
    right_tops = {round(word["top"]) for word in right_words}
    if not left_tops or not right_tops:
        return False
    # Lines above or below the other side (two signature blocks) are not beside it.
    # A title is taller than its neighbour.
    for tops, other_tops in ((left_tops, right_tops), (right_tops, left_tops)):
        first, last = min(other_tops) - 12, max(other_tops) + 12
        if sum(first < y < last for y in tops) < 3:
            return False
    # A column of ": value" belongs to the labels on its left.
    return 2 * sum(word["text"][0] == ":" for word in right_words) < len(right_tops)


def _split_into_bands(words, rows, gutter, edge, top, bottom, word_space):
    """Cut an area where text crosses the gutter: (top, bottom, whether the band holds two columns).

    ``words`` go by ``_middle_height``, and ``rows`` are the same words in rows.
    """
    def has_two_columns(start, end):
        first, last = (bisect_left(words, height, key=_middle_height) for height in (start, end))
        return _has_two_columns(words[first:last], gutter)

    bands, band_top = [], top
    for start, end in _find_crossing_rows(rows, gutter, edge, word_space):
        if start > band_top:
            bands.append((band_top, start, has_two_columns(band_top, start)))
        bands.append((max(start, band_top), end, False))
        band_top = max(band_top, end)
    if band_top < bottom:
        bands.append((band_top, bottom, has_two_columns(band_top, bottom)))
    joined: list[tuple[float, float, bool]] = []  # neighbours without columns are one band
    for start, end, has_columns in bands:
        if joined and not has_columns and not joined[-1][2]:
            joined[-1] = (joined[-1][0], end, False)
        else:
            joined.append((start, end, has_columns))
    return joined


def _are_lines_at_edge(lines, edge):
    """Whether these lines start at the edge of a column, or hang from numbers that stand there."""
    starts = [line.left for line in lines]
    at_edge_count = sum(abs(x - edge) <= 1.6 for x in starts)
    if 5 * at_edge_count >= 2 * len(starts):
        return True
    outside_count = sum(x < edge - 1.6 for x in starts)
    hanging_count = max((sum(abs(x - other) <= 1.6 for x in starts) for other in starts if other > edge + 1.6),
                        default=0)
    return (7 * at_edge_count >= len(starts) and 10 * outside_count <= len(starts)
            and 5 * (at_edge_count + hanging_count) >= 3 * len(starts))


def _find_middle_gutter(rows, left, right):
    """The x near the middle where the most text rows have a clear 5 pt gap with text close on either side, or None.

    At least 8 rows must have that gap. Each row is a number with a bit for every whole x: that is much faster
    than to look at each x of each row.
    """
    first_x, last_x = int(left + (right - left) * 0.35), int(left + (right - left) * 0.65)

    def mark(start, end):
        """A bit for every position from start to end."""
        start, end = max(start - first_x, 0), min(end, last_x) - first_x
        return (1 << end + 1) - (1 << start) if end >= start else 0

    row_count_by_index = [0] * (last_x - first_x + 1)
    for row in rows:
        blocked = close_to_text = 0
        for word in row:
            x0, x1 = (min(right + 100, max(left - 100, x)) for x in (word["x0"], word["x1"]))
            blocked |= mark(math.floor(x0 - 2.5) + 1, math.ceil(x1 + 2.5) - 1)
            close_to_text |= mark(math.ceil(x1), math.floor(x1) + 30) | mark(math.ceil(x0) - 30, math.floor(x0))
        clear = close_to_text & ~blocked
        while clear:
            lowest_bit = clear & -clear
            row_count_by_index[lowest_bit.bit_length() - 1] += 1
            clear &= clear - 1
    most_rows = max(row_count_by_index)
    if most_rows < 8:
        return None
    return _find_middle_of_longest_run(
        [first_x + index for index, row_count in enumerate(row_count_by_index) if row_count == most_rows])


def _find_middle_of_longest_run(positions):
    """The middle of the longest run of neighbouring positions; an average could land inside a column."""
    runs: list[list[int]] = []
    for x in positions:
        if runs and runs[-1][-1] == x - 1:
            runs[-1].append(x)
        else:
            runs.append([x])
    longest = max(runs, key=len)
    return (longest[0] + longest[-1]) / 2


def _measure_word_space(rows):
    """The usual gap between two words of a line."""
    gaps = []
    for row in rows:
        row = sorted(row, key=lambda word: word["x0"])
        gaps += [word["x0"] - previous["x1"] for previous, word in zip(row, row[1:])
                 if 0 < word["x0"] - previous["x1"] < 8]
    return statistics.median(gaps) if gaps else 3.0


def _find_gutter_candidates(words, rows, left, right):
    """Places where a gutter can be: (x, left edge of the column behind it, or None for the one near the middle)."""
    candidates = []
    for edge in _find_column_edges(words, left, right):
        nearby_spans = [(word["x0"], word["x1"]) for word in words if word["x0"] < edge and word["x1"] > edge - 10]
        crossing_count = {x: sum(x0 < x < x1 for x0, x1 in nearby_spans) for x in range(edge - 10, edge)}
        fewest = min(crossing_count.values())
        gutter = _find_middle_of_longest_run([x for x, count in crossing_count.items() if count == fewest])
        candidates.append((gutter, edge))
    middle = _find_middle_gutter(rows, left, right)
    if middle is not None:
        candidates.append((middle, None))
    return candidates


def _count_separated_lines(words, bands, gutter, edge, is_inner_area):
    """How many lines a gutter keeps apart in the bands where the text on both sides looks like a column."""
    line_count = 0
    for top, bottom, has_columns in bands:
        if not has_columns:
            continue
        band_words = [word for word in words if top <= (word["top"] + word["bottom"]) / 2 < bottom and word["text"]]
        left_words = [word for word in band_words if word["x1"] <= gutter]
        right_words = [word for word in band_words if word["x0"] >= gutter]
        left_lines, right_lines = _measure_lines(left_words), _measure_lines(right_words)
        if edge is not None or is_inner_area:
            starts_at_edge = edge is None or _are_lines_at_edge(right_lines, edge)
            if not (starts_at_edge and _is_prose(left_lines) and _is_prose(right_lines)):
                continue
        elif _is_mostly_amounts(right_words) and not _is_mostly_amounts(left_words):
            continue  # the prices of a receipt belong to the lines beside them
        line_count += min(len(left_lines), len(right_lines))
    return line_count


def split_into_columns(words, left, right, top, bottom, depth=0):
    """Cut an area into boxes (left, right, top, bottom) in reading order.

    Every possible gutter is judged by the lines it keeps apart. Text across the best one
    cuts the area into bands; the bands and the columns inside them are cut again.
    """
    whole_area = [(left, right, top, bottom)]
    if depth > 5 or len(words) < 16 or right - left < 80:
        return whole_area
    rows, words_by_height = _group_into_rows(words), sorted(words, key=_middle_height)
    word_space = _measure_word_space(rows)
    choices = []
    for gutter, edge in _find_gutter_candidates(words, rows, left, right):
        bands = _split_into_bands(words_by_height, rows, gutter, edge, top, bottom, word_space)
        line_count = _count_separated_lines(words, bands, gutter, edge, is_inner_area=depth > 0)
        if line_count:
            choices.append((line_count, gutter, bands))
    if not choices:
        return whole_area
    most_lines, best_gutter, _bands = max(choices, key=lambda choice: choice[0])
    # The numbers of a list stand apart from its text: cut in front of them.
    _line_count, gutter, bands = min(
        (choice for choice in choices if choice[0] >= 0.7 * most_lines and best_gutter - 45 < choice[1] <= best_gutter),
        key=lambda choice: choice[1])
    boxes = []
    for start, end, has_columns in bands:
        band_words = [word for word in words if start <= (word["top"] + word["bottom"]) / 2 < end]
        if has_columns:
            for x0, x1 in ((left, gutter), (gutter, right)):
                column_words = [word for word in band_words if x0 <= (word["x0"] + word["x1"]) / 2 < x1]
                boxes += split_into_columns(column_words, x0, x1, start, end, depth + 1)
        elif len(bands) > 1:
            boxes += split_into_columns(band_words, left, right, start, end, depth + 1)
        else:
            return whole_area
    return boxes


def find_margin_line_numbers(words, width, height):
    """The counters 5, 10, 15... that a patent prints between its two columns."""
    stacks: dict[int, list] = {}  # numbers near the middle, by their right edge
    for word in words:
        middle = (word["x0"] + word["x1"]) / 2
        if word["text"].isdecimal() and len(word["text"]) < 4 and 0.35 * width < middle < 0.65 * width:
            stacks.setdefault(round(word["x1"] / 8), []).append(word)
    for right_edge, stack in stacks.items():
        stack = sorted(stack + stacks.get(right_edge + 1, []), key=lambda word: word["top"])
        steps = [int(lower["text"]) - int(upper["text"]) for upper, lower in zip(stack, stack[1:])]
        if (len(stack) >= 6 and stack[-1]["bottom"] - stack[0]["top"] > 0.4 * height
                and int(stack[0]["text"]) % 5 == 0 and all(step in (5, 10) for step in steps)):
            return stack
    return []


def is_text_in_columns(words, bbox):
    """Whether a suspected table is running text in columns: long stretches of close lines on every side."""
    x0, top, x1, bottom = bbox
    words = [word for word in words if x0 <= (word["x0"] + word["x1"]) / 2 <= x1
             and top <= (word["top"] + word["bottom"]) / 2 <= bottom]
    running_text_count = 0
    for left, right, start, end in split_into_columns(words, x0 - 1, x1 + 1, top - 1, bottom + 1):
        lines: dict[int, list] = {}  # by the bottom of the words
        for word in words:
            if left <= (word["x0"] + word["x1"]) / 2 < right and start <= (word["top"] + word["bottom"]) / 2 < end:
                lines.setdefault(round(word["bottom"]), []).append(word)
        if len(lines) < 8 or right - left > 0.7 * (x1 - x0):
            continue
        levels = sorted(lines)
        height = statistics.median(word["bottom"] - word["top"] for line in lines.values() for word in line)
        close_count = sum(lower - upper < 1.6 * height for upper, lower in zip(levels, levels[1:]))
        word_count = sum(any(char.isalpha() for char in word["text"]) for line in lines.values() for word in line)
        running_text_count += 5 * close_count >= 4 * (len(levels) - 1) and word_count >= 3 * len(lines)
    return running_text_count >= 2


def crosses_text_columns(words, bbox, needs_prose=True):
    """Whether a suspected table only joins lines of two text columns that run on above and below it.

    With ``needs_prose`` the text around it must be running text, else five lines on each side are enough.
    """
    x0, top, x1, bottom = bbox
    table_words = [word for word in words if x0 <= (word["x0"] + word["x1"]) / 2 <= x1
                   and top <= (word["top"] + word["bottom"]) / 2 <= bottom]
    reach = 15 * statistics.median(word["bottom"] - word["top"] for word in table_words)
    nearby_words = [word for word in words if top - reach < (word["top"] + word["bottom"]) / 2 < bottom + reach]
    left, right = min(word["x0"] for word in nearby_words) - 1, max(word["x1"] for word in nearby_words) + 1
    columns = [(column_left, column_right) for column_left, column_right, column_top, column_bottom
               in split_into_columns(nearby_words, left, right, top - reach, bottom + reach)
               if column_top <= top and bottom <= column_bottom and column_right - column_left < 0.7 * (right - left)
               and column_left < x1 and x0 < column_right]
    outer_words = [word for word in nearby_words if not top <= (word["top"] + word["bottom"]) / 2 <= bottom]
    lines_by_column = [
        group_words_into_rows([word for word in outer_words
                               if column_left <= (word["x0"] + word["x1"]) / 2 < column_right])
        for column_left, column_right in columns]
    if not needs_prose:
        return sum(len(lines) >= 5 for lines in lines_by_column) > 1
    if len(columns) < 2 or not all(is_prose_between_rules(lines, _measure_width(lines)) for lines in lines_by_column):
        return False
    filled_columns_by_row = [
        {sum(column_left <= (word["x0"] + word["x1"]) / 2 for column_left, _right in columns) for word in row}
        for row in group_words_into_rows(table_words)]
    # A real table has cells on both sides.
    return sum(len(filled) > 1 for filled in filled_columns_by_row) < 0.8 * len(filled_columns_by_row)


def _measure_width(lines):
    """The distance from the left end of these lines to their right end."""
    return max(line[-1]["x1"] for line in lines) - min(line[0]["x0"] for line in lines) if lines else 0


def is_slanted(char):
    """Whether a character stands at an angle, neither upright nor sideways."""
    horizontal, vertical = abs(char["matrix"][0]), abs(char["matrix"][1])
    return min(horizontal, vertical) > 0.2 * max(horizontal, vertical)


def page_rotation(chars):
    """Degrees by which to turn a page clockwise so that most of its text stands upright."""
    count_by_turn = {90: 0, 180: 0, 270: 0}
    visible_chars = [char for char in chars if char["text"].strip()]
    for char in visible_chars:
        direction_x, direction_y = char["matrix"][0], char["matrix"][1]  # in which the text runs
        if abs(direction_x) < 0.01 * abs(direction_y):
            count_by_turn[90 if direction_y > 0 else 270] += 1
        elif direction_x < 0 and abs(direction_y) < 0.01 * abs(direction_x) and char["matrix"][3] < 0:
            count_by_turn[180] += 1
    turn = max(count_by_turn, key=count_by_turn.get)
    return turn if 2 * count_by_turn[turn] > len(visible_chars) else 0


def rotate_box_back(bbox, turn, width, height):
    """A box of a turned page on the page as it was, which is ``width`` by ``height``."""
    x0, top, x1, bottom = bbox
    if turn == 90:
        return top, height - x1, bottom, height - x0
    if turn == 180:
        return width - x1, height - bottom, width - x0, height - top
    return width - bottom, x0, width - top, x1


def read_rotated_text(chars, width, height, raw=False):
    """The lines of rotated characters, each read along its own direction; escaped for Markdown unless ``raw``."""
    straight, slanted = [], []
    for char in chars:
        (slanted if is_slanted(char) else straight).append(char)
    texts = [line["text"] for group in _turn_upright(straight, width, height) for line in text_lines(group)]
    lines = [" ".join(text.split()) for text in texts + _join_slanted_chars(slanted)]
    return [line if raw else escape_page_text(line) for line in lines if line]


def _turn_upright(chars, width, height):
    """Copies of sideways and upside-down characters with the places they have when the page is turned, by direction."""
    chars_by_direction: dict[str, list] = {}
    for char in chars:
        direction_x, direction_y = char["matrix"][0], char["matrix"][1]
        if direction_y < 0:
            direction = "down"
            along, across = (char["top"], char["bottom"]), (width - char["x1"], width - char["x0"])
        elif direction_y > 0:
            direction = "up"
            along, across = (height - char["bottom"], height - char["top"]), (char["x0"], char["x1"])
        elif direction_x < 0:
            direction = "upside down"
            along, across = (width - char["x1"], width - char["x0"]), (height - char["bottom"], height - char["top"])
        else:
            continue
        (start, end), (top, bottom) = along, across
        chars_by_direction.setdefault(direction, []).append(
            {**char, "x0": start, "x1": end, "top": top, "bottom": bottom, "doctop": top, "upright": True,
             "size": bottom - top, "width": end - start})
    return chars_by_direction.values()


def _join_slanted_chars(chars):
    """The texts of slanted labels. They cross each other's rows, so the order in which they were drawn is kept."""
    texts: list[str] = []
    previous = None
    for char in chars:
        x, y = char["matrix"][0], char["matrix"][1]  # the direction in which the text runs, as long as its scale
        gap = math.inf
        if previous is not None:
            previous_x, previous_y = previous["matrix"][0], previous["matrix"][1]
            has_same_angle = abs(previous_x * y - previous_y * x) < 0.05 * (x * x + y * y)
            if has_same_angle:
                gap = math.dist(previous["matrix"][4:], char["matrix"][4:]) - previous.get("adv", 0) * math.hypot(x, y)
        if gap < 2 * char["size"]:
            texts[-1] += (" " if gap > 0.15 * char["size"] else "") + char["text"]
        else:
            texts.append(char["text"])
        previous = char
    return texts
