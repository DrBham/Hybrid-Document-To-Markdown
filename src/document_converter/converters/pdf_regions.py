"""Reading regions of a PDF page: columns, and text that runs sideways or at an angle."""
import math
import re
import statistics

from .pdf_text import escape_page_text
from .pdf_words import text_lines


def _side_lines(words):
    """The extent of each text line among these words: {line: [left, right, words, width of the words]}."""
    lines: dict[int, list] = {}
    for w in words:
        line = lines.setdefault(round((w["top"] + w["bottom"]) / 4), [w["x0"], w["x1"], 0, 0])
        line[:] = min(line[0], w["x0"]), max(line[1], w["x1"]), line[2] + 1, line[3] + w["x1"] - w["x0"]
    return lines


def _is_prose(lines):
    """Lines of running text fill their column; table cells, list numbers and labels do not."""
    if len(lines) < 5 or sum(line[2] for line in lines.values()) < 3 * len(lines):
        return False
    if sum(line[3] for line in lines.values()) < 0.6 * sum(line[1] - line[0] for line in lines.values()):
        return False  # wide gaps between short words: half of a table
    width = max(line[1] for line in lines.values()) - min(line[0] for line in lines.values())
    return 2 * sum(line[1] - line[0] >= 0.6 * width for line in lines.values()) >= len(lines)


def _is_amounts(words):
    """Most lines among these words hold nothing but numbers."""
    lines: dict[int, bool] = {}
    for w in words:
        line = round((w["top"] + w["bottom"]) / 4)
        lines[line] = lines.get(line, True) and bool(re.fullmatch(r"(?:Rp|[$\u20ac\u00a3@(])*\.?[-+]?\d[\d.,:/%xX)-]*", w["text"]))
    return 2 * sum(lines.values()) > len(lines)


def _edges(words, left, right):
    """Positions where many lines start after white space: the left edges of further columns."""
    rows: dict[int, list] = {}
    for w in words:
        rows.setdefault(round(w["bottom"] / 2), []).append(w)
    starts: dict[int, int] = {}
    for row in rows.values():
        row.sort(key=lambda w: w["x0"])
        for before, w in zip([None, *row], row):
            if before is None or w["x0"] - before["x1"] >= 0.4 * (w["bottom"] - w["top"]):
                starts[round(w["x0"])] = starts.get(round(w["x0"]), 0) + 1
    near = {x: starts.get(x - 1, 0) + n + starts.get(x + 1, 0) for x, n in starts.items()}
    margin = 0.12 * (right - left)
    found: list[int] = []
    for x in sorted(near, key=lambda x: (-near[x], x)):
        if near[x] < 6 or len(found) == 12:
            break
        if left + margin < x < right - margin and all(abs(x - other) > 3 for other in found):
            found.append(x)
    return found


def _bands(words, gutter, edge, top, bottom, word_space):
    """Cut the page where text crosses the gutter: (top, bottom, whether it holds two sides)."""
    rows: dict[int, list] = {}
    for w in words:
        rows.setdefault(round(w["top"] / 2), []).append(w)
    spans = []
    for row in rows.values():
        ends = [w["x1"] for w in row if w["x1"] <= gutter]
        starts = [w["x0"] for w in row if w["x0"] >= gutter]
        # A gap no wider than a few word spaces is ordinary prose that happens to break there,
        # unless the line goes on exactly at the edge of the next column.
        narrow = (ends and starts and min(starts) - max(ends) < word_space * 3
                  and (edge is None or abs(min(starts) - edge) > 1.6))
        if narrow or any(w["x0"] < gutter < w["x1"] for w in row):
            spans.append((min(w["top"] for w in row), max(w["bottom"] for w in row)))
    merged: list[list[float]] = []
    for start, end in sorted(spans):
        if merged and start <= merged[-1][1] + 2:
            merged[-1][1] = max(merged[-1][1], end)
        else:
            merged.append([start, end])
    bands, cursor = [], top
    for start, end in merged:
        if start > cursor:
            bands.append((cursor, start, True))
        bands.append((max(start, cursor), end, False))
        cursor = max(cursor, end)
    if cursor < bottom:
        bands.append((cursor, bottom, True))
    found: list[tuple[float, float, bool]] = []
    for start, end, split in bands:
        if split:
            inside = [w for w in words if start <= (w["top"] + w["bottom"]) / 2 < end and w["text"]]
            sides = [{round(w["top"]) for w in side} for side in (
                [w for w in inside if w["x1"] <= gutter], [w for w in inside if w["x0"] >= gutter])]
            # Lines above or below the other side (two signature blocks) are not beside it. A title is taller than its neighbour.
            split = all(sides) and all(sum(min(other) - 12 < y < max(other) + 12 for y in side) >= 3
                                       for side, other in (sides, sides[::-1]))
            # A column of ": value" belongs to the labels on its left.
            split = split and 2 * sum(w["text"][0] == ":" for w in inside if w["x0"] >= gutter) < len(sides[1])
        if found and not split and not found[-1][2]:
            found[-1] = (found[-1][0], end, False)
        else:
            found.append((start, end, split))
    return found


def _aligned(lines, edge):
    """Whether these lines start at the edge, or hang from numbers that stand there."""
    starts = [line[0] for line in lines.values()]
    at_edge = sum(abs(x - edge) <= 1.6 for x in starts)
    if 5 * at_edge >= 2 * len(starts):
        return True
    outside = sum(x < edge - 1.6 for x in starts)
    hanging = max((sum(abs(x - other) <= 1.6 for x in starts) for other in starts if other > edge + 1.6), default=0)
    return 7 * at_edge >= len(starts) and 10 * outside <= len(starts) and 5 * (at_edge + hanging) >= 3 * len(starts)


def _middle_gutter(words, left, right):
    """The x near the middle where the most text rows have a clear 5 pt gap with text close on either side."""
    rows: dict[int, list] = {}
    for word in words:
        rows.setdefault(round(word["top"] / 2), []).append(word)
    lo, hi = int(left + (right - left) * 0.35), int(left + (right - left) * 0.65)

    def span(first, last):
        """A bit for every position from first to last."""
        first, last = max(first - lo, 0), min(last, hi) - lo
        return (1 << last + 1) - (1 << first) if last >= first else 0

    scores = [0] * (hi - lo + 1)
    for row in rows.values():
        blocked = close = 0
        for w in row:
            x0, x1 = (min(right + 100, max(left - 100, x)) for x in (w["x0"], w["x1"]))
            blocked |= span(math.floor(x0 - 2.5) + 1, math.ceil(x1 + 2.5) - 1)
            close |= span(math.ceil(x1), math.floor(x1) + 30) | span(math.ceil(x0) - 30, math.floor(x0))
        clear = close & ~blocked
        while clear:
            scores[(clear & -clear).bit_length() - 1] += 1
            clear &= clear - 1
    best = max(scores)
    return _longest_run([lo + index for index, score in enumerate(scores) if score == best]) if best >= 8 else None


def _longest_run(positions):
    """The middle of the longest run of neighbouring positions; an average could land inside a column."""
    runs: list[list[int]] = []
    for x in positions:
        if runs and runs[-1][-1] == x - 1:
            runs[-1].append(x)
        else:
            runs.append([x])
    widest = max(runs, key=len)
    return (widest[0] + widest[-1]) / 2


def split_into_columns(words, left, right, top, bottom, depth=0):
    """Cut an area into boxes (left, right, top, bottom) in reading order.

    Every possible gutter is judged by the lines it keeps apart. Text across the best one
    cuts the area into bands; the bands and the columns inside them are cut again.
    """
    whole = [(left, right, top, bottom)]
    if depth > 5 or len(words) < 16 or right - left < 80:
        return whole
    spacings = []
    rows: dict[int, list] = {}
    for w in words:
        rows.setdefault(round(w["top"] / 2), []).append(w)
    for row in rows.values():
        row = sorted(row, key=lambda w: w["x0"])
        spacings += [b["x0"] - a["x1"] for a, b in zip(row, row[1:]) if 0 < b["x0"] - a["x1"] < 8]
    word_space = statistics.median(spacings) if spacings else 3.0

    choices = []
    for edge in _edges(words, left, right):
        crossing = {x: sum(w["x0"] < x < w["x1"] for w in words) for x in range(edge - 10, edge)}
        fewest = min(crossing.values())
        choices.append((_longest_run([x for x in crossing if crossing[x] == fewest]), edge))
    middle = _middle_gutter(words, left, right)
    if middle is not None:
        choices.append((middle, None))
    scored = []
    for gutter, edge in choices:
        bands = _bands(words, gutter, edge, top, bottom, word_space)
        kept = 0
        for start, end, split in bands:
            if not split:
                continue
            inside = [w for w in words if start <= (w["top"] + w["bottom"]) / 2 < end and w["text"]]
            before, after = (_side_lines([w for w in inside if keep(w)]) for keep in (
                lambda w: w["x1"] <= gutter, lambda w: w["x0"] >= gutter))
            if edge is not None or depth:
                if not ((edge is None or _aligned(after, edge)) and _is_prose(before) and _is_prose(after)):
                    continue
            elif _is_amounts(w for w in inside if w["x0"] >= gutter) and not _is_amounts(w for w in inside if w["x1"] <= gutter):
                continue  # the prices of a receipt belong to the lines beside them
            kept += min(len(before), len(after))
        if kept:
            scored.append((kept, gutter, bands))
    if not scored:
        return whole
    kept, gutter, bands = max(scored, key=lambda choice: choice[0])
    # The numbers of a list stand apart from its text: cut in front of them.
    _kept, gutter, bands = min((choice for choice in scored if choice[0] >= 0.7 * kept and gutter - 45 < choice[1] <= gutter),
                               key=lambda choice: choice[1])
    boxes = []
    for start, end, split in bands:
        inside = [w for w in words if start <= (w["top"] + w["bottom"]) / 2 < end]
        if split:
            for x0, x1 in ((left, gutter), (gutter, right)):
                side = [w for w in inside if x0 <= (w["x0"] + w["x1"]) / 2 < x1]
                boxes += split_into_columns(side, x0, x1, start, end, depth + 1)
        elif len(bands) > 1:
            boxes += split_into_columns(inside, left, right, start, end, depth + 1)
        else:
            return whole
    return boxes


def find_margin_line_numbers(words, width, height):
    """The counters 5, 10, 15... that a patent prints between its two columns."""
    stacks: dict[int, list] = {}
    for w in words:
        middle = (w["x0"] + w["x1"]) / 2
        if w["text"].isdecimal() and len(w["text"]) < 4 and 0.35 * width < middle < 0.65 * width:
            stacks.setdefault(round(w["x1"] / 8), []).append(w)
    for key, stack in stacks.items():
        stack = sorted(stack + stacks.get(key + 1, []), key=lambda w: w["top"])
        steps = [int(b["text"]) - int(a["text"]) for a, b in zip(stack, stack[1:])]
        if (len(stack) >= 6 and stack[-1]["bottom"] - stack[0]["top"] > 0.4 * height
                and int(stack[0]["text"]) % 5 == 0 and all(step in (5, 10) for step in steps)):
            return stack
    return []


def is_text_in_columns(words, bbox):
    """Whether a suspected table is running text in columns: long stretches of close lines on every side."""
    x0, top, x1, bottom = bbox
    words = [w for w in words if x0 <= (w["x0"] + w["x1"]) / 2 <= x1 and top <= (w["top"] + w["bottom"]) / 2 <= bottom]
    boxes = split_into_columns(words, x0 - 1, x1 + 1, top - 1, bottom + 1)
    running = 0
    for left, right, start, end in boxes:
        lines: dict[int, list] = {}
        for w in words:
            if left <= (w["x0"] + w["x1"]) / 2 < right and start <= (w["top"] + w["bottom"]) / 2 < end:
                lines.setdefault(round(w["bottom"]), []).append(w)
        if len(lines) < 8 or right - left > 0.7 * (x1 - x0):
            continue
        levels = sorted(lines)
        height = statistics.median(w["bottom"] - w["top"] for line in lines.values() for w in line)
        close = sum(below - above < 1.6 * height for above, below in zip(levels, levels[1:]))
        running += 5 * close >= 4 * (len(levels) - 1) and sum(map(len, lines.values())) >= 3 * len(lines)
    return running >= 2


def crosses_text_columns(words, bbox, prose=True):
    """Whether a suspected table only joins lines of two columns (of ``prose``) that run on above and below it."""
    from .pdf_tables import is_prose_between_rules, group_words_into_rows

    x0, top, x1, bottom = bbox
    inside = [w for w in words if x0 <= (w["x0"] + w["x1"]) / 2 <= x1 and top <= (w["top"] + w["bottom"]) / 2 <= bottom]
    reach = 15 * statistics.median(w["bottom"] - w["top"] for w in inside)
    near = [w for w in words if top - reach < (w["top"] + w["bottom"]) / 2 < bottom + reach]
    left, right = min(w["x0"] for w in near) - 1, max(w["x1"] for w in near) + 1
    sides = [box for box in split_into_columns(near, left, right, top - reach, bottom + reach)
             if box[2] <= top and bottom <= box[3] and box[1] - box[0] < 0.7 * (right - left) and box[0] < x1 and x0 < box[1]]
    around = [group_words_into_rows([w for w in near if a <= (w["x0"] + w["x1"]) / 2 < b and not top <= (w["top"] + w["bottom"]) / 2 <= bottom])
              for a, b, *_rest in sides]
    if not prose:
        return sum(len(lines) >= 5 for lines in around) > 1
    if len(sides) < 2 or not all(is_prose_between_rules(lines, lines and max(line[-1]["x1"] for line in lines) - min(
            line[0]["x0"] for line in lines)) for lines in around):
        return False
    rows = [{sum(box[0] <= (w["x0"] + w["x1"]) / 2 for box in sides) for w in row} for row in group_words_into_rows(inside)]
    return sum(len(row) > 1 for row in rows) < 0.8 * len(rows)  # a real table has cells on both sides


def is_slanted(char):
    a, b = abs(char["matrix"][0]), abs(char["matrix"][1])
    return min(a, b) > 0.2 * max(a, b)


def page_rotation(chars):
    """Degrees by which to turn a page clockwise so that most of its text stands upright."""
    turns = {90: 0, 180: 0, 270: 0}
    inked = [c for c in chars if c["text"].strip()]
    for c in inked:
        a, b = c["matrix"][0], c["matrix"][1]
        if abs(a) < 0.01 * abs(b):
            turns[90 if b > 0 else 270] += 1
        elif a < 0 and abs(b) < 0.01 * abs(a) and c["matrix"][3] < 0:
            turns[180] += 1
    turn = max(turns, key=turns.get)
    return turn if 2 * turns[turn] > len(inked) else 0


def rotate_box_back(bbox, turn, width, height):
    """A box of a turned page on the page as it was, which is ``width`` by ``height``."""
    x0, top, x1, bottom = bbox
    if turn == 90:
        return top, height - x1, bottom, height - x0
    if turn == 180:
        return width - x1, height - bottom, width - x0, height - top
    return width - bottom, x0, width - top, x1


def read_rotated_text(chars, width, height, raw=False):
    """Read rotated characters along their own direction; each char's matrix decides."""
    directions: dict[str, list] = {}
    slanted: list[str] = []
    before = None
    for c in chars:
        a, b = c["matrix"][0], c["matrix"][1]
        if is_slanted(c):  # slanted labels cross each other's rows: keep the order they were drawn in
            gap = math.inf
            if before is not None and abs(before["matrix"][0] * b - before["matrix"][1] * a) < 0.05 * (a * a + b * b):
                gap = math.dist(before["matrix"][4:], c["matrix"][4:]) - before.get("adv", 0) * math.hypot(a, b)
            if gap < 2 * c["size"]:
                slanted[-1] += (" " if gap > 0.15 * c["size"] else "") + c["text"]
            else:
                slanted.append(c["text"])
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
        directions.setdefault("down" if b < 0 else "up" if b > 0 else "back", []).append(
            {**c, "x0": along[0], "x1": along[1], "top": across[0], "bottom": across[1],
             "doctop": across[0], "upright": True, "size": across[1] - across[0], "width": along[1] - along[0]})
    lines = [line["text"] for group in directions.values() for line in text_lines(group)]
    return [line if raw else escape_page_text(line) for line in (" ".join(text.split()) for text in lines + slanted) if line]
