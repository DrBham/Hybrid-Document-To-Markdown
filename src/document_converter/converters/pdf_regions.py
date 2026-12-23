"""Reading regions of a PDF page: columns, and text that runs sideways or at an angle."""
import math
import statistics

from .pdf_text import _literal


def _side_lines(words):
    """The extent of each text line among these words: {line: [left, right, words]}."""
    lines: dict[int, list] = {}
    for w in words:
        line = lines.setdefault(round((w["top"] + w["bottom"]) / 4), [w["x0"], w["x1"], 0])
        line[0], line[1], line[2] = min(line[0], w["x0"]), max(line[1], w["x1"]), line[2] + 1
    return lines


def _is_prose(lines):
    """Lines of running text fill their column; table cells, list numbers and labels do not."""
    if len(lines) < 5 or sum(line[2] for line in lines.values()) < 3 * len(lines):
        return False
    width = max(line[1] for line in lines.values()) - min(line[0] for line in lines.values())
    return 2 * sum(line[1] - line[0] >= 0.6 * width for line in lines.values()) >= len(lines)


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
            split = all(len({round(w["top"]) for w in side}) >= 3 for side in (
                [w for w in inside if w["x1"] <= gutter], [w for w in inside if w["x0"] >= gutter]))
        if found and not split and not found[-1][2]:
            found[-1] = (found[-1][0], end, False)
        else:
            found.append((start, end, split))
    return found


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


def _column_boxes(words, left, right, top, bottom, depth=0):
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
    best, score = None, 0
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
                aligned = edge is None or 5 * sum(abs(line[0] - edge) <= 1.6 for line in after.values()) >= 2 * len(after)
                if not (aligned and _is_prose(before) and _is_prose(after)):
                    continue
            kept += min(len(before), len(after))
        if kept > score:
            best, score = (gutter, bands), kept
    if best is None:
        return whole
    gutter, bands = best
    boxes = []
    for start, end, split in bands:
        inside = [w for w in words if start <= (w["top"] + w["bottom"]) / 2 < end]
        if split:
            for x0, x1 in ((left, gutter), (gutter, right)):
                side = [w for w in inside if x0 <= (w["x0"] + w["x1"]) / 2 < x1]
                boxes += _column_boxes(side, x0, x1, start, end, depth + 1)
        elif len(bands) > 1:
            boxes += _column_boxes(inside, left, right, start, end, depth + 1)
        else:
            return whole
    return boxes


def _slanted(char):
    a, b = abs(char["matrix"][0]), abs(char["matrix"][1])
    return min(a, b) > 0.2 * max(a, b)


def _rotated_lines(chars, width, height):
    """Rebuild reading lines when a page shows its text sideways or upside down."""
    chars = [c for c in chars if c.get("text", "")]
    if not chars or sum(1 for c in chars if c.get("upright", True)) >= len(chars) / 2:
        return None
    return _sideways_lines(chars, width, height)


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
