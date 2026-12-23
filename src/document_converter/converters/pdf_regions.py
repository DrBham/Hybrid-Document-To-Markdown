"""Reading regions of a PDF page: columns, and text that runs sideways or at an angle."""
import math
import statistics

from .pdf_text import _literal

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
