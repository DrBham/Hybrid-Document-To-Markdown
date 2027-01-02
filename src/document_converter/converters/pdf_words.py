"""The same words, lines and table cells as pdfplumber, several times faster.

pdfplumber goes through general text maps and compares every rule, crossing and character
with every other one. The results are the same; see tests/test_fast_pdf_objects.py.
"""
from bisect import bisect_left, bisect_right
from itertools import groupby
from operator import itemgetter

from . import fast_pdf_objects  # noqa: F401 - first: the package has no cipher library, and pdfplumber needs its stand-in
from pdfplumber import table as _table
from pdfplumber.utils.text import LIGATURES, chars_to_textmap

from pdfminer.glyphlist import glyphname2unicode

from .pdf_text import WORD_GAP_OPTIONS
# Signs of the fonts Mathematical Pi and Universal, which only have numbers as names.
glyphname2unicode.update({
    "H11001": "+", "H11002": "−", "H11003": "×", "H11004": "÷", "H11005": "=", "H11006": "±", "H11011": "~", "H11008": "≈",
    "H11021": "<", "H11022": ">", "H11032": "′", "H11034": "°", "H11349": "≤", "H11350": "≥", "H20849": "(", "H20850": ")",
    "H20851": "[", "H20852": "]", "H20853": "{", "H20854": "}", "H20841": "|", "H9004": "Δ", "H9251": "α", "H9252": "β",
    "H9253": "γ", "H9254": "δ", "H9255": "ε", "H9258": "θ", "H9260": "κ", "H9261": "λ", "H9262": "μ", "H9263": "ν",
    "H9264": "ξ", "H9266": "π", "H9267": "ρ", "H9268": "σ", "H9270": "τ", "H9273": "χ", "H9274": "ψ", "H9275": "ω",
    "H9278": "φ",
})
# The pieces of tall brackets have a place of their own in Unicode since; the old one shows as a box.
glyphname2unicode.update(zip((
    "parenlefttp parenleftex parenleftbt parenrighttp parenrightex parenrightbt bracketlefttp bracketleftex bracketleftbt bracketrighttp "
    "bracketrightex bracketrightbt bracelefttp braceleftmid braceleftbt braceex bracerighttp bracerightmid bracerightbt integralex "
    "registerserif copyrightserif trademarkserif registersans copyrightsans trademarksans").split(), "⎛⎜⎝⎞⎟⎠⎡⎢⎣⎤⎥⎦⎧⎨⎩⎪⎫⎬⎭⎮®©™®©™"))
_GAP = WORD_GAP_OPTIONS["x_tolerance_ratio"]
_UPRIGHT, _X0, _DOWN = itemgetter("upright"), itemgetter("x0"), itemgetter("top", "bottom")


def _levels(values, step=3):
    """The number of the line each position is on; a larger step than this many points starts a new line."""
    numbers, number, last = {}, 0, None
    for value in sorted(set(values)):
        if last is not None and value > last + step:
            number += 1
        numbers[value] = number
        last = value
    return numbers


def _group(chars, line_step=3):
    """The characters of each word."""
    found = []
    for upright, group in groupby(chars, _UPRIGHT):
        group = list(group)
        across, start, end = ("top", "x0", "x1") if upright else ("x0", "top", "bottom")
        levels = _levels([c[across] for c in group], line_step)
        rows = {}
        for c in group:
            rows.setdefault(levels.get(c[across], 0), []).append(c)
        for level in sorted(rows):
            word = []
            for c in sorted(rows[level], key=_X0 if upright else _DOWN):
                text = c["text"]
                if not text or text.isspace():
                    if word:
                        found.append(word)
                        word = []
                    if not text:
                        found.append([c])
                    continue
                first, position = c[start], c[across]
                if word:
                    gap, step = (_GAP * size, line_step) if upright else (3, _GAP * size)
                    if first < before or first > last + gap or abs(position - line) > step:
                        found.append(word)
                        word = []
                word.append(c)
                before, last, line, size = first, c[end], position, c["size"]
            if word:
                found.append(word)
    return found


def _word_text(word):
    return "".join([LIGATURES.get(c["text"], c["text"]) for c in word])


def text_words(chars, line_step=3):
    """``extract_words(**WORD_GAP_OPTIONS)`` of these characters."""
    found = []
    for word in _group(chars, line_step):
        first = word[0]
        x0, x1 = min([c["x0"] for c in word]), max([c["x1"] for c in word])
        top, bottom = min([c["top"] for c in word]), max([c["bottom"] for c in word])
        found.append({"text": _word_text(word), "x0": x0, "x1": x1, "top": top,
                      "doctop": top + (first["doctop"] - first["top"]), "bottom": bottom,
                      "upright": first["upright"], "height": bottom - top, "width": x1 - x0,
                      "direction": "ltr" if first["upright"] else "ttb"})
    return found


def text_lines(chars, line_step=3):
    """``extract_text_lines(layout=False, strip=False, **WORD_GAP_OPTIONS)`` of a page with these characters."""
    if any("\n" in c["text"] and not c["text"].isspace() for c in chars):
        return chars_to_textmap(chars, layout_bbox=(0, 0, 0, 0), **WORD_GAP_OPTIONS).extract_text_lines(strip=False)
    words = [(min([c["top"] for c in word]), word) for word in _group(chars, line_step)]
    levels = _levels([top for top, _word in words], line_step)
    found = []
    for _level, line in groupby(words, key=lambda entry: levels.get(entry[0], 0)):
        text, held = "", []
        for _top, word in line:
            if text:
                text += " "
            for c in word:
                letters = LIGATURES.get(c["text"], c["text"])
                text += letters
                if len(letters) == 1:
                    held.append(c)
                else:  # once for every letter, as in pdfplumber's text map
                    held += [c] * len(letters)
        if text.strip():
            found.append({"text": text, "x0": min([c["x0"] for c in held]), "top": min([c["top"] for c in held]),
                          "x1": max([c["x1"] for c in held]), "bottom": max([c["bottom"] for c in held]), "chars": held})
    return found


def _cell_text(chars):
    """``extract_text(**WORD_GAP_OPTIONS)`` of the characters in a cell."""
    turned = [c for c in chars if not c.get("upright", True)]
    if turned:
        from .pdf_regions import read_rotated_text
        chars = [c for c in chars if c.get("upright", True)]
        lines = read_rotated_text(turned, max(c["x1"] for c in turned) + 1, max(c["bottom"] for c in turned) + 1, raw=True)
        return "\n".join(filter(None, [_cell_text(chars) if chars else "", *lines]))
    words = [(min([c["top"] for c in word]), _word_text(word)) for word in _group(chars)]
    levels = _levels([top for top, _text in words])
    lines = {}
    for top, text in words:
        lines.setdefault(levels.get(top, 0), []).append(text)
    return "\n".join([" ".join(lines[level]) for level in sorted(lines)])


def cell_texts(chars, rows):
    """``Table.extract(**WORD_GAP_OPTIONS)`` for the rows of a table on a page with these characters."""
    placed = sorted([((c["top"] + c["bottom"]) / 2, number) for number, c in enumerate(chars)])
    heights = [y for y, _number in placed]
    found = []
    for row in rows:
        _x0, top, _x1, bottom = row.bbox
        numbers = sorted([n for _y, n in placed[bisect_left(heights, top):bisect_left(heights, bottom)]])
        held = [((chars[n]["x0"] + chars[n]["x1"]) / 2, (chars[n]["top"] + chars[n]["bottom"]) / 2, chars[n]) for n in numbers]
        texts = []
        for cell in row.cells:
            if cell is None:
                texts.append(None)
                continue
            x0, top, x1, bottom = cell
            inside = [c for x, y, c in held if x0 <= x < x1 and top <= y < bottom]
            texts.append(_cell_text(inside) if inside else "")
        found.append(texts)
    return found


def _crossings(edges, x_tolerance=1, y_tolerance=1):
    """pdfplumber's edges_to_intersections: only the horizontal rules beside a vertical one are compared."""
    across = sorted([e for e in edges if e["orientation"] == "h"], key=itemgetter("top", "x0"))
    tops = [e["top"] for e in across]
    found = {}
    for v in sorted([e for e in edges if e["orientation"] == "v"], key=itemgetter("x0", "top")):
        x, top, bottom = v["x0"], v["top"], v["bottom"]
        near = slice(bisect_left(tops, top - y_tolerance - 0.1), bisect_right(tops, bottom + y_tolerance + 0.1))
        for h in across[near]:
            y = h["top"]
            if (top <= y + y_tolerance and bottom >= y - y_tolerance
                    and x >= h["x0"] - x_tolerance and x <= h["x1"] + x_tolerance):
                sides = found.setdefault((x, y), {"v": [], "h": []})
                sides["v"].append(v)
                sides["h"].append(h)
    return found


def _cells(crossings):
    """pdfplumber's intersections_to_cells: the crossings are looked up by row and column."""
    box = itemgetter("x0", "top", "x1", "bottom")
    rules = {point: ({box(e) for e in sides["v"]}, {box(e) for e in sides["h"]}) for point, sides in crossings.items()}
    columns, rows = {}, {}
    for point in sorted(rules):
        columns.setdefault(point[0], []).append(point)
        rows.setdefault(point[1], []).append(point)
    found = []
    for x, column in columns.items():
        for number, (_x, y) in enumerate(column):
            down, along = rules[x, y]
            row = rows[y]
            right = None
            for below in column[number + 1:]:
                if down.isdisjoint(rules[below][0]):
                    continue
                if right is None:
                    right = [p for p in row[bisect_right(row, (x, y)):] if not along.isdisjoint(rules[p][1])]
                corner = next((
                    p[0] for p in right
                    if (sides := rules.get((p[0], below[1]))) is not None
                    and not sides[0].isdisjoint(rules[p][0]) and not sides[1].isdisjoint(rules[below][1])), None)
                if corner is not None:
                    found.append((x, y, corner, below[1]))
                    break
    return found


_table.edges_to_intersections, _table.intersections_to_cells = _crossings, _cells
