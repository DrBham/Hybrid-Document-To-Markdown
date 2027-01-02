"""The same words, lines and table cells as pdfplumber, several times faster.

pdfplumber goes through general text maps and compares every rule, crossing and character
with every other one. The results are the same; see tests/test_fast_pdf_objects.py.
``chars`` are always the character dicts of pdfplumber. The loops over them run for every character
of a PDF: a call more in them is noticed.
"""
from bisect import bisect_left, bisect_right
from itertools import groupby
from operator import itemgetter

# First: the package has no cipher library, and pdfplumber needs its stand-in.
from . import fast_pdf_objects  # noqa: F401
from pdfplumber import table as _table
from pdfplumber.utils.text import LIGATURES, chars_to_textmap

from pdfminer.glyphlist import glyphname2unicode

from .pdf_text import WORD_GAP_OPTIONS

# Signs of the fonts Mathematical Pi and Universal, which only have numbers as names.
glyphname2unicode.update({
    "H11001": "+", "H11002": "−", "H11003": "×", "H11004": "÷", "H11005": "=", "H11006": "±", "H11011": "~",
    "H11008": "≈", "H11021": "<", "H11022": ">", "H11032": "′", "H11034": "°", "H11349": "≤", "H11350": "≥",
    "H20849": "(", "H20850": ")", "H20851": "[", "H20852": "]", "H20853": "{", "H20854": "}", "H20841": "|",
    "H9004": "Δ", "H9251": "α", "H9252": "β", "H9253": "γ", "H9254": "δ", "H9255": "ε", "H9258": "θ", "H9260": "κ",
    "H9261": "λ", "H9262": "μ", "H9263": "ν", "H9264": "ξ", "H9266": "π", "H9267": "ρ", "H9268": "σ", "H9270": "τ",
    "H9273": "χ", "H9274": "ψ", "H9275": "ω", "H9278": "φ",
})
# pdfminer gives the pieces of tall brackets code points for private use, which show as a box; Unicode has real ones.
_BRACKET_PIECE_NAMES = (
    "parenlefttp parenleftex parenleftbt parenrighttp parenrightex parenrightbt "
    "bracketlefttp bracketleftex bracketleftbt bracketrighttp bracketrightex bracketrightbt "
    "bracelefttp braceleftmid braceleftbt braceex bracerighttp bracerightmid bracerightbt integralex "
    "registerserif copyrightserif trademarkserif registersans copyrightsans trademarksans").split()
glyphname2unicode.update(zip(_BRACKET_PIECE_NAMES, "⎛⎜⎝⎞⎟⎠⎡⎢⎣⎤⎥⎦⎧⎨⎩⎪⎫⎬⎭⎮®©™®©™"))

_WORD_GAP_RATIO = WORD_GAP_OPTIONS["x_tolerance_ratio"]
_get_upright, _get_x0, _get_top_and_bottom = itemgetter("upright"), itemgetter("x0"), itemgetter("top", "bottom")


def _number_lines(values, max_step=3):
    """{position: number of the line it is on}; a step of more than ``max_step`` points starts a new line."""
    line_by_position, line_number, previous = {}, 0, None
    for value in sorted(set(values)):
        if previous is not None and value > previous + max_step:
            line_number += 1
        line_by_position[value] = line_number
        previous = value
    return line_by_position


def _group_into_words(chars, line_step=3):
    """The characters of each word; lines stand more than ``line_step`` points apart."""
    words = []
    for upright, group in groupby(chars, _get_upright):
        group = list(group)
        line_key, start_key, end_key = ("top", "x0", "x1") if upright else ("x0", "top", "bottom")
        line_by_position = _number_lines([char[line_key] for char in group], line_step)
        chars_by_line = {}
        for char in group:
            chars_by_line.setdefault(line_by_position.get(char[line_key], 0), []).append(char)
        for line_number in sorted(chars_by_line):
            word = []
            for char in sorted(chars_by_line[line_number], key=_get_x0 if upright else _get_top_and_bottom):
                text = char["text"]
                if not text or text.isspace():
                    if word:
                        words.append(word)
                        word = []
                    if not text:
                        words.append([char])
                    continue
                start, line_position = char[start_key], char[line_key]
                if word:
                    if upright:
                        max_gap, max_line_step = _WORD_GAP_RATIO * previous_size, line_step
                    else:
                        max_gap, max_line_step = 3, _WORD_GAP_RATIO * previous_size
                    if (start < previous_start or start > previous_end + max_gap
                            or abs(line_position - previous_line_position) > max_line_step):
                        words.append(word)
                        word = []
                word.append(char)
                previous_start, previous_end = start, char[end_key]
                previous_line_position, previous_size = line_position, char["size"]
            if word:
                words.append(word)
    return words


def _word_text(word):
    return "".join([LIGATURES.get(char["text"], char["text"]) for char in word])


def text_words(chars, line_step=3):
    """``extract_words(**WORD_GAP_OPTIONS)`` of these characters."""
    words = []
    for word in _group_into_words(chars, line_step):
        first_char = word[0]
        x0, x1 = min([char["x0"] for char in word]), max([char["x1"] for char in word])
        top, bottom = min([char["top"] for char in word]), max([char["bottom"] for char in word])
        words.append({"text": _word_text(word), "x0": x0, "x1": x1, "top": top,
                      "doctop": top + (first_char["doctop"] - first_char["top"]), "bottom": bottom,
                      "upright": first_char["upright"], "height": bottom - top, "width": x1 - x0,
                      "direction": "ltr" if first_char["upright"] else "ttb"})
    return words


def text_lines(chars, line_step=3):
    """``extract_text_lines(layout=False, strip=False, **WORD_GAP_OPTIONS)`` of a page with these characters."""
    if any("\n" in char["text"] and not char["text"].isspace() for char in chars):
        return chars_to_textmap(chars, layout_bbox=(0, 0, 0, 0), **WORD_GAP_OPTIONS).extract_text_lines(strip=False)
    words = [(min([char["top"] for char in word]), word) for word in _group_into_words(chars, line_step)]
    line_by_top = _number_lines([top for top, _word in words], line_step)
    lines = []
    for _line_number, entries in groupby(words, key=lambda entry: line_by_top.get(entry[0], 0)):
        text, line_chars = "", []
        for _top, word in entries:
            if text:
                text += " "
            for char in word:
                letters = LIGATURES.get(char["text"], char["text"])
                text += letters
                if len(letters) == 1:
                    line_chars.append(char)
                else:  # once for every letter, as in pdfplumber's text map
                    line_chars += [char] * len(letters)
        if text.strip():
            lines.append({"text": text, "x0": min([char["x0"] for char in line_chars]),
                          "top": min([char["top"] for char in line_chars]),
                          "x1": max([char["x1"] for char in line_chars]),
                          "bottom": max([char["bottom"] for char in line_chars]), "chars": line_chars})
    return lines


def text_of_chars(chars):
    """``extract_text(**WORD_GAP_OPTIONS)`` of the characters in a cell."""
    rotated_chars = [char for char in chars if not char.get("upright", True)]
    if rotated_chars:
        from .pdf_regions import read_rotated_text
        chars = [char for char in chars if char.get("upright", True)]
        width, height = max(char["x1"] for char in rotated_chars) + 1, max(char["bottom"] for char in rotated_chars) + 1
        rotated_lines = read_rotated_text(rotated_chars, width, height, raw=True)
        return "\n".join(filter(None, [text_of_chars(chars) if chars else "", *rotated_lines]))
    words = [(min([char["top"] for char in word]), _word_text(word)) for word in _group_into_words(chars)]
    line_by_top = _number_lines([top for top, _text in words])
    words_by_line = {}
    for top, text in words:
        words_by_line.setdefault(line_by_top.get(top, 0), []).append(text)
    return "\n".join([" ".join(words_by_line[line_number]) for line_number in sorted(words_by_line)])


def cell_texts(chars, rows):
    """``Table.extract(**WORD_GAP_OPTIONS)`` for the rows of a table on a page with these characters."""
    indexes_by_height = sorted([((char["top"] + char["bottom"]) / 2, index) for index, char in enumerate(chars)])
    middles = [y for y, _index in indexes_by_height]
    texts_by_row = []
    for row in rows:
        _x0, top, _x1, bottom = row.bbox
        in_row = slice(bisect_left(middles, top), bisect_left(middles, bottom))
        row_indexes = sorted([index for _y, index in indexes_by_height[in_row]])  # in the order of the page
        row_chars = [((chars[index]["x0"] + chars[index]["x1"]) / 2, (chars[index]["top"] + chars[index]["bottom"]) / 2,
                      chars[index]) for index in row_indexes]
        texts = []
        for cell in row.cells:
            if cell is None:
                texts.append(None)
                continue
            x0, top, x1, bottom = cell
            cell_chars = [char for x, y, char in row_chars if x0 <= x < x1 and top <= y < bottom]
            texts.append(text_of_chars(cell_chars) if cell_chars else "")
        texts_by_row.append(texts)
    return texts_by_row


def _find_crossings(edges, x_tolerance=1, y_tolerance=1):
    """pdfplumber's edges_to_intersections: only the horizontal rules beside a vertical one are compared."""
    horizontal_edges = sorted([edge for edge in edges if edge["orientation"] == "h"], key=itemgetter("top", "x0"))
    tops = [edge["top"] for edge in horizontal_edges]
    crossings = {}
    for vertical_edge in sorted([edge for edge in edges if edge["orientation"] == "v"], key=itemgetter("x0", "top")):
        x, top, bottom = vertical_edge["x0"], vertical_edge["top"], vertical_edge["bottom"]
        nearby = slice(bisect_left(tops, top - y_tolerance - 0.1), bisect_right(tops, bottom + y_tolerance + 0.1))
        for horizontal_edge in horizontal_edges[nearby]:
            y = horizontal_edge["top"]
            if (top <= y + y_tolerance and bottom >= y - y_tolerance
                    and x >= horizontal_edge["x0"] - x_tolerance and x <= horizontal_edge["x1"] + x_tolerance):
                edges_there = crossings.setdefault((x, y), {"v": [], "h": []})
                edges_there["v"].append(vertical_edge)
                edges_there["h"].append(horizontal_edge)
    return crossings


def _find_cells(crossings):
    """pdfplumber's intersections_to_cells: the crossings are looked up by row and column."""
    get_box = itemgetter("x0", "top", "x1", "bottom")
    # {(x, y): (boxes of the vertical edges, boxes of the horizontal edges) that cross there}
    edges_by_point = {point: ({get_box(edge) for edge in edges["v"]}, {get_box(edge) for edge in edges["h"]})
                      for point, edges in crossings.items()}
    columns, rows = {}, {}
    for point in sorted(edges_by_point):
        columns.setdefault(point[0], []).append(point)
        rows.setdefault(point[1], []).append(point)
    cells = []
    for x, column in columns.items():
        for index, (_x, y) in enumerate(column):
            vertical_edges, horizontal_edges = edges_by_point[x, y]
            row_points = rows[y]
            points_to_right = None
            for below in column[index + 1:]:
                if vertical_edges.isdisjoint(edges_by_point[below][0]):
                    continue
                if points_to_right is None:
                    points_to_right = [point for point in row_points[bisect_right(row_points, (x, y)):]
                                       if not horizontal_edges.isdisjoint(edges_by_point[point][1])]
                # The nearest point on the right whose corner with the one below is joined to both by an edge.
                right_x = next((
                    point[0] for point in points_to_right
                    if (corner := edges_by_point.get((point[0], below[1]))) is not None
                    and not corner[0].isdisjoint(edges_by_point[point][0])
                    and not corner[1].isdisjoint(edges_by_point[below][1])), None)
                if right_x is not None:
                    cells.append((x, y, right_x, below[1]))
                    break
    return cells


_table.edges_to_intersections, _table.intersections_to_cells = _find_crossings, _find_cells
