"""Finds the charts and diagrams on a PDF page that are drawn with lines and shapes, so that they can go out as pictures.

Such a drawing is no picture in the PDF: without this, only the scattered numbers of its axes reach the Markdown.
Boxes are (x0, top, x1, bottom) in points, as in all modules about tables.
"""

from __future__ import annotations

from dataclasses import dataclass
import statistics

from .pdf_regions import read_rotated_text
from .pdf_table_parts import CAPTION_PATTERN, boxes_overlap, group_words_into_rows, is_value, split_at_gaps, words_inside
from .pdf_text import PRIVATE_MARKS_PATTERN

_MAX_GAP = 12  # shapes this close belong to one drawing
_LABEL_GAP = 10  # text this close to the shapes names an axis or a part
_LABEL_PASSES = 3  # the numbers of an axis, its name, and the title of the chart
_MAX_LABEL_REACH = 60  # no label sticks out further
_SMALLEST_SIDE = 45  # less is a logo, an icon or a formula
_MAX_PAGE_SHARE = 0.5  # a larger shape is the background or the frame of the page
_RULE_THICKNESS = 3
_MIN_CURVES = 3
_MIN_CURVE_POINTS = 12  # one line through many values is a chart too
_MIN_AREAS = 4
_MAX_AXES_SHARE = 6  # axes cover at most so many times the area of their curves
_MAX_DRAWINGS = 20  # on one page; more are ornaments
_MAX_GRID_SQUARES = 2_000_000  # a page that covers more is a pattern; this keeps the search short
_MAX_LABEL_WORDS = 8  # more words side by side are a sentence
_MAX_CHART_WORDS = 200
_MAX_WORDS_PER_SHAPE = 20  # more words with so few shapes are text in a frame
_MAX_LINES_IN_TABLE_ROW = 3


@dataclass
class Drawing:
    """A chart or diagram; ``bbox`` holds its labels too."""

    bbox: tuple[float, float, float, float]
    is_chart: bool  # its text is only the numbers and names along the axes
    chart_text: str = ""


def _shape_kind(shape):
    """"rule" for an upright or level line, "area" for a frame or a filled box, "curve" for everything else."""
    width, height = shape["x1"] - shape["x0"], shape["bottom"] - shape["top"]
    if min(width, height) < _RULE_THICKNESS:
        return "rule"
    if shape["object_type"] == "line":
        return "curve"  # a slanted one
    points = shape.get("pts") or ()
    if shape["object_type"] == "rect" or not 0 < len(points) <= 20:
        return "curve" if points and shape["object_type"] == "curve" else "area"
    # The points of a frame with round corners, and of a circle, all lie at its edges.
    reach_x, reach_y = min(12, 0.3 * width), min(12, 0.3 * height)
    is_frame = all(
        min(x - shape["x0"], shape["x1"] - x) <= reach_x or min(y - shape["top"], shape["bottom"] - y) <= reach_y
        for x, y in points)
    return "area" if is_frame else "curve"


def _is_visible(shape):
    """False for a white area, which only hides what lies behind it, and for a path that is not painted."""
    if shape.get("stroke"):
        return True
    if not shape.get("fill"):
        return False
    color = shape.get("non_stroking_color")
    parts = [part for part in (color if isinstance(color, (tuple, list)) else (color,))
             if isinstance(part, (int, float))]
    is_white = not any(parts) if len(parts) == 4 else len(parts) in {1, 3} and min(parts) > 0.97
    return not is_white


def _join_near(boxes, max_gap):
    """Groups of indexes of the boxes that lie about ``max_gap`` or less apart; none when there is too much to compare."""
    group_of = list(range(len(boxes)))

    def find(index):
        while group_of[index] != index:
            group_of[index] = group_of[group_of[index]]
            index = group_of[index]
        return index

    half = max_gap / 2
    first_by_square: dict[tuple[int, int], int] = {}
    first_by_range: dict[tuple, int] = {}  # equal boxes are compared once
    square_count = 0
    for index, (x0, top, x1, bottom) in enumerate(boxes):
        squares = (int((x0 - half) // half), int((x1 + half) // half),
                   int((top - half) // half), int((bottom + half) // half))
        twin = first_by_range.setdefault(squares, index)
        if twin != index:
            group_of[index] = find(twin)
            continue
        first_column, last_column, first_row, last_row = squares
        square_count += (last_column - first_column + 1) * (last_row - first_row + 1)
        if square_count > _MAX_GRID_SQUARES:
            return []
        for column in range(first_column, last_column + 1):
            for row in range(first_row, last_row + 1):
                other = first_by_square.setdefault((column, row), index)
                if other != index:
                    group_of[find(other)] = find(index)
    groups: dict[int, list[int]] = {}
    for index in range(len(boxes)):
        groups.setdefault(find(index), []).append(index)
    return list(groups.values())


def _outer_box(boxes):
    lefts, tops, rights, bottoms = zip(*boxes)
    return min(lefts), min(tops), max(rights), max(bottoms)


def _join_texts(words):
    return " ".join(word["text"] for word in words)


def _box_of(item):
    return item["x0"], item["top"], item["x1"], item["bottom"]


def _area(box):
    return max(0, box[2] - box[0]) * max(0, box[3] - box[1])


def _common_part(first, second):
    return max(first[0], second[0]), max(first[1], second[1]), min(first[2], second[2]), min(first[3], second[3])


def _has_middle_in(box, outer):
    return outer[0] <= (box[0] + box[2]) / 2 <= outer[2] and outer[1] <= (box[1] + box[3]) / 2 <= outer[3]


def _widen(box, distance):
    return box[0] - distance, box[1] - distance, box[2] + distance, box[3] + distance


class _PageTexts:
    """The texts of a page beside each other: sentences, and short ones that can name a part of a drawing."""

    def __init__(self, page, words):
        self.page = page
        self.words = words
        self.sentences = []  # (box, number of words)
        self.captions = []
        self.label_boxes = []
        for row in group_words_into_rows(words):
            for piece in split_at_gaps(row, 1):
                box = _outer_box([_box_of(word) for word in piece])
                letter_word_count = sum(word["text"][:2].isalpha() for word in piece)
                if len(piece) > _MAX_LABEL_WORDS and 2 * letter_word_count > len(piece):
                    self.sentences.append((box, len(piece)))
                elif CAPTION_PATTERN.match(_join_texts(piece) + " "):
                    self.captions.append(box)
                else:
                    self.label_boxes.append(box)
        # A few words right below a full line end a paragraph and name nothing.
        self.label_boxes = [box for box in self.label_boxes if not any(
            0 <= box[1] - sentence[1] < 1.8 * (box[3] - box[1]) and abs(box[0] - sentence[0]) < 20
            for sentence, _count in self.sentences)]
        turned_boxes = [_box_of(char) for char in page.chars if not char.get("upright", True) and char["text"].strip()]
        self.label_boxes += [_outer_box([turned_boxes[index] for index in group])
                             for group in _join_near(turned_boxes, 5)]

    def count_sentence_words(self, box):
        return sum(count for sentence, count in self.sentences if _has_middle_in(sentence, box))

    def add_labels(self, box):
        """The box widened by the labels around it."""
        limit = _widen(box, _MAX_LABEL_REACH)
        for _pass in range(_LABEL_PASSES):
            reach = _widen(box, _LABEL_GAP)
            near = [label for label in self.label_boxes
                    if boxes_overlap(label, reach) and _common_part(label, limit) == label]
            box = _outer_box([box, *near])
        return box

    def are_axis_texts(self, box, areas):
        """Whether the words in a drawing are the numbers and names along the axes of a chart.

        A table with shaded cells, a form and a diagram have most of their words inside boxes or in full rows.
        """
        words = words_inside(self.words, box)
        if not 3 < len(words) <= _MAX_CHART_WORDS or self.count_sentence_words(box):
            return False
        if any(_has_middle_in(caption, box) for caption in self.captions):
            return False
        if 3 * sum(is_value(word["text"]) for word in words) < len(words):
            return False
        usual_height = statistics.median(word["bottom"] - word["top"] for word in words)
        if any(word["bottom"] - word["top"] > 1.5 * usual_height and len(word["text"]) > 2 and word["text"].isalpha()
               for word in words):
            return False  # a title
        small_areas = [area for area in areas if _area(area) < 0.3 * _area(box)]
        if 3 * sum(any(_has_middle_in(_box_of(word), area) for area in small_areas) for word in words) > len(words):
            return False
        full_row_count = named_row_count = 0
        for row in group_words_into_rows(words):
            pieces = split_at_gaps(row)
            is_full = len(pieces) > 3
            full_row_count = full_row_count + 1 if is_full else 0
            named_row_count = named_row_count + 1 if is_full and not is_value(_join_texts(pieces[0])) else 0
            if full_row_count > 3 or named_row_count > 1:
                return False
        return True

    def read_chart(self, box):
        """The texts in a chart from top to bottom, then the sideways ones."""
        pieces = [_join_texts(piece) for row in group_words_into_rows(words_inside(self.words, box))
                  for piece in split_at_gaps(row, 1)]
        turned_chars = [char for char in self.page.chars
                        if not char.get("upright", True) and _has_middle_in(_box_of(char), box)]
        pieces += read_rotated_text(turned_chars, self.page.width, self.page.height, raw=True)
        return PRIVATE_MARKS_PATTERN.sub("", "; ".join(pieces))


def _are_table_rows(areas, words):
    """Whether the filled boxes are the shading of table rows: bands from side to side with several texts in each."""
    bands: dict[tuple[int, int], list] = {}
    for area in areas:
        bands.setdefault((round(area[1]), round(area[3])), []).append(area)
    row_area_count = 0
    for cells in bands.values():
        band = _outer_box(cells)
        covers_band = sum(cell[2] - cell[0] for cell in cells) > 0.9 * (band[2] - band[0])
        rows = group_words_into_rows(words_inside(words, band))
        if covers_band and len(rows) <= _MAX_LINES_IN_TABLE_ROW and any(len(split_at_gaps(row)) > 1 for row in rows):
            row_area_count += len(cells)
    return 3 * row_area_count > len(areas)


def _visible_shapes(page):
    """(box, kind, number of points) of the lines and shapes inside the visible part of the page."""
    page_box = page.cropbox
    shapes = []
    for shape in page.lines + page.rects + page.curves:
        box = _common_part(_box_of(shape), page_box)
        if box[2] < box[0] or box[3] < box[1] or _area(box) > _MAX_PAGE_SHARE * _area(page_box):
            continue
        if _is_visible(shape):
            shapes.append((box, _shape_kind(shape), len(shape.get("pts") or ())))
    return shapes


def _has_curves(shapes):
    point_counts = [point_count for _box, kind, point_count in shapes if kind == "curve"]
    return len(point_counts) >= _MIN_CURVES or sum(point_counts) >= _MIN_CURVE_POINTS


def without_chart_grids(page, tables):
    """The ruled tables of a page without those that are only the grid lines behind the curves of a chart."""
    shapes = None
    kept = []
    for table in tables:
        texts = [cell.text for row in table.rows for cell in row]
        if len(texts) > 5 and 3 * sum(map(bool, texts)) < len(texts):
            shapes = _visible_shapes(page) if shapes is None else shapes
            if _has_curves([shape for shape in shapes if _has_middle_in(shape[0], table.bbox)]):
                continue
        kept.append(table)
    return kept


def find_drawings(page, words, table_boxes):
    """The drawings of a page outside its tables, from top to bottom; ``words`` are those outside the tables."""
    shapes = [shape for shape in _visible_shapes(page)
              if not any(_has_middle_in(shape[0], table_box) for table_box in table_boxes)]
    if all(kind == "rule" for _box, kind, _count in shapes):
        return []
    texts = None
    drawings = []
    picture_boxes = [_box_of(picture) for picture in page.images[:300]]
    groups = [[shapes[index] for index in group]
              for group in _join_near([box for box, _kind, _count in shapes], _MAX_GAP)]
    axes_boxes = [_outer_box([member[0] for member in members]) for members in groups
                  if len(members) > 1 and all(kind == "rule" for _box, kind, _count in members)]
    for members in groups:
        box = _outer_box([member[0] for member in members])
        areas = [area for area, kind, _count in members if kind == "area"]
        has_curves = _has_curves(members)
        if min(box[2] - box[0], box[3] - box[1]) < _SMALLEST_SIDE or not has_curves and len(areas) < _MIN_AREAS:
            continue
        if areas and _are_table_rows(areas, words):
            continue
        if not has_curves and 2 * sum(_area(_common_part(picture, box)) for picture in picture_boxes) > _area(box):
            continue  # frames around photos, which go out themselves
        if len(words_inside(words, box)) > _MAX_WORDS_PER_SHAPE * len(members):
            continue
        texts = texts or _PageTexts(page, words)
        sentence_word_count = texts.count_sentence_words(box)
        is_half_page = _area(box) > _MAX_PAGE_SHARE * _area(page.cropbox)
        if sentence_word_count and is_half_page or 3 * sentence_word_count > len(words_inside(words, box)):
            continue  # the decoration of running text
        axes = [axes_box for axes_box in axes_boxes if _has_middle_in(box, axes_box)
                and _area(axes_box) < _MAX_AXES_SHARE * _area(box) and not texts.count_sentence_words(axes_box)]
        box = _outer_box([box, *axes, *(picture for picture in picture_boxes if _has_middle_in(picture, box))])
        box = _common_part(texts.add_labels(box), page.cropbox)
        drawings.append((box, areas))
    drawings = _join_overlapping(drawings)
    if len(drawings) > _MAX_DRAWINGS:
        return []
    found = [Drawing(box, texts.are_axis_texts(box, areas)) for box, areas in drawings]
    for drawing in found:
        drawing.chart_text = texts.read_chart(drawing.bbox) if drawing.is_chart else ""
    return sorted(found, key=lambda drawing: (drawing.bbox[1], drawing.bbox[0]))


def _join_overlapping(drawings):
    """Drawings that share a part of the page, such as two charts side by side, as one."""
    joined: list[tuple] = []
    for box, areas in drawings:
        while other := next((other for other in joined if boxes_overlap(other[0], box)), None):
            joined.remove(other)
            box, areas = _outer_box([other[0], box]), other[1] + areas
        joined.append((box, areas))
    return joined
