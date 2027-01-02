"""Read the text in scans and photos: PP-OCR models run by ONNX Runtime, on this computer only.

Two models do the work: the finder marks the text lines of a picture, and the reader turns one cut-out line into
characters. This module prepares their pictures, gives every character its place, and finds what they miss: single
digits, bullets, check boxes and ruled lines. pdf_scans.py puts the result of recognize_text() into a PDF page.

The steps before and after the models follow RapidOCR (Apache-2.0), rewritten for Pillow and plain Python.
Pictures are handled as whole rows of bytes: a loop over single pixels would take longer than the models.
A mask is a grey picture that holds only 255 (set) and 0.
"""
from __future__ import annotations

from bisect import bisect_right
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from ctypes import c_float, c_int64, c_uint8
from dataclasses import dataclass
from functools import lru_cache
from itertools import accumulate, groupby
import math
import os
from pathlib import Path
import re
import statistics
import sys
import unicodedata

from PIL import Image, ImageChops, ImageFilter

from ..core import progress
from .onnx_model import OnnxModel

DETECTION_SIDE = 1600  # longest side, in pixels, of the picture that the finder gets
LINE_HEIGHT = 48  # height, in pixels, of a cut-out line for the reader
MAX_LINE_WIDTH = 3200
MAX_LINES = 1500
MIN_CONFIDENCE = 0.5
SURE_CONFIDENCE = 0.85  # printed text is seldom below

THREADS = min(4, max(1, (os.cpu_count() or 1) - 1))  # one is left for the window
_CJK_PATTERN = re.compile("[\u1100-\u11ff\u2e80-\u30ff\u3130-\u318f\u3400-\u9fff\uac00-\ud7af\uf900-\ufaff]")
# For str.translate: the wide forms of ASCII that Chinese fonts have, and the Chinese full stop and comma.
_ASCII_BY_FULL_WIDTH = {code: code - 0xFEE0 for code in range(0xFF01, 0xFF5F)} | {
    0x3000: 0x20, 0x3002: ord("."), 0x3001: ord(",")}


@dataclass
class Line:
    """One text line of a picture that stands upright; x and y are pixels of it."""

    glyphs: list[tuple[str, float, float]]  # (character, start, end) along the line
    baseline: float
    size: float
    small_letter_size: float  # the font size again, judged by the height of the small letters alone
    stroke_width: float  # mean
    confidence: float
    direction: int = 0  # 0 reads to the right, 1 upwards, -1 downwards
    bold: bool = False

    @property
    def text(self):
        return "".join(glyph[0] for glyph in self.glyphs)

    @property
    def start(self):
        return self.glyphs[0][1]

    @property
    def end(self):
        return self.glyphs[-1][2]


@dataclass
class Reading:
    """All that was found in a picture."""

    lines: list[Line]
    rules: list[tuple[float, float, float, float]]  # drawn lines as (x0, y0, x1, y1)
    width: int
    height: int
    turned: int  # degrees, counter-clockwise, that set the picture upright
    unread: bool  # much of the text is too faint, or in a script the reader does not know


@dataclass
class _Box:
    """A rectangle around a text line, which may be slanted."""

    x: float  # centre
    y: float
    width: float  # along the text
    height: float
    angle: float  # radians, clockwise on the screen


def _models_folder():
    root = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parents[3]))
    return root / "assets" / "ocr"


@lru_cache(maxsize=1)
def _load_finder():
    return OnnxModel(_models_folder() / "finder.onnx", THREADS, [(b"map", c_uint8)])


@lru_cache(maxsize=1)
def _load_reader():
    return OnnxModel(_models_folder() / "reader.onnx", 1, [(b"best", c_int64), (b"chance", c_float)])


@lru_cache(maxsize=1)
def _load_alphabet():
    """The characters by their number in the output of the reader; 0 stands for none."""
    return ["", *(_models_folder() / "characters.txt").read_text("utf-8").split("\n"), " "]


@lru_cache(maxsize=1)
def _thread_pool():
    return ThreadPoolExecutor(THREADS, thread_name_prefix="ocr")


def _run_model(model, picture):
    return model.run(picture.convert("RGB").tobytes("raw", "BGR"), *picture.size)


def _brightness_percentile(picture, share):
    """The value below which this share (0 to 1) of the pixels lies."""
    counts = list(accumulate(picture.histogram()))
    return min(255, bisect_right(counts, share * counts[-1]))


def _mask_above(picture, limit):
    """Mask of the pixels over a limit."""
    return picture.point([255 * (value > limit) for value in range(256)])


def _filled_share(mask):
    """How much of a mask is set, from 0 to 1."""
    return mask.histogram()[255] / (mask.width * mask.height)


def _connected_parts(mask, run_pattern=rb"\xff+"):
    """The connected parts of a mask, each as a list of its horizontal runs (row, start, end)."""
    stride = mask.width + 1  # an empty column at the end keeps the rows apart
    runs = []
    for match in re.finditer(run_pattern, mask.crop((0, 0, stride, mask.height)).tobytes()):
        row, start = divmod(match.start(), stride)
        runs.append((row, start, match.end() - row * stride))
    parents = list(range(len(runs)))  # runs that touch form a tree; its root stands for the part

    def find_root(index):
        while parents[index] != index:
            parents[index] = parents[parents[index]]
            index = parents[index]
        return index

    first = 0  # run of the row above that may touch this one
    for index, (row, start, end) in enumerate(runs):
        while runs[first][0] < row - 1 or runs[first][0] == row - 1 and runs[first][2] < start:
            first += 1
        above = first
        while runs[above][0] == row - 1 and runs[above][1] <= end:
            parents[find_root(above)] = find_root(index)
            above += 1
    parts = defaultdict(list)
    for index, run in enumerate(runs):
        parts[find_root(index)].append(run)
    return list(parts.values())


def _part_bounds(part):
    """Left, right, top and bottom of a part; right and bottom are the first pixels outside."""
    return min(run[1] for run in part), max(run[2] for run in part), part[0][0], part[-1][0] + 1


def _pixel_count(part):
    return sum(end - start for _row, start, end in part)


def _convex_hull(points):
    """Convex hull (monotone chain) of sorted points."""
    def half_hull(points):
        chain = []
        for x, y in points:
            while len(chain) > 1:
                (x0, y0), (x1, y1) = chain[-2:]
                if (x1 - x0) * (y - y0) - (y1 - y0) * (x - x0) > 0:
                    break
                chain.pop()
            chain.append((x, y))
        return chain[:-1]
    return half_hull(points) + half_hull(points[::-1])


def _box_at_angle(points, angle):
    """The smallest box around points whose sides have the given direction."""
    cos, sin = math.cos(angle), math.sin(angle)
    along, across = [cos * x + sin * y for x, y in points], [cos * y - sin * x for x, y in points]
    left, right, top, bottom = min(along), max(along), min(across), max(across)
    middle_along, middle_across = (left + right) / 2, (top + bottom) / 2
    return _Box(cos * middle_along - sin * middle_across, sin * middle_along + cos * middle_across,
                right - left, bottom - top, angle)


def _smallest_box(hull):
    """The smallest box around a convex hull; its angle lies between -45 and 45 degrees."""
    angles = {round((math.atan2(y1 - y0, x1 - x0) + math.pi / 4) % (math.pi / 2) - math.pi / 4, 4)
              for (x0, y0), (x1, y1) in zip(hull, hull[1:] + hull[:1])}
    return min((_box_at_angle(hull, angle) for angle in sorted(angles)), key=lambda box: box.width * box.height)


def _part_hull(part):
    """The convex hull of a part."""
    sides_by_row = {}
    for row, start, end in part:
        left, right = sides_by_row.get(row, (start, end))
        sides_by_row[row] = min(left, start), max(right, end)
    return _convex_hull(sorted({(x, y) for row, sides in sides_by_row.items() for x in sides for y in (row, row + 1)}))


def _is_long(box):
    """True for a box that shows the slope of its text."""
    return max(box.width, box.height) > 5 * min(box.width, box.height)


def _detect_lines(picture):
    """Boxes of the text lines, in pixels of the picture, and the skew of the page."""
    ratio = min(DETECTION_SIDE / max(picture.size), 2.0)
    width, height = (max(32, round(side * ratio / 32) * 32) for side in picture.size)
    # The heat map says for every pixel, from 0 to 255, how surely it belongs to text.
    (heat, _width), = _run_model(
        _load_finder(), picture.resize((width, height), Image.Resampling.BILINEAR, reducing_gap=2.0))
    x_scale, y_scale = picture.width / width, picture.height / height
    found = []
    heat_map = Image.frombuffer("L", (width, height), heat, "raw", "L", 0, 1)
    for part in _connected_parts(_mask_above(heat_map, 0.3 * 255)):
        if _pixel_count(part) < 12:
            continue
        hull = _part_hull(part)
        box = _smallest_box(hull)
        if min(box.width, box.height) < 3:
            continue
        total_heat = sum(sum(heat[row * width + start:row * width + end]) for row, start, end in part)
        if total_heat < 0.45 * 255 * box.width * box.height:
            continue
        found.append((box, hull))
    found = sorted(found, key=lambda pair: -max(pair[0].width, pair[0].height))[:MAX_LINES]
    # A short word does not show its own slope: it takes the one of the page.
    weighted_angles = [(box.angle, max(box.width, box.height)) for box, _hull in found if _is_long(box)]
    skew = _weighted_median(weighted_angles) if weighted_angles else 0.0
    boxes = _grow_to_whole_letters([box if _is_long(box) else _box_at_angle(hull, skew) for box, hull in found])
    return [_Box(box.x * x_scale, box.y * y_scale, box.width * x_scale, box.height * y_scale, box.angle)
            for box in boxes], skew


def _grow_to_whole_letters(boxes):
    """The boxes of whole letters: the finder marks the core of a line only.

    None grows into its neighbour in the row.
    """
    growths = [1.6 * box.width * box.height / (2 * (box.width + box.height)) for box in boxes]
    growths_before, growths_after = growths[:], growths[:]
    order = sorted(range(len(boxes)), key=lambda index: boxes[index].y)
    for position, index in enumerate(order):
        box = boxes[index]
        cos, sin = math.cos(box.angle), math.sin(box.angle)
        for other_index in order[position + 1:]:
            other = boxes[other_index]
            x, y = other.x - box.x, other.y - box.y
            if y > box.width + box.height:
                break
            if abs(cos * y - sin * x) > 0.5 * min(box.height, other.height):
                continue
            if max(box.width / box.height, other.width / other.height) < 0.6:
                continue  # two lines that run upwards
            left, right = (index, other_index) if x > 0 else (other_index, index)
            room = max(0.0, abs(cos * x + sin * y) - (box.width + other.width) / 2) / 2
            growths_after[left] = min(growths_after[left], room)
            growths_before[right] = min(growths_before[right], room)
    grown_boxes = []
    for box, growth, before, after in zip(boxes, growths, growths_before, growths_after):
        shift = (after - before) / 2
        grown_boxes.append(_Box(box.x + shift * math.cos(box.angle), box.y + shift * math.sin(box.angle),
                                box.width + before + after, box.height + 2 * growth, box.angle))
    return grown_boxes


def _weighted_median(pairs):
    """The median of (value, weight) pairs."""
    total, half = 0.0, sum(weight for _value, weight in pairs) / 2
    for value, weight in sorted(pairs):
        total += weight
        if total >= half:
            break
    return value


def _cut_line(picture, box):
    """The text line in a box, set level and scaled to the height the reader takes."""
    width = min(MAX_LINE_WIDTH, max(LINE_HEIGHT // 2, round(box.width * LINE_HEIGHT / box.height)))
    cos, sin = math.cos(box.angle), math.sin(box.angle)
    reach_x = (abs(cos) * box.width + abs(sin) * box.height) / 2 + 2
    reach_y = (abs(sin) * box.width + abs(cos) * box.height) / 2 + 2
    left, top = max(0, math.floor(box.x - reach_x)), max(0, math.floor(box.y - reach_y))
    part = picture.crop((left, top, max(left + 1, min(picture.width, math.ceil(box.x + reach_x))),
                         max(top + 1, min(picture.height, math.ceil(box.y + reach_y)))))
    shrink = max(1, int(min(box.height / LINE_HEIGHT, part.width, part.height)))
    if shrink > 1:
        part = part.reduce(shrink)
    x, y = (box.x - left) / shrink, (box.y - top) / shrink
    # Pixels of the part for one pixel of the result.
    x_step, y_step = box.width / width / shrink, box.height / LINE_HEIGHT / shrink
    background = _brightness_percentile(part.convert("L"), 0.5)
    return part.transform((width, LINE_HEIGHT), Image.Transform.AFFINE, (
        cos * x_step, -sin * y_step, x - cos * x_step * width / 2 + sin * y_step * LINE_HEIGHT / 2,
        sin * x_step, cos * y_step, y - sin * x_step * width / 2 - cos * y_step * LINE_HEIGHT / 2,
    ), Image.Resampling.BILINEAR, fillcolor=background if part.mode == "L" else (background,) * 3)


# Look-alikes of fonts without serifs: "JI." is the street "Jl.", "lbu" is "Ibu", "MiIik" is "Milik".
_STREET_PATTERN = re.compile(r"\bJI(?=\.)")
# An "l" that is an "I": not in "lbs", "lfd."; "lhe", "lze", "ljudi" are words.
_FIRST_LETTER_PATTERN = re.compile(r"\bl(?!hes?\b|ze|j[eu])(?=[bcdfghjkmnpqrstvwxz][a-z]*[aeiou])")
# An "I" that is an "l": not in "LinkedIn", "McIlroy", "userId", or "by Ibn" without its space.
_BETWEEN_VOWELS_PATTERN = re.compile(r"(?<=[aeiou])I(?=[aeiou])")
# The same between letters and digits.
# "2oo6" and "6o.ooo" are numbers; "3O2" is oxygen and "25o" an angle.
_NUMBER_PATTERN = re.compile(
    r"(?<![^\W_])(?!(?:\d+O\d|\d{1,3}o)(?![^\W_]|[.,][\doO]))\d[\doO]*(?:[.,][\doO]+)*(?![^\W_])")
# "l662", "Page l of 3"; not "l10n"
_DIGIT_ONE_PATTERN = re.compile(r"(?<![^\W\d_])l(?=[.,]?\d{2,}(?![^\W\d_])| of \d)")
_DOLLAR_PATTERN = re.compile(r"(?<![^\W_])S(?=\d{1,3}(?:,\d{3})+(?!\d))")  # "S250,000"
# (where to look, digit, the letter it is). A digit gives way to a letter only where the reader was not sure of it:
# "B1G1F" is a code.
_UNSURE_DIGIT_RULES = [
    (re.compile(r"(?<![^\W_])0?(?:[^\W\d_]0?){2,}(?![^\W_])"), "0", "O"),  # "CHICAG0", "0UT"
    (re.compile(r"(?:[a-z]{2}|\bm)1(?!\d)|(?<![^\W_])1(?=bs?\b)"), "1", "l"),  # "wil1", "5 m1", "12 1bs"; not "x1"
    (re.compile(r"(?<![a-z\d])1(?=[A-Z])"), "1", "I"),  # "SPEC1F1CATION"
]


def _correct_look_alikes(text, confidences=()):
    """Correct letters and digits that look like others; ``confidences`` holds one value for every character."""
    text = _STREET_PATTERN.sub("Jl", text)
    text = _BETWEEN_VOWELS_PATTERN.sub("l", _FIRST_LETTER_PATTERN.sub("I", text))
    text = _DOLLAR_PATTERN.sub("$", _DIGIT_ONE_PATTERN.sub("1", text))

    def with_zeros(number):
        has_enough_digits = sum(map(str.isalnum, number[0])) > 2
        return re.sub("[oO]", "0", number[0]) if has_enough_digits else number[0]

    text = _NUMBER_PATTERN.sub(with_zeros, text)
    if not confidences:
        return text
    for pattern, digit, letter in _UNSURE_DIGIT_RULES:
        for found in pattern.finditer(text):
            for index in range(*found.span()):
                if text[index] == digit and confidences[index] < SURE_CONFIDENCE:
                    is_small = letter == "O" and any(map(str.islower, text[max(0, index - 1):index + 2]))
                    text = text[:index] + (letter.lower() if is_small else letter) + text[index + 1:]
    return text


def _letter_without_accent(character):
    """The letter below an accent; None for what has none."""
    letter = "i" if character == "\u0131" else unicodedata.normalize("NFD", character)[0]
    return letter if letter != character and letter.isascii() and letter.isalpha() else None


def _remove_stray_accents(readings):
    """Take away unsure accents where a page has hardly any, and few of them are sure: dirt over a letter reads as one.

    ``readings`` are the results of _recognize_line.
    """
    accents_are_sure = [confidence >= SURE_CONFIDENCE for chars, _confidence in readings
                        for character, _x, confidence in chars if _letter_without_accent(character)]
    char_count = sum(len(chars) for chars, _confidence in readings)
    if 2 * sum(accents_are_sure) >= len(accents_are_sure) or 100 * len(accents_are_sure) > char_count:
        return readings
    return [
        ([(confidence < SURE_CONFIDENCE and _letter_without_accent(character) or character, x, confidence)
          for character, x, confidence in chars], line_confidence)
        for chars, line_confidence in readings]


def _recognize_line(line):
    """([(character, x of its middle, confidence)], mean confidence) of a cut-out line."""
    (numbers, step_count), (step_confidences, _step_count) = _run_model(_load_reader(), line)
    alphabet, step_width = _load_alphabet(), line.width / step_count
    characters, centers, confidences, start = [], [], [], 0
    for number, group in groupby(numbers):  # a character fills several steps along the line
        end = start + len(list(group))
        if number:
            characters.append(alphabet[number])
            centers.append((start + end) / 2 * step_width)
            confidences.append(step_confidences[start])
        start = end
    if not characters:
        return [], 0.0
    if not _CJK_PATTERN.search("".join(characters)):
        characters = [character.translate(_ASCII_BY_FULL_WIDTH) for character in characters]
        if all(len(character) == 1 for character in characters):
            characters = _correct_look_alikes("".join(characters), confidences)
    return list(zip(characters, centers, confidences)), statistics.fmean(confidences)


def _joined_text(chars):
    return "".join(character for character, _x, _confidence in chars)


def _read_lines(picture, boxes, known=()):
    """(the cut-out lines, their results of _recognize_line) for boxes.

    All threads cut and read: a session of one thread, run in parallel, is the fastest way.
    ``known`` holds the lines that were read before as {id of their box: (cut-out line, result)}.
    """
    done = dict(known)
    new_boxes = [box for box in boxes if id(box) not in done]
    cuts = list(_thread_pool().map(lambda box: _cut_line(picture, box), new_boxes))
    for count, (box, cut, reading) in enumerate(zip(new_boxes, cuts, _thread_pool().map(_recognize_line, cuts)), 1):
        done[id(box)] = cut, reading
        if count % 5 == 0:
            progress.report(count, len(cuts))  # a dense page takes minutes on an old computer
    return [done[id(box)][0] for box in boxes], [done[id(box)][1] for box in boxes]


def _count_ink_by_row(mask):
    """How many pixels of every row are set."""
    data, width = mask.tobytes(), mask.width
    return [data.count(255, start, start + width) for start in range(0, len(data), width)]


# No letter has a stroke this long: a rule that runs a little down or up through the line, and its rest at the edge.
_LONG_RUN_PATTERN, _LONG_RUN_AT_EDGE_PATTERN = (
    re.compile(rb"\xff{%d,}" % length) for length in (LINE_HEIGHT, LINE_HEIGHT // 3))


def _stroke_mask(line):
    """Mask of the strokes in a cut-out line, without the rules around the text."""
    gray = line.convert("L")
    width, height = gray.size
    dark, middle, light = (_brightness_percentile(gray, share) for share in (0.03, 0.5, 0.97))
    if light - middle > middle - dark:
        gray = ImageChops.invert(gray)  # white on black
    # The paper has shadows: take its shade from every tile of the line.
    paper = Image.new("L", (math.ceil(width / 32), 3))
    paper.putdata([_brightness_percentile(gray.crop((x, y, min(x + 32, width), y + 16)), 0.8)
                   for y in range(0, height, 16) for x in range(0, width, 32)])
    darkness = ImageChops.subtract(paper.resize(line.size, Image.Resampling.BILINEAR), gray)
    mask = _mask_above(darkness, max(16, 0.4 * _brightness_percentile(darkness, 0.99)))

    data, edge = mask.tobytes(), height // 8 * width
    areas = (
        (_LONG_RUN_AT_EDGE_PATTERN, data[:edge]),
        (_LONG_RUN_PATTERN, data[edge:-edge]),
        (_LONG_RUN_AT_EDGE_PATTERN, data[-edge:]),
    )
    mask = Image.frombytes("L", mask.size, b"".join(
        pattern.sub(lambda run: bytes(len(run[0])), area) for pattern, area in areas))

    # A row that is mostly ink is a rule, and so are the darker rows beside it.
    shares = [count / width for count in _count_ink_by_row(mask)]
    is_rule = [share > 0.75 for share in shares]
    is_rule = [rule or above and share > 0.4 for rule, above, share in zip(is_rule, [False, *is_rule], shares)]
    is_rule = [rule or below and share > 0.4 for rule, below, share in zip(is_rule, [*is_rule[1:], False], shares)]
    for row, rule in enumerate(is_rule):
        if rule:
            mask.paste(0, (0, row, width, row + 1))
    columns = mask.resize((width, 1), Image.Resampling.BOX)
    if columns.getextrema()[1] > 0.85 * 255:
        upright_rules = _mask_above(columns, 0.85 * 255).resize(mask.size, Image.Resampling.NEAREST)
        mask.paste(0, (0, 0), upright_rules)
    return mask


def _measure_line(line, chars):
    """Place the characters of a cut-out line by its strokes.

    Returns (glyphs, baseline, font size, size by the small letters, stroke width) in pixels of the cut-out line.
    """
    mask = _stroke_mask(line)
    # All letters have ink at the height of the small ones; a rule or the next line has it above or below.
    top, bottom = _small_letter_rows(_count_ink_by_row(mask)) or (0, mask.height)
    columns = bytes(mask.crop((0, top, mask.width, bottom)).getprojection()[0])
    start, end = (columns.find(1), columns.rfind(1) + 1) if 1 in columns else (0, line.width)
    words = _split_at_wide_gaps(_group_words(chars), bytes(mask.getprojection()[0]))
    glyphs, left = [], min(start, words[0][0][1])
    for index, word in enumerate(words):
        is_last = index + 1 == len(words)
        if is_last:
            right = next_left = max(end, word[-1][1])
        else:
            right, next_left = _widest_gap(columns, word[-1][1], words[index + 1][0][1])
        edges = [left, *((before[1] + after[1]) / 2 for before, after in zip(word, word[1:])), right]
        glyphs += [(char[0], char_left, char_right) for char, char_left, char_right in zip(word, edges, edges[1:])]
        if not is_last:
            glyphs.append((" ", right, next_left))
        left = next_left
    # Both halves count: a bold label in front of plain text is no bold line.
    middle = (mask.width + 1) // 2
    halves = [mask.crop((start, 0, end, mask.height)).tobytes() for start, end in ((0, middle), (middle, mask.width))]
    stroke_width = min(half.count(255) / max(1, half.count(b"\x00\xff")) for half in halves)
    return glyphs, *_measure_font_size(mask, "".join(glyph[0] for glyph in glyphs)), stroke_width


def _group_words(chars):
    """The characters of every word, without the spaces."""
    return [list(group) for is_space, group in groupby(chars, key=lambda char: char[0].isspace()) if not is_space]


def _split_at_wide_gaps(words, columns):
    """Split words at white as wide as the spaces of the line.

    The reader misses some spaces beside brackets, commas and values.
    ``columns`` holds a byte for every column of the line, 0 where it has no ink.
    """
    def gap_between(before, after):
        start, end = _widest_gap(columns, before[1], after[1])
        return end - start

    spaces = [gap_between(before[-1], after[0]) for before, after in zip(words, words[1:])]
    min_space = max(0.6 * statistics.median(spaces), LINE_HEIGHT / 10) if len(spaces) > 1 else math.inf
    letter_gaps = [gap_between(before, after) for word in words for before, after in zip(word, word[1:])
                   if before[0].isalnum() and after[0].isalnum()]
    wide_gap = 3 * max(1, statistics.median(letter_gaps)) if letter_gaps else math.inf

    def is_split(before, after):
        pair = before[0] + after[0]
        if re.match(r"[,;:)\]][^\W\d]|[^\W\d][(\[]", pair):
            return gap_between(before, after) >= min_space
        # A label and what stands in its field, far from it: "DATE3/23/91", "yesX". A new kind of sign makes it surer.
        is_new_kind = before[0].isdigit() != after[0].isdigit() or before[0].islower() and after[0].isupper()
        min_gap = max(wide_gap, LINE_HEIGHT * (0.18 if is_new_kind else 0.4))
        return pair.isalnum() and gap_between(before, after) >= min_gap

    parts = []
    for word in words:
        parts.append(word[:1])
        for before, after in zip(word, word[1:]):
            if is_split(before, after):
                parts.append([])
            parts[-1].append(after)
    return parts


def _widest_gap(columns, left, right):
    """The widest white gap between two characters, as (start, end)."""
    first, last = int(left), max(int(left) + 1, math.ceil(right))
    widest = max(re.finditer(rb"\x00+", columns[first:last]), key=lambda gap: gap.end() - gap.start(), default=None)
    if widest is None:
        middle = (left + right) / 2
        return middle, middle
    return first + widest.start(), first + widest.end()


def _small_letter_rows(ink_by_row):
    """First and last row (exclusive) of the small letters, where most ink is; None without ink."""
    min_ink = 0.4 * sorted(ink_by_row)[-3]
    rows = [row for row, ink in enumerate(ink_by_row) if ink >= min_ink]
    return (rows[0], rows[-1] + 1) if any(ink_by_row) else None


def _measure_font_size(mask, text):
    """Baseline, font size and size by the small letters of a line, from the rows its ink covers and its letters."""
    ink_by_row = _count_ink_by_row(mask)
    if not any(ink_by_row):
        return LINE_HEIGHT * 0.75, LINE_HEIGHT * 0.65, LINE_HEIGHT * 0.65
    top, bottom = _small_letter_rows(ink_by_row)
    letters = [character for character in text if character.isalnum()]
    tall_count = sum(not re.match(r"[^\W\dA-Zbdfhklt_]", letter) for letter in letters)
    is_mostly_tall = 2 * tall_count > len(letters)
    small_letter_size = (bottom - top) / (0.7 if is_mostly_tall else 0.48)
    min_ink = max(1, 0.01 * mask.width)
    while top > 0 and ink_by_row[top - 1] >= min_ink:
        top -= 1
    while bottom < len(ink_by_row) and ink_by_row[bottom] >= min_ink:
        bottom += 1
    has_ascender = bool(re.search(r"[^\W_a-z]|[bdfhkl()]", text))
    has_descender = bool(re.search(r"[gjpqy()]", text))
    size = (bottom - top) / ((0.72 if has_ascender else 0.52) + (0.2 if has_descender else 0))
    if len(letters) < 3 or small_letter_size < 0.6 * size:  # one or two letters, or faint ones, do not show their core
        small_letter_size = size
    size = min(1.2 * small_letter_size, size)
    return bottom - (0.2 * size if has_descender else 0), size, small_letter_size


def recognize_text(picture) -> Reading:
    """Find and read the text lines and the drawn rules of a picture, turned upright."""
    picture = picture if picture.mode in {"L", "RGB"} else picture.convert("RGB")
    brightest = _brightness_percentile(picture.convert("L"), 0.999)
    if brightest < 170:  # a photo taken in the dark: its paper is grey, and the finder misses most of it
        brighter = [min(255, value * 255 // max(64, brightest)) for value in range(256)]
        picture = picture.point(brighter * len(picture.getbands()))
    boxes, skew = _detect_lines(picture)
    turned = 0
    vertical_length = sum(box.height for box in boxes if box.height > 1.5 * box.width)
    if vertical_length > 2 * sum(box.width for box in boxes if box.width > 1.5 * box.height):
        # Most lines run up or down the page: lay it on its side.
        picture, turned = picture.transpose(Image.Transpose.ROTATE_90), 90
        boxes, skew = _detect_lines(picture)  # again: in lines that run up or down it misses single digits
    boxes.sort(key=lambda box: -box.width)
    picture, boxes, known, is_upside_down = _turn_if_upside_down(picture, boxes)
    if is_upside_down:
        turned += 180
    dark_mask, scale = _dark_mask(picture, skew)
    boxes, single_digits = _find_single_digits(picture, boxes, skew, dark_mask, scale)
    lines = _remove_stray_chinese(_read_boxes(picture, boxes, skew, known | single_digits))
    _even_out_sizes(lines)
    _even_out_baselines(lines)
    _mark_bold(lines)
    _write_check_boxes(lines, picture, skew, dark_mask, scale)
    rules = [rule for rule in _find_rules(dark_mask, scale) if not _belongs_to_text(rule, lines)]
    return Reading(lines, rules, *picture.size, turned, _is_mostly_unread(boxes, lines))


def _turn_if_upside_down(picture, boxes):
    """Turn a picture whose longest lines read better upside down.

    Returns (picture, boxes, the lines read so far as in _read_lines, whether it was turned).
    """
    sample = [box for box in boxes if box.width > 2 * box.height][:6]
    if not sample:
        return picture, boxes, {}, False
    cuts, readings = _read_lines(picture, sample)
    confidence = statistics.mean(line_confidence for _chars, line_confidence in readings)
    if confidence < 0.9:
        turned_readings = list(_thread_pool().map(
            lambda cut: _recognize_line(cut.transpose(Image.Transpose.ROTATE_180)), cuts))
        if statistics.mean(line_confidence for _chars, line_confidence in turned_readings) > confidence + 0.1:
            width, height = picture.size
            boxes = [_Box(width - box.x, height - box.y, box.width, box.height, box.angle) for box in boxes]
            return picture.transpose(Image.Transpose.ROTATE_180), boxes, {}, True
    return picture, boxes, {id(box): pair for box, pair in zip(sample, zip(cuts, readings))}, False


def _usual_line_height(boxes):
    """The median height of the boxes that surely hold a line, 0 without any."""
    return statistics.median([box.height for box in boxes if box.width > 2 * box.height] or [0])


def _find_single_digits(picture, boxes, skew, dark_mask, scale):
    """Add the digits and crosses that stand alone in a row.

    The finder misses some, or takes a column of them for one line. Returns (boxes, the new ones as in _read_lines).
    """
    usual_height = _usual_line_height(boxes) * scale  # in pixels of the mask, as all places here
    free_mask = dark_mask.copy()  # without the lines
    rows, tall_boxes = [], []  # (middle, height) of the lines; (box, its area)
    for box in boxes:
        x, y = _rotate_point(box.x, box.y, picture, skew)
        area = tuple(round(side * scale) for side in (
            x - box.width / 2, y - box.height / 2, x + box.width / 2, y + box.height / 2))
        if box.height > max(1.5 * box.width, 1.6 * usual_height / scale):
            tall_boxes.append((box, area))
            continue
        if box.width > box.height:
            rows.append((y * scale, box.height * scale))
        free_mask.paste(0, area)
    free_mask = free_mask.filter(ImageFilter.MaxFilter(3))  # joins the pieces of a faint digit
    if not rows or free_mask.tobytes().count(b"\0\xff") > 50_000:  # the grain of a photo
        return boxes, {}

    candidates = []  # (the tall box that holds a part or None, its own box when it stands alone in a row or None)
    for part in _connected_parts(free_mask):
        left, right, top, bottom = _part_bounds(part)
        height, x, y = bottom - top, (left + right) / 2, (top + bottom) / 2
        if height < 0.3 * usual_height:
            continue
        tall_box = next((box for box, (x0, y0, x1, y1) in tall_boxes if x0 <= x < x1 and y0 <= y < y1), None)
        row_heights = [row_height for middle, row_height in rows
                       if abs(middle - y) < 0.25 * row_height and 0.5 * row_height < height < 1.05 * row_height]
        row_height = max(row_heights, default=tall_box and usual_height)
        ink_around = free_mask.crop(
            (round(left - 0.6 * height), top, round(right + 0.6 * height), bottom)).histogram()[255]
        digit_box = None
        if row_height and right - left <= height < 1.1 * row_height and ink_around < 1.1 * _pixel_count(part):
            center = _rotate_point(x / scale, y / scale, picture, -skew)
            digit_box = _Box(*center, (right - left + 0.6 * row_height) / scale, row_height / scale, skew)
        candidates.append((tall_box, digit_box))

    digit_boxes = [digit_box for _tall_box, digit_box in candidates if digit_box]
    digits = {}
    for digit_box, cut, reading in zip(digit_boxes, *_read_lines(picture, digit_boxes)):
        chars, confidence = reading
        if confidence > 0.98 and re.fullmatch(r"[\dxX]+", _joined_text(chars)):
            digits[id(digit_box)] = cut, reading
    dropped_ids = set()
    for box, _area in tall_boxes:
        held_ids = {id(digit_box) for tall_box, digit_box in candidates if tall_box is box}
        is_column = len(held_ids) > 1 and held_ids <= digits.keys()
        dropped_ids |= {id(box)} if is_column else held_ids  # else it is a line that runs upwards
    boxes = boxes + [digit_box for digit_box in digit_boxes if id(digit_box) in digits]
    return [box for box in boxes if id(box) not in dropped_ids], digits


def _rotate_point(x, y, picture, angle):
    """A place after the page is turned by an angle around its centre."""
    x, y = x - picture.width / 2, y - picture.height / 2
    cos, sin = math.cos(angle), math.sin(angle)
    return picture.width / 2 + cos * x + sin * y, picture.height / 2 - sin * x + cos * y


def _remove_stray_chinese(lines):
    """Drop the few Chinese signs of a Latin page: the reader takes dashes, dirt and plot marks for them."""
    sign_count = sum(bool(_CJK_PATTERN.match(glyph[0])) for line in lines for glyph in line.glyphs)
    if not sign_count or sign_count > 0.05 * sum(glyph[0].isalnum() for line in lines for glyph in line.glyphs):
        return lines
    kept = []
    for line in lines:
        signs = {glyph[0] for glyph in line.glyphs if _CJK_PATTERN.match(glyph[0])}
        if len(signs - {"\u4e00"}) > 2:  # a Chinese name: dirt gives one or two signs
            kept.append(line)
        elif not signs or any(glyph[0].isalnum() and not _CJK_PATTERN.match(glyph[0]) for glyph in line.glyphs):
            # The sign for "one" is a dash.
            line.glyphs[:] = [
                ("-" if character == "\u4e00" else character, *place) for character, *place in line.glyphs]
            kept.append(line)
    return kept


def _is_mostly_unread(boxes, lines):
    """True when a third of the text areas gave no or hardly any characters for their length."""
    sparse_count = sum(len(line.glyphs) < 0.8 * abs(line.end - line.start) / line.size - 4 for line in lines)
    return len(boxes) > 5 and bool(3 * (len(boxes) - len(lines) + sparse_count) > len(boxes))


def _read_boxes(picture, boxes, skew, known):
    """Read every box and give its characters a place on the page, with the skew taken out.

    ``known`` holds lines that were read before, as in _read_lines.
    """
    usual_height = _usual_line_height(boxes)
    # A lone "1" is taller than wide as well, but no taller than the lines around it.
    horizontal = [box for box in boxes if box.height <= max(1.5 * box.width, 1.6 * usual_height)]
    vertical = [box for box in boxes if box.height > max(1.5 * box.width, 1.6 * usual_height)]
    lines = _read_horizontal_lines(picture, horizontal, skew, known, usual_height)
    if vertical:
        lines += _read_vertical_lines(picture, vertical, skew)
    for line in lines:  # a letter cut by the edge of the picture has its middle outside: the layout would leave it out
        edge = picture.height if line.direction else picture.width
        line.glyphs[:] = [(character, min(max(0, start), edge), min(max(0, end), edge))
                          for character, start, end in line.glyphs]
    return lines


def _read_horizontal_lines(picture, boxes, skew, known, usual_height):
    """The Line of every box that holds text, with the bullet in front of it."""
    cuts, readings = _read_lines(picture, boxes, known)
    readings = _remove_stray_accents(readings)
    lines, bullets = [], []  # bullets are (start, index of their line)
    margins = _thread_pool().map(lambda box: _cut_line(picture, _margin_box(box)), boxes)
    for box, cut, margin, (chars, confidence) in zip(boxes, cuts, margins, readings):
        text = _joined_text(chars)
        if confidence < MIN_CONFIDENCE or not text.strip():
            continue
        # A speck: no letter is this small beside the others. A dash is, and so is a sign the reader is sure of.
        if box.height < 0.45 * usual_height:
            min_confidence = 0.98
        else:
            min_confidence = SURE_CONFIDENCE if box.height < 0.6 * usual_height else 0
        if confidence < min_confidence and 0 < sum(map(str.isalnum, text.replace("\u4e00", "-"))) < 4:
            continue
        glyphs, baseline, size, small_letter_size, stroke_width = _measure_line(cut, chars)
        x, y = _rotate_point(box.x, box.y, picture, skew)
        # Pixels of the picture for one of the cut-out line, along it and across it.
        left, x_scale, y_scale = x - box.width / 2, box.width / cut.width, box.height / LINE_HEIGHT
        glyphs = [(character, left + start * x_scale, left + end * x_scale) for character, start, end in glyphs]
        bullet = _find_bullet(margin, cut, chars[0][1], baseline, size) if glyphs[0][0].isalnum() else None
        if bullet is not None:
            bullet_start, bullet_end = (left + edge * x_scale for edge in bullet)
            character, start, end = glyphs[0]
            glyphs[0] = character, min(max(start, bullet_end + 0.2 * size * y_scale), end), end
            bullets.append((bullet_start, len(lines)))
        lines.append(Line(glyphs, y - box.height / 2 + baseline * y_scale, size * y_scale,
                          small_letter_size * y_scale, stroke_width * x_scale, confidence))
    for start, index in bullets:
        # A speck stands alone; the points of a list stand under each other.
        line = lines[index]
        if sum(abs(other_start - start) < 0.5 * line.size for other_start, _index in bullets) > 1:
            end = start + 0.3 * line.size
            line.glyphs[:0] = [("•", start, end), (" ", end, line.start)]
    return lines


def _read_vertical_lines(picture, boxes, skew):
    """The lines of text that runs up or down beside the rest: read both ways, the surer one counts."""
    upward_readings, downward_readings = (
        list(zip(*_read_lines(picture, [
            _Box(box.x, box.y, box.height, box.width, box.angle + turn * math.pi / 2) for box in boxes])))
        for turn in (-1, 1))
    lines = []
    for box, upward, downward in zip(boxes, upward_readings, downward_readings):
        (_cut, (_chars, upward_confidence)), (_cut, (_chars, downward_confidence)) = upward, downward
        is_upward = upward_confidence >= downward_confidence
        cut, (chars, confidence) = upward if is_upward else downward
        if confidence < 0.8 or len(_joined_text(chars).strip()) < 3:
            continue
        glyphs, baseline, size, small_letter_size, stroke_width = _measure_line(cut, chars)
        x, y = _rotate_point(box.x, box.y, picture, skew)
        along_scale, across_scale = box.height / cut.width, box.width / LINE_HEIGHT
        if is_upward:
            bottom, baseline = y + box.height / 2, x - box.width / 2 + baseline * across_scale
            glyphs = [(character, bottom - start * along_scale, bottom - end * along_scale)
                      for character, start, end in glyphs]
        else:
            top, baseline = y - box.height / 2, x + box.width / 2 - baseline * across_scale
            glyphs = [(character, top + start * along_scale, top + end * along_scale)
                      for character, start, end in glyphs]
        lines.append(Line(glyphs, baseline, size * across_scale, small_letter_size * across_scale,
                          stroke_width * along_scale, confidence, 1 if is_upward else -1))
    return lines


def body_text_size(lines):
    """The size of most characters."""
    return _weighted_median([(line.size, len(line.glyphs)) for line in lines])


_BULLET_MARGIN_HEIGHTS = 3  # line heights left of a line in which its bullet may stand


def _margin_box(box):
    """The place in front of a line."""
    distance = (box.width + _BULLET_MARGIN_HEIGHTS * box.height) / 2
    return _Box(box.x - distance * math.cos(box.angle), box.y - distance * math.sin(box.angle),
                _BULLET_MARGIN_HEIGHTS * box.height, box.height, box.angle)


def _find_bullet(margin, line, letter_x, baseline, size):
    """Start and end of a bullet in front of the first letter, seen from the start of the line; None without one.

    The finder takes such a small mark for dirt, the reader leaves it out. ``margin`` is the cut-out place in front of
    the line, ``letter_x`` the middle of the first letter.
    """
    gray = line.convert("L")
    paper, width = _brightness_percentile(gray, 0.5), margin.width + max(0, int(letter_x - 0.2 * size))
    front = Image.new("L", (width, gray.height))
    front.paste(margin.convert("L"))
    front.paste(gray, (margin.width, 0))
    contrast = front.point([abs(value - paper) for value in range(256)])
    max_contrast = contrast.getextrema()[1]
    if max_contrast < 60:
        return None
    parts = []  # (right edge, part)
    for part in _connected_parts(_mask_above(contrast, 0.5 * max_contrast)):
        right = max(run[2] for run in part)
        if _pixel_count(part) > 4 and right < width:  # what runs on is the letter
            parts.append((right, part))
    if not parts:
        return None
    _right, mark = max(parts, key=lambda pair: pair[0])
    left, right, top, bottom = _part_bounds(mark)
    mark_width, mark_height, middle = right - left, bottom - top, (top + bottom) / 2
    shorter, longer = sorted((mark_width, mark_height))
    has_bullet_size = 0.12 * size < shorter and longer < 0.6 * size and longer < 1.7 * shorter
    if not has_bullet_size or not baseline - 0.6 * size < middle < baseline - 0.12 * size or left <= 1:
        return None
    is_filled = _pixel_count(mark) >= 0.55 * mark_width * mark_height
    if not is_filled or any(other_right > left - 0.5 * size and part is not mark for other_right, part in parts):
        return None  # a letter, or more than one thing
    return left - margin.width, right - margin.width


def _share_columns(line, other):
    """True for lines of which one stands above the other, at least in part."""
    return line.start < other.end and other.start < line.end


def _even_out_sizes(lines):
    """Give lines of nearly one size the same size."""
    if not lines:
        return
    body = body_text_size(lines)
    ratio = statistics.median(line.size / line.small_letter_size for line in lines)
    for line in lines:
        # Noise, brackets and formulas mislead one measure at a time: believe the one nearer to the body text.
        line.size = min(line.size, line.small_letter_size * ratio, key=lambda size: abs(math.log(size / body)))
        if line.size > 1.2 * body and any(
                0.5 * body < line.baseline - other.baseline < 0.78 * line.size + 0.2 * other.size
                and _share_columns(line, other)
                for other in lines if other.size < 1.2 * body and not other.direction and not line.direction):
            line.size = body  # letters of that size would run into the line above
    other_lines = []
    for line in lines:
        if not any(glyph[0].isalnum() for glyph in line.glyphs) or 0.8 * body < line.size < 1.2 * body:
            line.size = body
        else:
            other_lines.append(line)
    groups = []
    for line in sorted(other_lines, key=lambda line: line.size):
        if groups and line.size <= 1.15 * groups[-1][0].size:
            groups[-1].append(line)
        else:
            groups.append([line])
    for group in groups:
        size = _weighted_median([(line.size, len(line.glyphs)) for line in group])
        for line in group:
            line.size = size


def _even_out_baselines(lines):
    """Put pieces that stand side by side on one baseline; on a photo they are off by more than on a scan."""
    lines = sorted((line for line in lines if not line.direction), key=lambda line: line.baseline)
    pairs = []  # (distance of the baselines, index, index) of lines that may be one row
    room = [math.inf] * len(lines)  # to the next line above or below the same place
    for index, line in enumerate(lines):
        for other_index in range(index + 1, len(lines)):
            other = lines[other_index]
            distance = other.baseline - line.baseline
            if distance > 3 * line.size:
                break
            if _share_columns(line, other):
                room[index], room[other_index] = min(room[index], distance), min(room[other_index], distance)
            elif distance < 0.9 * min(line.size, other.size):
                pairs.append((distance, index, other_index))
    rows = [[index] for index in range(len(lines))]  # for every line the indexes of its row
    for distance, index, other_index in sorted(pairs):
        size = min(lines[index].size, lines[other_index].size)
        is_far = distance > 0.5 * size and min(room[index], room[other_index]) < 1.8 * size
        if rows[index] is rows[other_index] or is_far:
            continue
        joined_row = rows[index] + rows[other_index]
        spans = sorted((lines[member].start, lines[member].end) for member in joined_row)
        if all(left_end <= right_start for (_, left_end), (right_start, _) in zip(spans, spans[1:])):
            for member in joined_row:
                rows[member] = joined_row
    baselines = [statistics.median(lines[member].baseline for member in row) for row in rows]
    for line, baseline in zip(lines, baselines):
        line.baseline = baseline


def _mark_bold(lines):
    """Mark the lines whose strokes are thicker than those of the body text."""
    if len(lines) < 6:
        return
    body = body_text_size(lines)
    usual_stroke = _weighted_median([(line.stroke_width / line.size, len(line.glyphs)) for line in lines])
    for line in lines:
        min_stroke = (1.2 if line.size >= body else 1.4) * usual_stroke
        line.bold = line.stroke_width / line.size > min_stroke and len(line.glyphs) > 2
        if body < line.size < 1.4 * body and not line.bold:
            line.size = body  # a little larger is how a scan distorts; a heading is much larger, or bold
        if line.confidence < SURE_CONFIDENCE:  # a signature or a logo is no heading
            line.bold, line.size = False, min(line.size, body)
    emphasized = [line for line in lines if line.bold or line.size > 1.15 * body]
    if 2 * len(emphasized) > len(lines):  # handwriting: its size says nothing
        for line in emphasized:
            line.bold, line.size = False, line.size if line.size > 2 * body else body


_SQUARE_SIGNS = "\u25a1\u25fb\u2610\u2611\u2612"  # what the reader takes a drawn box for
_SQUARE_CHINESE_WORDS = "\u53e3\u56de\u56db"  # and these, but in a Chinese text they are words


def _write_check_boxes(lines, picture, skew, dark_mask, scale):
    """Write the drawn boxes beside a text as \u2610 or \u2611: the reader leaves most of them out."""
    if not lines or dark_mask.tobytes().count(b"\0\xff") > 300_000:
        return  # no page of text has as many strokes: the grain of a photo
    is_chinese = any(len(set(_CJK_PATTERN.findall(line.text))) > 2 for line in lines)
    square_signs = _SQUARE_SIGNS if is_chinese else _SQUARE_SIGNS + _SQUARE_CHINESE_WORDS
    squares = _find_squares(dark_mask, body_text_size(lines) * scale, scale)
    if len(squares) > 1000:
        return  # a pattern
    for left, right, y, height in squares:
        width = right - left
        if any(0 < abs(other_left - left) < 2 * width and abs(other_y - y) < width / 2
               for other_left, _right, other_y, _height in squares):
            continue  # side by side they are the places of single letters, or stand for letters that a font lacks
        center = _rotate_point((left + right) / 2, y, picture, -skew)
        square = _cut_line(picture, _Box(*center, width, height, skew)).convert("L")
        limit = 255 - (_brightness_percentile(square, 0.1) + _brightness_percentile(square, 0.95)) / 2
        ink = _mask_above(ImageChops.invert(square), limit)
        inside_share, middle_share = (
            _filled_share(ink.crop((border, border, ink.width - border, ink.height - border)))
            for border in (LINE_HEIGHT // 5, LINE_HEIGHT // 3))
        if inside_share >= 0.65 or 0.05 < middle_share < 0.1:
            continue  # a full square, or a speck that leaves the answer open

        def read_sign():
            if middle_share < 0.1:
                return "\u2610"
            return _read_letter_in_box(picture, _Box(*center, 0.8 * width, 0.8 * height, skew)) or "\u2611"

        _insert_sign(lines, read_sign, left, right, y, square_signs)


def _find_squares(dark_mask, text_size, scale):
    """The drawn squares about as high as the text, as (left, right, middle, height) in pixels of the picture."""
    squares = []
    for part in _connected_parts(dark_mask):
        left, right, top, bottom = _part_bounds(part)
        width, height = right - left, bottom - top
        if not (0.6 * text_size < height < 1.8 * text_size and 0.75 * height < width < 1.33 * height
                and min(width, height) > 6):
            continue
        square = dark_mask.crop((left, top, right, bottom))
        edge, filled_shares = max(2, min(width, height) // 5), []  # how far each of the four sides is drawn
        for counts, length in ((_count_ink_by_row(square), width),
                               (_count_ink_by_row(square.transpose(Image.Transpose.TRANSPOSE)), height)):
            filled_shares += max(counts[:edge]) / length, max(counts[-edge:]) / length
        if min(filled_shares) > 0.85:  # letters have a side that is open, round or short
            squares.append((left / scale, right / scale, (top + bottom) / 2 / scale, height / scale))
    return squares


def _read_letter_in_box(picture, box):
    """The letter or digit that stands in a drawn box, as in the answers of a test; None for a tick or a cross."""
    chars, confidence = _recognize_line(_cut_line(picture, box))
    text = _joined_text(chars)
    is_letter = confidence > 0.98 and re.fullmatch(r"[^\W_kKvVxXyY]", text) and not _CJK_PATTERN.match(text)
    return text if is_letter else None


def _insert_sign(lines, read_sign, left, right, y, square_signs=_SQUARE_SIGNS):
    """Give a sign its place in the nearest line of its row, unless a letter of a word stands there.

    ``read_sign`` returns the sign; it is called only when there is a place for it.
    """
    def distance(line):
        return max(line.start - right, left - line.end)

    line = min((line for line in lines if not line.direction
                and line.baseline - line.size < y < line.baseline + 0.3 * line.size), key=distance, default=None)
    if line is None:
        return
    if distance(line) > 3 * line.size:  # the answers of a question stand in columns of their own
        lines.append(Line([(read_sign(), left, right)], line.baseline, line.size, line.small_letter_size,
                          line.stroke_width, 1.0))
        return
    middle = (left + right) / 2
    index = next((index for index, glyph in enumerate(line.glyphs) if middle < glyph[2]), len(line.glyphs))
    before, after = line.glyphs[:index], line.glyphs[index:]
    if after and after[0][1] <= middle:  # a character stands at the place of the sign
        character, start, end = after.pop(0)
        is_first, is_last = not before or before[-1][0] == " ", not after or after[0][0] == " "  # of its word
        is_read_square = character == " " or character in square_signs or character in "xX" and is_first and is_last
        if is_read_square:
            pass  # the sign takes its place
        elif is_first and end - right > 0.4 * line.size:  # the place of a letter reaches over what stands beside it
            after.insert(0, (character, start, end))
        elif is_last and left - start > (0.3 if character.isalnum() else 0.1) * line.size:
            before.append((character, start, left - 0.05 * line.size))
        else:
            return
    if before and before[-1][0] != " ":
        before.append((" ", before[-1][2], left))
    if after and after[0][0] != " ":
        character, start, end = after[0]
        start = min(max(start, right + 0.2 * line.size), end)
        after[:1] = [(" ", right, start), (character, start, end)]
    line.glyphs[:] = [*before, (read_sign(), left, right), *after]


def _belongs_to_text(rule, lines):
    """True for an underline and for letters that look like a rule."""
    x0, y0, x1, y1 = rule
    for line in lines:
        if line.direction:
            continue
        start, end = sorted((line.start, line.end))
        if y0 == y1:
            is_in_line = line.baseline - 0.8 * line.size < y0 < line.baseline + 0.35 * line.size
            if is_in_line and start - line.size < x0 and x1 < end + line.size:
                return True
        elif (start < x0 < end and y1 - y0 < 1.5 * line.size
                and line.baseline - line.size < (y0 + y1) / 2 < line.baseline + 0.3 * line.size):
            return True
    return False


def find_rules(picture):
    """The drawn rules of a picture that stands upright, without reading its text.

    Returns the rules as in Reading, the mask of what is dark in the picture, and the pixels of the mask for one of it.
    """
    dark_mask, scale = _dark_mask(picture, 0)
    return _find_rules(dark_mask, scale), dark_mask, scale


def _dark_mask(picture, skew):
    """(mask of what is darker than the paper around it, set level; its pixels for one of the picture)."""
    scale = min(1.0, DETECTION_SIDE / max(picture.size))
    size = max(1, round(picture.width * scale)), max(1, round(picture.height * scale))
    gray = picture.convert("L").resize(size, Image.Resampling.BOX)
    if abs(skew) > 0.001:
        gray = gray.rotate(math.degrees(skew), Image.Resampling.BILINEAR, fillcolor=255)
    return _mask_above(ImageChops.subtract(gray.filter(ImageFilter.BoxBlur(12)), gray), 28), scale


def _find_rules(dark_mask, scale):
    """The straight horizontal and vertical lines of the picture, as (x0, y0, x1, y1)."""
    min_length = max(20, round(0.03 * max(dark_mask.size)))
    horizontal = _join_rule_pieces(_find_rule_pieces(dark_mask, min_length))
    turned_mask = dark_mask.transpose(Image.Transpose.TRANSPOSE)  # x and y change places
    vertical = _join_rule_pieces(_find_rule_pieces(turned_mask, min_length))
    return [(start / scale, y / scale, end / scale, y / scale) for start, end, y in horizontal] + [
        (x / scale, start / scale, x / scale, end / scale) for start, end, x in vertical]


def _find_rule_pieces(mask, min_length):
    """The horizontal rules of a mask without a gap in them, as (start, end, y)."""
    width, height = mask.size

    def shifted(picture, x, y):
        return picture.crop((x, y, x + width, y + height))

    bridged = mask
    for step in (1, 2):
        bridged = ImageChops.lighter(bridged, ImageChops.darker(shifted(mask, step, 0), shifted(mask, -step, 0)))
    thick = ImageChops.lighter(bridged, shifted(bridged, 0, -1))  # a rule that is not quite level steps from row to row
    data = mask.tobytes()
    pieces = []
    # A rule keeps its darkness over its whole length.
    for part in _connected_parts(thick, rb"\xff{%d,}" % min_length):
        top, bottom = part[0][0], part[-1][0]
        start, end = min(run[1] for run in part), max(run[2] for run in part)
        thickness = bottom - top + 1
        if thickness > 14 or end - start < 4 * thickness:
            continue  # a picture, or a bar behind white text
        if any(data.count(255, row * width + start, row * width + end) > 0.35 * (end - start)
               for row in (top - 3, bottom + 3) if 0 <= row < height):
            continue  # the edge of something, or strokes of letters
        pieces.append((start, end, (top + bottom) / 2))
    return pieces


def _join_rule_pieces(pieces):
    """Join the pieces of a rule that dirt and folds break: a table with a broken rule loses its cells."""
    rules = []
    last_rule_by_row = {}
    for start, end, y in sorted(pieces):
        rule = next((last_rule_by_row[row] for row in range(int(y) - 2, int(y) + 3)
                     if row in last_rule_by_row and start - last_rule_by_row[row][1] < 12), None)
        if rule:
            rule[1] = max(rule[1], end)
        else:
            rule = [start, end, y]
            rules.append(rule)
        last_rule_by_row[int(y)] = rule
    return rules
