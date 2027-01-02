"""Read the text in scans and photos: PP-OCR models run by ONNX Runtime, on this computer only.

The steps before and after the models follow RapidOCR (Apache-2.0), rewritten for Pillow and plain Python.
Pictures are handled as whole rows of bytes: a loop over single pixels would take longer than the models.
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

DETECTION_SIDE = 1600
LINE_HEIGHT = 48
MAX_LINE_WIDTH = 3200
MAX_LINES = 1500
MIN_CONFIDENCE = 0.5
SURE = 0.85  # printed text is seldom below

THREADS = min(4, max(1, (os.cpu_count() or 1) - 1))  # one is left for the window
_CJK = re.compile("[\u1100-\u11ff\u2e80-\u30ff\u3130-\u318f\u3400-\u9fff\uac00-\ud7af\uf900-\ufaff]")
_WIDE = {code: code - 0xFEE0 for code in range(0xFF01, 0xFF5F)} | {0x3000: 0x20, 0x3002: ord("."), 0x3001: ord(",")}


@dataclass
class Line:
    """One text line of a picture that stands upright; x and y are pixels of it."""

    glyphs: list[tuple[str, float, float]]  # (character, start, end) along the line
    baseline: float
    size: float
    core: float  # the font size again, judged by the height of the small letters alone
    stroke: float  # mean width of the strokes
    confidence: float
    direction: int = 0  # 0 reads to the right, 1 upwards, -1 downwards
    bold: bool = False

    @property
    def text(self):
        return "".join(glyph[0] for glyph in self.glyphs)


@dataclass
class Reading:
    lines: list[Line]
    rules: list[tuple[float, float, float, float]]
    width: int
    height: int
    turned: int  # degrees, counter-clockwise, that set the picture upright
    unread: bool  # much of the text is too faint, or in a script the reader does not know


@dataclass
class _Box:
    x: float  # centre
    y: float
    width: float  # along the text
    height: float
    angle: float  # radians, clockwise on the screen


def _models():
    root = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parents[3]))
    return root / "assets" / "ocr"


@lru_cache(maxsize=1)
def _finder():
    return OnnxModel(_models() / "finder.onnx", THREADS, [(b"map", c_uint8)])


@lru_cache(maxsize=1)
def _reader():
    return OnnxModel(_models() / "reader.onnx", 1, [(b"best", c_int64), (b"chance", c_float)])


@lru_cache(maxsize=1)
def _alphabet():
    return ["", *(_models() / "characters.txt").read_text("utf-8").split("\n"), " "]


@lru_cache(maxsize=1)
def _pool():
    return ThreadPoolExecutor(THREADS, thread_name_prefix="ocr")


def _run(model, picture):
    return model.run(picture.convert("RGB").tobytes("raw", "BGR"), *picture.size)


def _level(picture, share):
    """The value below which this share of the pixels lies."""
    counts = list(accumulate(picture.histogram()))
    return min(255, bisect_right(counts, share * counts[-1]))


def _above(picture, limit):
    """Mask of the pixels over a limit: 255 there, 0 elsewhere."""
    return picture.point([255 * (value > limit) for value in range(256)])


def _share(mask):
    """How much of a mask is set, from 0 to 1."""
    return mask.histogram()[255] / (mask.width * mask.height)


def _parts(mask, run=rb"\xff+"):
    """The connected parts of a mask, each as a list of its horizontal runs (row, start, end)."""
    stride = mask.width + 1  # an empty column at the end keeps the rows apart
    runs = []
    for match in re.finditer(run, mask.crop((0, 0, stride, mask.height)).tobytes()):
        row, start = divmod(match.start(), stride)
        runs.append((row, start, match.end() - row * stride))
    parent = list(range(len(runs)))

    def root(run):
        while parent[run] != run:
            parent[run] = parent[parent[run]]
            run = parent[run]
        return run

    first = 0  # run of the row above that may touch this one
    for index, (row, start, end) in enumerate(runs):
        while runs[first][0] < row - 1 or runs[first][0] == row - 1 and runs[first][2] < start:
            first += 1
        other = first
        while runs[other][0] == row - 1 and runs[other][1] <= end:
            parent[root(other)] = root(index)
            other += 1
    parts = defaultdict(list)
    for index, run in enumerate(runs):
        parts[root(index)].append(run)
    return list(parts.values())


def _bounds(part):
    """Left, right, top and bottom of a part."""
    return min(run[1] for run in part), max(run[2] for run in part), part[0][0], part[-1][0] + 1


def _hull(points):
    """Convex hull (monotone chain) of sorted points."""
    def half(points):
        chain = []
        for p in points:
            while len(chain) > 1 and ((chain[-1][0] - chain[-2][0]) * (p[1] - chain[-2][1])
                                      - (chain[-1][1] - chain[-2][1]) * (p[0] - chain[-2][0])) <= 0:
                chain.pop()
            chain.append(p)
        return chain[:-1]
    return half(points) + half(points[::-1])


def _extent(points, angle):
    """The box of points around the given direction."""
    cos, sin = math.cos(angle), math.sin(angle)
    u, v = [cos * x + sin * y for x, y in points], [cos * y - sin * x for x, y in points]
    left, right, top, bottom = min(u), max(u), min(v), max(v)
    along, across = (left + right) / 2, (top + bottom) / 2
    return _Box(cos * along - sin * across, sin * along + cos * across, right - left, bottom - top, angle)


def _smallest_box(points):
    """The smallest box around a convex hull; its angle lies between -45 and 45 degrees."""
    angles = {round((math.atan2(b[1] - a[1], b[0] - a[0]) + math.pi / 4) % (math.pi / 2) - math.pi / 4, 4)
              for a, b in zip(points, points[1:] + points[:1])}
    return min((_extent(points, angle) for angle in sorted(angles)), key=lambda box: box.width * box.height)


def _outline(part):
    """The convex hull of a part."""
    sides = {}
    for row, start, end in part:
        left, right = sides.get(row, (start, end))
        sides[row] = min(left, start), max(right, end)
    return _hull(sorted({(x, y) for row, edges in sides.items() for x in edges for y in (row, row + 1)}))


def _detect(picture):
    """Boxes of the text lines, in pixels of the picture, and the skew of the page."""
    ratio = min(DETECTION_SIDE / max(picture.size), 2.0)
    width, height = (max(32, round(side * ratio / 32) * 32) for side in picture.size)
    (heat, _width), = _run(_finder(), picture.resize((width, height), Image.Resampling.BILINEAR, reducing_gap=2.0))
    x_scale, y_scale = picture.width / width, picture.height / height
    found = []
    for part in _parts(_above(Image.frombuffer("L", (width, height), heat, "raw", "L", 0, 1), 0.3 * 255)):
        if sum(end - start for _row, start, end in part) < 12:
            continue
        hull = _outline(part)
        box = _smallest_box(hull)
        if min(box.width, box.height) < 3 or sum(
                sum(heat[row * width + start:row * width + end]) for row, start, end in part) < 0.45 * 255 * box.width * box.height:
            continue
        found.append((box, hull))
    found = sorted(found, key=lambda pair: -max(pair[0].width, pair[0].height))[:MAX_LINES]
    # A short word does not show its own slope: it takes the one of the page.
    long = [(box.angle, max(box.width, box.height)) for box, _hull in found
            if max(box.width, box.height) > 5 * min(box.width, box.height)]
    skew = _weighted_median(long) if long else 0.0
    found = [box if max(box.width, box.height) > 5 * min(box.width, box.height) else _extent(hull, skew) for box, hull in found]
    return [_Box(box.x * x_scale, box.y * y_scale, box.width * x_scale, box.height * y_scale, box.angle) for box in _grown(found)], skew


def _grown(boxes):
    """The boxes of whole letters: the finder marks the core of a line only. None grows into its neighbour in the row."""
    grow = [1.6 * box.width * box.height / (2 * (box.width + box.height)) for box in boxes]
    before, after = grow[:], grow[:]
    order = sorted(range(len(boxes)), key=lambda index: boxes[index].y)
    for place, index in enumerate(order):
        box = boxes[index]
        cos, sin = math.cos(box.angle), math.sin(box.angle)
        for other in order[place + 1:]:
            x, y = boxes[other].x - box.x, boxes[other].y - box.y
            if y > box.width + box.height:
                break
            if abs(cos * y - sin * x) > 0.5 * min(box.height, boxes[other].height):
                continue
            if max(box.width / box.height, boxes[other].width / boxes[other].height) < 0.6:
                continue  # two lines that run upwards
            left, right = (index, other) if x > 0 else (other, index)
            room = max(0.0, abs(cos * x + sin * y) - (box.width + boxes[other].width) / 2) / 2
            after[left], before[right] = min(after[left], room), min(before[right], room)
    grown = []
    for box, more, start, end in zip(boxes, grow, before, after):
        shift = (end - start) / 2
        grown.append(_Box(box.x + shift * math.cos(box.angle), box.y + shift * math.sin(box.angle),
                          box.width + start + end, box.height + 2 * more, box.angle))
    return grown


def _weighted_median(pairs):
    total, half = 0.0, sum(weight for _value, weight in pairs) / 2
    for value, weight in sorted(pairs):
        total += weight
        if total >= half:
            break
    return value


def _cut(picture, box):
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
    along, down = box.width / width / shrink, box.height / LINE_HEIGHT / shrink
    fill = _level(part.convert("L"), 0.5)
    return part.transform((width, LINE_HEIGHT), Image.Transform.AFFINE, (
        cos * along, -sin * down, x - cos * along * width / 2 + sin * down * LINE_HEIGHT / 2,
        sin * along, cos * down, y - sin * along * width / 2 - cos * down * LINE_HEIGHT / 2,
    ), Image.Resampling.BILINEAR, fillcolor=fill if part.mode == "L" else (fill,) * 3)


# Look-alikes of fonts without serifs: "JI." is the street "Jl.", "lbu" is "Ibu", "MiIik" is "Milik".
_STREET = re.compile(r"\bJI(?=\.)")
_FIRST = re.compile(r"\bl(?!hes?\b|ze|j[eu])(?=[bcdfghjkmnpqrstvwxz][a-z]*[aeiou])")  # not "lbs", "lfd."; "lhe", "lze", "ljudi" are words
_INSIDE = re.compile(r"(?<=[aeiou])I(?=[aeiou])")  # not "LinkedIn", "McIlroy", "userId", or "by Ibn" without its space
# The same between letters and digits. A digit gives way to a letter only where the reader was not sure of it: "B1G1F" is a code.
# "2oo6" and "6o.ooo" are numbers; "3O2" is oxygen and "25o" an angle.
_NUMBER = re.compile(r"(?<![^\W_])(?!(?:\d+O\d|\d{1,3}o)(?![^\W_]|[.,][\doO]))\d[\doO]*(?:[.,][\doO]+)*(?![^\W_])")
_ONE = re.compile(r"(?<![^\W\d_])l(?=[.,]?\d{2,}(?![^\W\d_])| of \d)")  # "l662", "Page l of 3"; not "l10n"
_DOLLAR = re.compile(r"(?<![^\W_])S(?=\d{1,3}(?:,\d{3})+(?!\d))")  # "S250,000"
_UNSURE = [(re.compile(r"(?<![^\W_])0?(?:[^\W\d_]0?){2,}(?![^\W_])"), "0", "O"),  # "CHICAG0", "0UT"
           (re.compile(r"(?:[a-z]{2}|\bm)1(?!\d)|(?<![^\W_])1(?=bs?\b)"), "1", "l"),  # "wil1", "5 m1", "12 1bs"; not "x1"
           (re.compile(r"(?<![a-z\d])1(?=[A-Z])"), "1", "I")]  # "SPEC1F1CATION"


def _look_alikes(text, chances=()):
    text = _STREET.sub("Jl", text)
    text = _INSIDE.sub("l", _FIRST.sub("I", text))
    text = _DOLLAR.sub("$", _ONE.sub("1", text))
    text = _NUMBER.sub(lambda number: re.sub("[oO]", "0", number[0]) if sum(map(str.isalnum, number[0])) > 2 else number[0], text)
    for pattern, digit, letter in _UNSURE if chances else ():
        for found in pattern.finditer(text):
            for place in range(*found.span()):
                if text[place] == digit and chances[place] < SURE:
                    small = letter == "O" and any(map(str.islower, text[max(0, place - 1):place + 2]))
                    text = text[:place] + (letter.lower() if small else letter) + text[place + 1:]
    return text


def _plain(character):
    """The letter below an accent; None for what has none."""
    letter = "i" if character == "\u0131" else unicodedata.normalize("NFD", character)[0]
    return letter if letter != character and letter.isascii() and letter.isalpha() else None


def _without_stray_accents(readings):
    """Dirt over a letter reads as an unsure accent: taken away where a page has hardly any accents, and few of them are sure."""
    accents = [mark[2] >= SURE for marks, _confidence in readings for mark in marks if _plain(mark[0])]
    if 2 * sum(accents) >= len(accents) or 100 * len(accents) > sum(len(marks) for marks, _confidence in readings):
        return readings
    return [([(mark[2] < SURE and _plain(mark[0]) or mark[0], *mark[1:]) for mark in marks], confidence) for marks, confidence in readings]


def _recognize(line):
    """([(character, x, chance)], confidence) of a cut line."""
    (best, steps), (chances, _steps) = _run(_reader(), line)
    alphabet, width = _alphabet(), line.width / steps
    text, centres, sure, place = [], [], [], 0
    for character, group in groupby(best):
        end = place + len(list(group))
        if character:
            text.append(alphabet[character])
            centres.append((place + end) / 2 * width)
            sure.append(chances[place])
        place = end
    if not text:
        return [], 0.0
    if not _CJK.search("".join(text)):
        text = [character.translate(_WIDE) for character in text]
        text = _look_alikes("".join(text), sure) if all(len(character) == 1 for character in text) else text
    return list(zip(text, centres, sure)), statistics.fmean(sure)


def _read_lines(picture, boxes, known=()):
    """Cut and read lines on all threads: a session of one thread, run in parallel, is the fastest way.

    `known` holds the lines that were read before, by the id of their box.
    """
    done = dict(known)
    new = [box for box in boxes if id(box) not in done]
    cuts = list(_pool().map(lambda box: _cut(picture, box), new))
    for count, (box, cut, reading) in enumerate(zip(new, cuts, _pool().map(_recognize, cuts)), 1):
        done[id(box)] = cut, reading
        if count % 5 == 0:
            progress.report(count, len(cuts))  # a dense page takes minutes on an old computer
    return [done[id(box)][0] for box in boxes], [done[id(box)][1] for box in boxes]


def _row_counts(mask):
    """How many pixels of every row are set."""
    data, width = mask.tobytes(), mask.width
    return [data.count(255, start, start + width) for start in range(0, len(data), width)]


_LONG, _LONG_AT_EDGE = (re.compile(rb"\xff{%d,}" % length) for length in (LINE_HEIGHT, LINE_HEIGHT // 3))


def _ink(line):
    """Mask of the strokes in a cut line, without the rules around the text."""
    gray = line.convert("L")
    width, height = gray.size
    dark, middle, light = (_level(gray, share) for share in (0.03, 0.5, 0.97))
    if light - middle > middle - dark:
        gray = ImageChops.invert(gray)  # white on black
    # The paper has shadows: take its shade from every tile of the line.
    paper = Image.new("L", (math.ceil(width / 32), 3))
    paper.putdata([_level(gray.crop((x, y, min(x + 32, width), y + 16)), 0.8) for y in range(0, height, 16) for x in range(0, width, 32)])
    away = ImageChops.subtract(paper.resize(line.size, Image.Resampling.BILINEAR), gray)
    mask = _above(away, max(16, 0.4 * _level(away, 0.99)))
    # No letter has a stroke this long: a rule that runs a little down or up through the line, and its rest at the edge.
    data, edge = mask.tobytes(), height // 8 * width
    parts = (_LONG_AT_EDGE, data[:edge]), (_LONG, data[edge:-edge]), (_LONG_AT_EDGE, data[-edge:])
    mask = Image.frombytes("L", mask.size, b"".join(long.sub(lambda run: bytes(len(run[0])), part) for long, part in parts))
    share = [count / width for count in _row_counts(mask)]
    rules = [part > 0.75 for part in share]
    rules = [rule or above and part > 0.4 for rule, above, part in zip(rules, [False, *rules], share)]
    rules = [rule or below and part > 0.4 for rule, below, part in zip(rules, [*rules[1:], False], share)]
    for row, rule in enumerate(rules):
        if rule:
            mask.paste(0, (0, row, width, row + 1))
    columns = mask.resize((width, 1), Image.Resampling.BOX)
    if columns.getextrema()[1] > 0.85 * 255:
        mask.paste(0, (0, 0), _above(columns, 0.85 * 255).resize(mask.size, Image.Resampling.NEAREST))
    return mask


def _measure(line, marks):
    """Place the characters of a line by its ink; returns glyphs, base line, two font sizes and the stroke width in its pixels."""
    mask = _ink(line)
    # All letters have ink at the height of the small ones; a rule or the next line has it above or below.
    top, bottom = _core(_row_counts(mask)) or (0, mask.height)
    columns = bytes(mask.crop((0, top, mask.width, bottom)).getprojection()[0])
    start, end = (columns.find(1), columns.rfind(1) + 1) if 1 in columns else (0, line.width)
    words, word = [], []
    for mark in marks:
        if mark[0].isspace():
            if word:
                words.append(word)
            word = []
        else:
            word.append(mark)
    if word:
        words.append(word)
    words = _part_words(words, bytes(mask.getprojection()[0]))
    glyphs, left = [], min(start, words[0][0][1])
    for index, word in enumerate(words):
        if index + 1 < len(words):
            right, following = _gap(columns, word[-1][1], words[index + 1][0][1])
        else:
            right = following = max(end, word[-1][1])
        edges = [left, *((a[1] + b[1]) / 2 for a, b in zip(word, word[1:])), right]
        glyphs += [(mark[0], a, b) for mark, a, b in zip(word, edges, edges[1:])]
        if index + 1 < len(words):
            glyphs.append((" ", right, following))
        left = following
    # Both halves count: a bold label in front of plain text is no bold line.
    middle = (mask.width + 1) // 2
    halves = [mask.crop((start, 0, end, mask.height)).tobytes() for start, end in ((0, middle), (middle, mask.width))]
    stroke = min(half.count(255) / max(1, half.count(b"\x00\xff")) for half in halves)
    return glyphs, *_type_size(mask, "".join(glyph[0] for glyph in glyphs)), stroke


def _part_words(words, columns):
    """Part words at white as wide as the spaces of the line: the reader misses some beside brackets, commas and values."""
    def white(before, after):
        start, end = _gap(columns, before[1], after[1])
        return end - start

    spaces = [white(a[-1], b[0]) for a, b in zip(words, words[1:])]
    least = max(0.6 * statistics.median(spaces), LINE_HEIGHT / 10) if len(spaces) > 1 else math.inf
    close = [white(a, b) for word in words for a, b in zip(word, word[1:]) if a[0].isalnum() and b[0].isalnum()]
    wide = 3 * max(1, statistics.median(close)) if close else math.inf

    def apart(before, after):
        pair = before[0] + after[0]
        if re.match(r"[,;:)\]][^\W\d]|[^\W\d][(\[]", pair):
            return white(before, after) >= least
        # A label and what stands in its field, far from it: "DATE3/23/91", "yesX". A new kind of sign makes it surer.
        new = before[0].isdigit() != after[0].isdigit() or before[0].islower() and after[0].isupper()
        return pair.isalnum() and white(before, after) >= max(wide, LINE_HEIGHT * (0.18 if new else 0.4))

    parted = []
    for word in words:
        parted.append(word[:1])
        for before, after in zip(word, word[1:]):
            if apart(before, after):
                parted.append([])
            parted[-1].append(after)
    return parted


def _gap(columns, left, right):
    """The widest white gap between two characters, as (start, end)."""
    low, high = int(left), max(int(left) + 1, math.ceil(right))
    widest = max(re.finditer(rb"\x00+", columns[low:high]), key=lambda white: white.end() - white.start(), default=None)
    if widest is None:
        middle = (left + right) / 2
        return middle, middle
    return low + widest.start(), low + widest.end()


def _core(rows):
    """First and last row (exclusive) of the small letters, where most ink is; None without ink."""
    least = 0.4 * sorted(rows)[-3]
    core = [row for row, count in enumerate(rows) if count >= least]
    return (core[0], core[-1] + 1) if any(rows) else None


def _type_size(mask, text):
    """Base line, font size and core size of a line, from the rows its ink covers and the letters it holds."""
    rows = _row_counts(mask)
    if not any(rows):
        return LINE_HEIGHT * 0.75, LINE_HEIGHT * 0.65, LINE_HEIGHT * 0.65
    top, bottom = _core(rows)
    letters = [c for c in text if c.isalnum()]
    high = 2 * sum(not re.match(r"[^\W\dA-Zbdfhklt_]", c) for c in letters) > len(letters)
    small = (bottom - top) / (0.7 if high else 0.48)
    few = max(1, 0.01 * mask.width)
    while top > 0 and rows[top - 1] >= few:
        top -= 1
    while bottom < len(rows) and rows[bottom] >= few:
        bottom += 1
    tall = bool(re.search(r"[^\W_a-z]|[bdfhkl()]", text))
    low = bool(re.search(r"[gjpqy()]", text))
    size = (bottom - top) / ((0.72 if tall else 0.52) + (0.2 if low else 0))
    if len(letters) < 3 or small < 0.6 * size:  # one or two letters, or faint ones, do not show their core
        small = size
    size = min(1.2 * small, size)
    return bottom - (0.2 * size if low else 0), size, small


def recognize_text(picture) -> Reading:
    """Find and read the text lines and the drawn rules of a picture, turned upright."""
    picture = picture if picture.mode in {"L", "RGB"} else picture.convert("RGB")
    light = _level(picture.convert("L"), 0.999)
    if light < 170:  # a photo taken in the dark: its paper is grey, and the finder misses most of it
        picture = picture.point([min(255, value * 255 // max(64, light)) for value in range(256)] * len(picture.getbands()))
    boxes, skew = _detect(picture)
    turned = 0
    tall = sum(box.height for box in boxes if box.height > 1.5 * box.width)
    if tall > 2 * sum(box.width for box in boxes if box.width > 1.5 * box.height):
        # Most lines run up or down the page: lay it on its side.
        picture, turned = picture.transpose(Image.Transpose.ROTATE_90), 90
        boxes, skew = _detect(picture)  # again: in lines that run up or down it misses single digits
    boxes.sort(key=lambda box: -box.width)
    sample, known = [box for box in boxes if box.width > 2 * box.height][:6], {}
    if sample:
        cuts, readings = _read_lines(picture, sample)
        known = {id(box): pair for box, pair in zip(sample, zip(cuts, readings))}
        sure = statistics.mean(confidence for _marks, confidence in readings)
        if sure < 0.9:
            over = list(_pool().map(lambda cut: _recognize(cut.transpose(Image.Transpose.ROTATE_180)), cuts))
            if statistics.mean(confidence for _marks, confidence in over) > sure + 0.1:
                width, height, turned = *picture.size, turned + 180
                picture, known = picture.transpose(Image.Transpose.ROTATE_180), {}
                boxes = [_Box(width - box.x, height - box.y, box.width, box.height, box.angle) for box in boxes]
    dark, ratio = _dark(picture, skew)
    boxes, lone = _with_lone_signs(picture, boxes, skew, dark, ratio)
    lines = _without_stray_signs(_lines(picture, boxes, skew, known | lone))
    _settle(lines)
    _mark_bold(lines)
    _write_check_boxes(lines, picture, skew, dark, ratio)
    rules = [rule for rule in _rules(dark, ratio) if not _is_stroke(rule, lines)]
    return Reading(lines, rules, *picture.size, turned, _is_unread(boxes, lines))


def _with_lone_signs(picture, boxes, skew, dark, ratio):
    """Add the digits and crosses that stand alone in a row: the finder misses some, or takes a column of them for one line.

    Returns the boxes, and the new ones read, by id.
    """
    usual = statistics.median([box.height for box in boxes if box.width > 2 * box.height] or [0]) * ratio
    free, rows, tall = dark.copy(), [], []
    for box in boxes:
        x, y = _turned(box.x, box.y, picture, skew)
        place = tuple(round(side * ratio) for side in (x - box.width / 2, y - box.height / 2, x + box.width / 2, y + box.height / 2))
        if box.height > max(1.5 * box.width, 1.6 * usual / ratio):
            tall.append((box, place))
            continue
        if box.width > box.height:
            rows.append((y * ratio, box.height * ratio))
        free.paste(0, place)
    free = free.filter(ImageFilter.MaxFilter(3))  # joins the pieces of a faint digit
    if not rows or free.tobytes().count(b"\0\xff") > 50_000:  # the grain of a photo
        return boxes, {}
    parts = []  # (the tall box that holds it, its own box), or None for these
    for part in _parts(free):
        left, right, top, bottom = _bounds(part)
        height, x, y = bottom - top, (left + right) / 2, (top + bottom) / 2
        if height < 0.3 * usual:
            continue
        column = next((box for box, (x0, y0, x1, y1) in tall if x0 <= x < x1 and y0 <= y < y1), None)
        size = max((size for level, size in rows if abs(level - y) < 0.25 * size and 0.5 * size < height < 1.05 * size), default=column and usual)
        around = free.crop((round(left - 0.6 * height), top, round(right + 0.6 * height), bottom)).histogram()[255]
        alone = size and right - left <= height < 1.1 * size and around < 1.1 * sum(end - start for _row, start, end in part)
        parts.append((column, alone and _Box(*_turned(x / ratio, y / ratio, picture, -skew), (right - left + 0.6 * size) / ratio, size / ratio, skew)))
    signs = [sign for _column, sign in parts if sign]
    lone = {id(sign): (cut, reading) for sign, cut, reading in zip(signs, *_read_lines(picture, signs))
            if reading[1] > 0.98 and re.fullmatch(r"[\dxX]+", "".join(mark[0] for mark in reading[0]))}
    gone = set()
    for box, _place in tall:
        held = {id(sign) for column, sign in parts if column is box}
        gone |= {id(box)} if len(held) > 1 and held <= lone.keys() else held  # a column of signs, or a line that runs upwards
    return [box for box in boxes + [sign for sign in signs if id(sign) in lone] if id(box) not in gone], lone


def _turned(x, y, picture, angle):
    """A place after the page is turned by an angle around its centre."""
    x, y = x - picture.width / 2, y - picture.height / 2
    cos, sin = math.cos(angle), math.sin(angle)
    return picture.width / 2 + cos * x + sin * y, picture.height / 2 - sin * x + cos * y


def _without_stray_signs(lines):
    """Dashes, dirt and plot marks of a Latin page read as a few Chinese signs."""
    signs = sum(bool(_CJK.match(glyph[0])) for line in lines for glyph in line.glyphs)
    if not signs or signs > 0.05 * sum(glyph[0].isalnum() for line in lines for glyph in line.glyphs):
        return lines
    kept = []
    for line in lines:
        signs = {glyph[0] for glyph in line.glyphs if _CJK.match(glyph[0])}
        if len(signs - {"\u4e00"}) > 2:  # a Chinese name: dirt gives one or two signs
            kept.append(line)
        elif not signs or any(glyph[0].isalnum() and not _CJK.match(glyph[0]) for glyph in line.glyphs):
            line.glyphs[:] = [("-" if character == "\u4e00" else character, *place) for character, *place in line.glyphs]
            kept.append(line)
    return kept


def _is_unread(boxes, lines):
    """True when a third of the text areas gave no or hardly any characters for their length."""
    thin = sum(len(line.glyphs) < 0.8 * abs(line.glyphs[-1][2] - line.glyphs[0][1]) / line.size - 4 for line in lines)
    return len(boxes) > 5 and bool(3 * (len(boxes) - len(lines) + thin) > len(boxes))


def _lines(picture, boxes, skew, known):
    """Read every box and give its characters a place on the page, with the skew taken out."""
    # A lone "1" is taller than wide as well, but no taller than the lines around it.
    usual = statistics.median([box.height for box in boxes if box.width > 2 * box.height] or [0])
    upright = [box for box in boxes if box.height <= max(1.5 * box.width, 1.6 * usual)]
    cuts, readings = _read_lines(picture, upright, known)
    readings = _without_stray_accents(readings)
    lines, bullets = [], []
    margins = _pool().map(lambda box: _cut(picture, _beside(box)), upright)
    for box, cut, margin, (marks, confidence) in zip(upright, cuts, margins, readings):
        text = "".join(mark[0] for mark in marks)
        if confidence < MIN_CONFIDENCE or not text.strip():
            continue
        # A speck: no letter is this small beside the others. A dash is, and so is a sign the reader is sure of.
        least = 0.98 if box.height < 0.45 * usual else SURE if box.height < 0.6 * usual else 0
        if confidence < least and 0 < sum(map(str.isalnum, text.replace("\u4e00", "-"))) < 4:
            continue
        glyphs, baseline, size, core, stroke = _measure(cut, marks)
        x, y = _turned(box.x, box.y, picture, skew)
        left, along, down = x - box.width / 2, box.width / cut.width, box.height / LINE_HEIGHT
        glyphs = [(c, left + a * along, left + b * along) for c, a, b in glyphs]
        bullet = _bullet(margin, cut, marks[0][1], baseline, size) if glyphs[0][0].isalnum() else None
        if bullet is not None:
            start, end = (left + side * along for side in bullet)
            first, _start, stop = glyphs[0]
            glyphs[0] = first, min(max(_start, end + 0.2 * size * down), stop), stop
            bullets.append((start, len(lines)))
        lines.append(Line(glyphs, y - box.height / 2 + baseline * down, size * down, core * down, stroke * along, confidence))
    for start, index in bullets:
        # A speck stands alone; the points of a list stand under each other.
        line = lines[index]
        if sum(abs(other - start) < 0.5 * line.size for other, _index in bullets) > 1:
            line.glyphs[:0] = [("•", start, start + 0.3 * line.size), (" ", start + 0.3 * line.size, line.glyphs[0][1])]
    # Text that runs up or down beside the rest: read it both ways and take the surer one.
    sides = [box for box in boxes if box.height > max(1.5 * box.width, 1.6 * usual)]
    ways = [_read_lines(picture, [_Box(box.x, box.y, box.height, box.width, box.angle + way * math.pi / 2)
                                  for box in sides]) for way in (-1, 1)] if sides else []
    for index, box in enumerate(sides):
        way = max((0, 1), key=lambda way: ways[way][1][index][1])
        cut, (marks, confidence) = ways[way][0][index], ways[way][1][index]
        text = "".join(mark[0] for mark in marks).strip()
        if confidence < 0.8 or len(text) < 3:
            continue
        glyphs, baseline, size, core, stroke = _measure(cut, marks)
        x, y = _turned(box.x, box.y, picture, skew)
        along, down = box.height / cut.width, box.width / LINE_HEIGHT
        if way == 0:  # upwards
            start, base = y + box.height / 2, x - box.width / 2 + baseline * down
            glyphs = [(c, start - a * along, start - b * along) for c, a, b in glyphs]
        else:
            start, base = y - box.height / 2, x + box.width / 2 - baseline * down
            glyphs = [(c, start + a * along, start + b * along) for c, a, b in glyphs]
        lines.append(Line(glyphs, base, size * down, core * down, stroke * along, confidence, 1 if way == 0 else -1))
    for line in lines:  # a letter cut by the edge of the picture has its middle outside: the layout would leave it out
        edge = picture.height if line.direction else picture.width
        line.glyphs[:] = [(sign, min(max(0, start), edge), min(max(0, end), edge)) for sign, start, end in line.glyphs]
    return lines


def body_text_size(lines):
    """The size of most characters."""
    return _weighted_median([(line.size, len(line.glyphs)) for line in lines])


_MARGIN = 3  # line heights left of a line in which its bullet may stand


def _beside(box):
    """The place in front of a line."""
    away = (box.width + _MARGIN * box.height) / 2
    return _Box(box.x - away * math.cos(box.angle), box.y - away * math.sin(box.angle), _MARGIN * box.height, box.height, box.angle)


def _bullet(margin, line, letter, baseline, size):
    """Start and end of a bullet in front of the first letter, seen from the start of the line; None without one.

    The finder takes such a small mark for dirt, the reader leaves it out.
    """
    gray = line.convert("L")
    paper, width = _level(gray, 0.5), margin.width + max(0, int(letter - 0.2 * size))
    front = Image.new("L", (width, gray.height))
    front.paste(margin.convert("L"))
    front.paste(gray, (margin.width, 0))
    away = front.point([abs(value - paper) for value in range(256)])
    most = away.getextrema()[1]
    if most < 60:
        return None
    parts = [part for part in _parts(_above(away, 0.5 * most))
             if sum(end - start for _row, start, end in part) > 4 and max(run[2] for run in part) < width]  # what runs on is the letter
    if not parts:
        return None
    mark = max(parts, key=lambda part: max(run[2] for run in part))
    left, right, top, bottom = min(run[1] for run in mark), max(run[2] for run in mark), mark[0][0], mark[-1][0] + 1
    width, height, middle = right - left, bottom - top, (top + bottom) / 2
    if not (0.12 * size < min(width, height) and max(width, height) < 0.6 * size and max(width, height) < 1.7 * min(width, height)
            and baseline - 0.6 * size < middle < baseline - 0.12 * size and left > 1):
        return None
    if sum(end - start for _row, start, end in mark) < 0.55 * width * height or any(
            max(run[2] for run in part) > left - 0.5 * size and part is not mark for part in parts):
        return None  # a letter, or more than one thing
    return left - margin.width, right - margin.width


def _settle(lines):
    """Give lines of one row the same base line, and lines of nearly one size the same size."""
    if not lines:
        return
    body = body_text_size(lines)
    ratio = statistics.median(line.size / line.core for line in lines)
    for line in lines:
        # Noise, brackets and formulas mislead one measure at a time: believe the one nearer to the body text.
        line.size = min(line.size, line.core * ratio, key=lambda size: abs(math.log(size / body)))
        if line.size > 1.2 * body and any(
                0.5 * body < line.baseline - other.baseline < 0.78 * line.size + 0.2 * other.size
                and other.glyphs[0][1] < line.glyphs[-1][2] and line.glyphs[0][1] < other.glyphs[-1][2]
                for other in lines if other.size < 1.2 * body and not other.direction and not line.direction):
            line.size = body  # letters of that size would run into the line above
    rest = []
    for line in lines:
        if not any(glyph[0].isalnum() for glyph in line.glyphs) or 0.8 * body < line.size < 1.2 * body:
            line.size = body
        else:
            rest.append(line)
    rest.sort(key=lambda line: line.size)
    group = []
    for line in [*rest, None]:
        if group and (line is None or line.size > 1.15 * group[0].size):
            size = _weighted_median([(member.size, len(member.glyphs)) for member in group])
            for member in group:
                member.size = size
            group = []
        group.append(line)
    _join_rows(sorted((line for line in lines if not line.direction), key=lambda line: line.baseline))


def _join_rows(lines):
    """Put pieces that stand side by side on one base line; on a photo they are off by more than on a scan."""
    pairs = []
    room = [math.inf] * len(lines)  # to the next line above or below the same place
    for index, line in enumerate(lines):
        for other in range(index + 1, len(lines)):
            step = lines[other].baseline - line.baseline
            if step > 3 * line.size:
                break
            if line.glyphs[0][1] < lines[other].glyphs[-1][2] and lines[other].glyphs[0][1] < line.glyphs[-1][2]:
                room[index], room[other] = min(room[index], step), min(room[other], step)
            elif step < 0.9 * min(line.size, lines[other].size):
                pairs.append((step, index, other))
    rows = [[index] for index in range(len(lines))]
    for step, index, other in sorted(pairs):
        size = min(lines[index].size, lines[other].size)
        if rows[index] is rows[other] or step > 0.5 * size and min(room[index], room[other]) < 1.8 * size:
            continue
        spans = sorted((lines[member].glyphs[0][1], lines[member].glyphs[-1][2]) for member in rows[index] + rows[other])
        if all(left[1] <= right[0] for left, right in zip(spans, spans[1:])):
            joined = rows[index] + rows[other]
            for member in joined:
                rows[member] = joined
    levels = [statistics.median(lines[member].baseline for member in row) for row in rows]
    for line, level in zip(lines, levels):
        line.baseline = level


def _mark_bold(lines):
    """Mark the lines whose strokes are thicker than those of the body text."""
    if len(lines) < 6:
        return
    body = body_text_size(lines)
    usual = _weighted_median([(line.stroke / line.size, len(line.glyphs)) for line in lines])
    for line in lines:
        line.bold = line.stroke / line.size > (1.2 if line.size >= body else 1.4) * usual and len(line.glyphs) > 2
        if body < line.size < 1.4 * body and not line.bold:
            line.size = body  # a little larger is how a scan distorts; a heading is much larger, or bold
        if line.confidence < SURE:  # a signature or a logo is no heading
            line.bold, line.size = False, min(line.size, body)
    loud = [line for line in lines if line.bold or line.size > 1.15 * body]
    if 2 * len(loud) > len(lines):  # handwriting: its size says nothing
        for line in loud:
            line.bold, line.size = False, line.size if line.size > 2 * body else body


_SQUARES = "\u25a1\u25fb\u2610\u2611\u2612"  # what the reader takes a drawn box for
_SQUARE_WORDS = "\u53e3\u56de\u56db"  # and these, but in a Chinese text they are words


def _write_check_boxes(lines, picture, skew, dark, ratio):
    """Write the drawn boxes beside a text as \u2610 or \u2611: the reader leaves most of them out."""
    if not lines or dark.tobytes().count(b"\0\xff") > 300_000:  # no page of text has as many strokes: the grain of a photo
        return
    squares = _SQUARES if any(len(set(_CJK.findall(line.text))) > 2 for line in lines) else _SQUARES + _SQUARE_WORDS
    size, found = body_text_size(lines) * ratio, []
    for part in _parts(dark):
        left, right, top, bottom = _bounds(part)
        width, height = right - left, bottom - top
        if not (0.6 * size < height < 1.8 * size and 0.75 * height < width < 1.33 * height and min(width, height) > 6):
            continue
        box = dark.crop((left, top, right, bottom))
        edge, sides = max(2, min(width, height) // 5), []
        for counts, length in ((_row_counts(box), width), (_row_counts(box.transpose(Image.Transpose.TRANSPOSE)), height)):
            sides += max(counts[:edge]) / length, max(counts[-edge:]) / length
        if min(sides) > 0.85:  # letters have a side that is open, round or short
            found.append((left / ratio, right / ratio, (top + bottom) / 2 / ratio, height / ratio))
    if len(found) > 1000:
        return  # a pattern
    for left, right, y, height in found:
        width = right - left
        if any(0 < abs(other - left) < 2 * width and abs(level - y) < width / 2 for other, _right, level, _height in found):
            continue  # side by side they are the places of single letters, or stand for letters that a font lacks
        place = _turned((left + right) / 2, y, picture, -skew)
        box = _cut(picture, _Box(*place, width, height, skew)).convert("L")
        mark = _above(ImageChops.invert(box), 255 - (_level(box, 0.1) + _level(box, 0.95)) / 2)
        whole, middle = (_share(mark.crop((side, side, mark.width - side, mark.height - side))) for side in (LINE_HEIGHT // 5, LINE_HEIGHT // 3))
        if whole < 0.65 and not 0.05 < middle < 0.1:  # not a full square, and no speck that leaves the answer open
            inner = _Box(*place, 0.8 * width, 0.8 * height, skew)
            _write_sign(lines, lambda: "\u2610" if middle < 0.1 else _letter_in(picture, inner) or "\u2611", left, right, y, squares)


def _letter_in(picture, box):
    """The letter or digit that stands in a drawn box, as in the list of answers of a test; None for a tick or a cross."""
    marks, confidence = _recognize(_cut(picture, box))
    text = "".join(mark[0] for mark in marks)
    return text if confidence > 0.98 and re.fullmatch(r"[^\W_kKvVxXyY]", text) and not _CJK.match(text) else None


def _write_sign(lines, sign, left, right, y, squares=_SQUARES):
    """Give a sign its place in the nearest line of its row, unless a letter of a word stands there."""
    def away(line):
        return max(line.glyphs[0][1] - right, left - line.glyphs[-1][2])

    line = min((line for line in lines if not line.direction and line.baseline - line.size < y < line.baseline + 0.3 * line.size),
               key=away, default=None)
    if line is None:
        return
    if away(line) > 3 * line.size:  # the answers of a question stand in columns of their own
        lines.append(Line([(sign(), left, right)], line.baseline, line.size, line.core, line.stroke, 1.0))
        return
    middle = (left + right) / 2
    place = next((index for index, glyph in enumerate(line.glyphs) if middle < glyph[2]), len(line.glyphs))
    before, after = line.glyphs[:place], line.glyphs[place:]
    if after and after[0][1] <= middle:
        character, start, end = after.pop(0)
        first, last = not before or before[-1][0] == " ", not after or after[0][0] == " "
        if character == " " or character in squares or character in "xX" and first and last:
            pass  # the sign takes its place
        elif first and end - right > 0.4 * line.size:  # the place of a letter reaches over what stands beside it
            after.insert(0, (character, start, end))
        elif last and left - start > (0.3 if character.isalnum() else 0.1) * line.size:
            before.append((character, start, left - 0.05 * line.size))
        else:
            return
    if before and before[-1][0] != " ":
        before.append((" ", before[-1][2], left))
    if after and after[0][0] != " ":
        character, start, end = after[0]
        start = min(max(start, right + 0.2 * line.size), end)
        after[:1] = [(" ", right, start), (character, start, end)]
    line.glyphs[:] = [*before, (sign(), left, right), *after]


def _is_stroke(rule, lines):
    """True for an underline and for letters that look like a rule."""
    x0, y0, x1, y1 = rule
    for line in lines:
        start, end = sorted((line.glyphs[0][1], line.glyphs[-1][2]))
        if line.direction:
            continue
        if y0 == y1:
            if (line.baseline - 0.8 * line.size < y0 < line.baseline + 0.35 * line.size
                    and start - line.size < x0 and x1 < end + line.size):
                return True
        elif (start < x0 < end and y1 - y0 < 1.5 * line.size
                and line.baseline - line.size < (y0 + y1) / 2 < line.baseline + 0.3 * line.size):
            return True
    return False


def _dark(picture, skew):
    """Mask of what is darker than the paper around it, set level, and its scale."""
    ratio = min(1.0, DETECTION_SIDE / max(picture.size))
    gray = picture.convert("L").resize((max(1, round(picture.width * ratio)), max(1, round(picture.height * ratio))),
                                       Image.Resampling.BOX)
    if abs(skew) > 0.001:
        gray = gray.rotate(math.degrees(skew), Image.Resampling.BILINEAR, fillcolor=255)
    return _above(ImageChops.subtract(gray.filter(ImageFilter.BoxBlur(12)), gray), 28), ratio


def _rules(dark, ratio):
    """The straight horizontal and vertical lines of the picture, as (x0, y0, x1, y1)."""
    found = []
    shortest = max(20, round(0.03 * max(dark.size)))
    for mask, flat in ((dark, True), (dark.transpose(Image.Transpose.TRANSPOSE), False)):
        width, height = mask.size
        pieces = []

        def moved(picture, x, y):
            return picture.crop((x, y, x + width, y + height))

        bridged = mask
        for step in (1, 2):
            bridged = ImageChops.lighter(bridged, ImageChops.darker(moved(mask, step, 0), moved(mask, -step, 0)))
        thick = ImageChops.lighter(bridged, moved(bridged, 0, -1))  # a rule that is not quite level steps from row to row
        data = mask.tobytes()
        # A rule keeps its darkness over its whole length.
        for part in _parts(thick, rb"\xff{%d,}" % shortest):
            top, bottom = part[0][0], part[-1][0]
            x0, x1 = min(run[1] for run in part), max(run[2] for run in part)
            thickness = bottom - top + 1
            if thickness > 14 or x1 - x0 < 4 * thickness:
                continue  # a picture, or a bar behind white text
            if any(data.count(255, row * width + x0, row * width + x1) > 0.35 * (x1 - x0)
                   for row in (top - 3, bottom + 3) if 0 <= row < height):
                continue  # the edge of something, or strokes of letters
            pieces.append([x0, x1, (top + bottom) / 2])
        ends = {}  # the last rule of every row
        for x0, x1, y in sorted(pieces):  # dirt and folds break a rule, and a table with a broken rule loses its cells
            rule = next((ends[row] for row in range(int(y) - 2, int(y) + 3) if row in ends and x0 - ends[row][1] < 12), None)
            if rule:
                rule[1] = max(rule[1], x1)
            else:
                rule = [x0, x1, y]
                found.append((rule, flat))
            ends[int(y)] = rule
    return [(x0 / ratio, y / ratio, x1 / ratio, y / ratio) if flat else (y / ratio, x0 / ratio, y / ratio, x1 / ratio) for (x0, x1, y), flat in found]
