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

from PIL import Image, ImageChops, ImageFilter

from ..core import progress
from .onnx_model import Model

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
    return Model(_models() / "finder.onnx", THREADS, [(b"map", c_uint8)])


@lru_cache(maxsize=1)
def _reader():
    return Model(_models() / "reader.onnx", 1, [(b"best", c_int64), (b"chance", c_float)])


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
    boxes = []
    for box, hull in found:
        if max(box.width, box.height) <= 5 * min(box.width, box.height):
            box = _extent(hull, skew)
        grow = 1.6 * box.width * box.height / (2 * (box.width + box.height))
        boxes.append(_Box(box.x * x_scale, box.y * y_scale, (box.width + 2 * grow) * x_scale,
                          (box.height + 2 * grow) * y_scale, box.angle))
    return boxes, skew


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


def _look_alikes(text):
    text = _STREET.sub("Jl", text)
    return _INSIDE.sub("l", _FIRST.sub("I", text))


def _recognize(line):
    """([(character, x)], confidence) of a cut line."""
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
        text = _look_alikes("".join(text)) if all(len(character) == 1 for character in text) else text
    return list(zip(text, centres)), statistics.fmean(sure)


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
    columns = bytes(mask.getprojection()[0])
    start, end = (columns.find(1), columns.rfind(1) + 1) if 1 in columns else (0, line.width)
    words, word = [], []
    for character, x in marks:
        if character.isspace():
            if word:
                words.append(word)
            word = []
        else:
            word.append((character, x))
    if word:
        words.append(word)
    words = _part_words(words, columns)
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
    """Part words at white as wide as the spaces of the line: the reader misses some beside brackets and commas."""
    def white(before, after):
        start, end = _gap(columns, before[1], after[1])
        return end - start

    spaces = [white(a[-1], b[0]) for a, b in zip(words, words[1:])]
    if len(spaces) < 2:
        return words
    least = max(0.6 * statistics.median(spaces), LINE_HEIGHT / 10)
    parted = []
    for word in words:
        parted.append(word[:1])
        for before, after in zip(word, word[1:]):
            if re.match(r"[,;:)\]][^\W\d]|[^\W\d][(\[]", before[0] + after[0]) and white(before, after) >= least:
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


def _type_size(mask, text):
    """Base line, font size and core size of a line, from the rows its ink covers and the letters it holds."""
    rows = _row_counts(mask)
    if not any(rows):
        return LINE_HEIGHT * 0.75, LINE_HEIGHT * 0.65, LINE_HEIGHT * 0.65
    core = [row for row, count in enumerate(rows) if count >= 0.4 * sorted(rows)[-3]]
    top, bottom = core[0], core[-1] + 1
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


def read(picture) -> Reading:
    """Find and read the text lines and the drawn rules of a picture, turned upright."""
    picture = picture if picture.mode in {"L", "RGB"} else picture.convert("RGB")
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
    lines = _without_stray_signs(_lines(picture, boxes, skew, known))
    _settle(lines)
    _mark_bold(lines)
    rules = [rule for rule in _rules(picture, skew) if not _is_stroke(rule, lines)]
    return Reading(lines, rules, *picture.size, turned, _is_unread(boxes, lines))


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
    lines, bullets = [], []
    centre_x, centre_y = picture.width / 2, picture.height / 2
    cos, sin = math.cos(skew), math.sin(skew)

    def level(box):
        x, y = box.x - centre_x, box.y - centre_y
        return centre_x + cos * x + sin * y, centre_y - sin * x + cos * y

    margins = _pool().map(lambda box: _cut(picture, _beside(box)), upright)
    for box, cut, margin, (marks, confidence) in zip(upright, cuts, margins, readings):
        if confidence < MIN_CONFIDENCE or not "".join(mark[0] for mark in marks).strip():
            continue
        glyphs, baseline, size, core, stroke = _measure(cut, marks)
        x, y = level(box)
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
        x, y = level(box)
        along, down = box.height / cut.width, box.width / LINE_HEIGHT
        if way == 0:  # upwards
            start, base = y + box.height / 2, x - box.width / 2 + baseline * down
            glyphs = [(c, start - a * along, start - b * along) for c, a, b in glyphs]
        else:
            start, base = y - box.height / 2, x + box.width / 2 - baseline * down
            glyphs = [(c, start + a * along, start + b * along) for c, a, b in glyphs]
        lines.append(Line(glyphs, base, size * down, core * down, stroke * along, confidence, 1 if way == 0 else -1))
    return lines


def body_size(lines):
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
    body = body_size(lines)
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
    body = body_size(lines)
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


def _rules(picture, skew):
    """The straight horizontal and vertical lines of the picture, as (x0, y0, x1, y1)."""
    ratio = min(1.0, DETECTION_SIDE / max(picture.size))
    gray = picture.convert("L").resize((max(1, round(picture.width * ratio)), max(1, round(picture.height * ratio))),
                                       Image.Resampling.BOX)
    if abs(skew) > 0.001:
        gray = gray.rotate(math.degrees(skew), Image.Resampling.BILINEAR, fillcolor=255)
    dark = _above(ImageChops.subtract(gray.filter(ImageFilter.BoxBlur(12)), gray), 28)
    found = []
    shortest = max(20, round(0.03 * max(gray.size)))
    for mask, flat in ((dark, True), (dark.transpose(Image.Transpose.TRANSPOSE), False)):
        width, height = mask.size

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
            y = (top + bottom) / 2 / ratio
            found.append((x0 / ratio, y, x1 / ratio, y) if flat else (y, x0 / ratio, y, x1 / ratio))
    return found
