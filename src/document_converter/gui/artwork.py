"""The pictures of the window: loads the sprite sheets and paints scene, frames and small signs.

Everything is drawn in art pixels into small images; draw_picture() puts one art pixel on 2 x 2 window
pixels. The widgets of status_strip.py, widgets.py and file_list.py own the state and use these functions.
"""

from __future__ import annotations

import json
import math
from collections.abc import Iterator
from functools import cache

from PySide6.QtCore import QRect, Qt
from PySide6.QtGui import QColor, QFont, QImage, QPainter

from .theme import COLORS, PROJECT_ROOT, high_contrast_on

FOLDER = PROJECT_ROOT / "assets" / "window"
_CONTRAST = high_contrast_on()  # COLORS holds pure tones then


def _tone(usual: str, contrast: str) -> str:
    return contrast if _CONTRAST else usual


DARK_TEXT, SHADOW, INSET_BACKGROUND, SURFACE, BORDER, LINE_LIGHT = (COLORS[name] for name in ("ink", "shadow", "well", "surface", "line", "line_light"))
RAISED, HOVER_BACKGROUND, ROW_HOVER, KEY_OFF = (COLORS[name] for name in ("raised", "hover", "row_hover", "key_off"))
TEXT, STRONG_TEXT, MUTED_TEXT, DISABLED_TEXT, TEXT_ON_GOLD = (COLORS[name] for name in ("text", "strong", "muted", "off", "on_gold"))
GOLD, GOLD_LIGHT, GOLD_DEEP, GREEN, ORANGE, RED = (COLORS[name] for name in ("gold", "gold_light", "gold_deep", "green", "orange", "red"))
ROW_LINE, INSET_EDGE = _tone("#1D1B18", "#FFFFFF"), _tone("#3A352D", "#FFFFFF")
DROP_AREA_DASHES = _tone("#97581A", GOLD)  # around the place for dropped files

Rects = list[tuple[int, int, int, int, str]]


@cache
def pixel_font(big: bool = False) -> QFont:
    """The two sizes at which the pixels of the fonts meet the pixels of the screen."""
    result = QFont("Press Start 2P" if big else "VT323")
    result.setPixelSize(16 if big else 25)
    result.setHintingPreference(QFont.HintingPreference.PreferNoHinting)
    result.setFeature(QFont.Tag("liga"), 0)  # "fi" as one letter looks squeezed
    return result


def draw_text(painter: QPainter, x: int, y: int, words: str, colour: str, big: bool = False) -> None:
    """One line of text; y is the upper edge of the line, 16 px high for big letters and 25 px for the others."""
    painter.setFont(pixel_font(big))
    painter.setPen(QColor(colour))
    painter.drawText(x, y + (16 if big else 20), words)


@cache
def _names() -> dict[str, list]:
    return json.loads((FOLDER / "pictures.json").read_text("utf-8"))["at"]


@cache
def _file(name: str) -> QImage:
    return QImage(str(FOLDER / name)).convertToFormat(QImage.Format.Format_ARGB32_Premultiplied)


@cache
def load_picture(name: str) -> QImage:
    """One picture by its name in pictures.json, for example "book", "desk_write_1" or "icon_save@on-gold"."""
    file, x, y, width, height = _names()[name]
    return _file(file).copy(x, y, width, height)


@cache
def _difference(one: str, other: str) -> QRect:
    """Where two pictures of the same size differ, so that a pose of the scribe repaints only his hand."""
    a, line = load_picture(one), load_picture(one).bytesPerLine()
    ours, theirs = bytes(a.constBits()), bytes(load_picture(other).constBits())
    lines = [y for y in range(a.height()) if ours[y * line:(y + 1) * line] != theirs[y * line:(y + 1) * line]]
    columns = [x for x in range(a.width())
               if any(ours[y * line + x * 4:y * line + x * 4 + 4] != theirs[y * line + x * 4:y * line + x * 4 + 4] for y in lines)]
    return QRect(columns[0], lines[0], columns[-1] - columns[0] + 1, lines[-1] - lines[0] + 1)


def paint_rectangles(width: int, height: int, rects: Rects) -> QImage:
    image = QImage(width, height, QImage.Format.Format_ARGB32_Premultiplied)
    image.fill(Qt.GlobalColor.transparent)
    painter = QPainter(image)
    for x, y, w, h, colour in rects:
        painter.fillRect(x, y, w, h, QColor(colour))
    painter.end()
    return image


def draw_picture(painter: QPainter, x: int, y: int, image: QImage, part: QRect | None = None) -> None:
    """Draw art at window position x, y; part is the piece to repaint, in art pixels."""
    part = part or image.rect()
    target = QRect(x + part.x() * 2, y + part.y() * 2, part.width() * 2, part.height() * 2)
    if (2 * painter.device().devicePixelRatio()).is_integer():  # 100 %, 150 %, 200 %: whole pixels, sharp
        painter.drawImage(target, image, part)
        return
    painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)  # 125 %, 175 %: four times as large, then down
    large = image.copy(part).scaled(part.size() * 4, Qt.AspectRatioMode.IgnoreAspectRatio, Qt.TransformationMode.FastTransformation)
    painter.drawImage(target, large)


# ---- wall, floor and shelves: drawn once for each width


def _random(seed: int) -> Iterator[float]:
    while True:
        seed = seed * 16807 % 2147483647
        yield seed / 2147483647


def floor_line_y(height: int) -> int:
    return 3 if height < 46 else 5


def _wall(width: int, height: int) -> Rects:
    rects: Rects = [(0, 0, width, height, "#1B1916")]
    dice, floor = _random(7), height - floor_line_y(height)
    for row, y in enumerate(range(-((50 - height) % 6), floor - 3, 6)):
        for x in range(-7 if row % 2 else 0, width, 14):
            p, left = next(dice), max(0, x)
            w = min(width, x + 13) - left
            if p <= 0.34 and y >= 0 and w >= 3:
                rects += [(left, y, w, 5, "#23201B" if p < 0.12 else "#1F1C18"), (left, y, w, 1, "#2B2722" if p < 0.12 else "#25221D")]
    rects += [(0, floor - 3, width, 3, "#2A2620"), (0, floor - 3, width, 1, "#3A352D"), (0, floor - 1, width, 1, "#1A1815")]
    rects += [(x, floor - 2, 1, 2, "#1A1815") for x in range(9, width, 22)]
    rects += [(0, floor, width, height - floor, "#33251A"), (0, floor, width, 1, "#4B3726"), (0, floor + 2, width, 1, "#281C13")]
    deep, dice = height - floor > 4, _random(21)
    if deep:
        rects.append((0, floor + 4, width, 1, "#1C130D"))
    for first, y in [(6, floor + 1), (13, floor + 3)] if deep else [(6, floor + 1)]:
        x = first
        while x < width:
            rects.append((x, y, 1, 1, "#1F160F"))
            x += 14 + int(next(dice) * 12)
    return rects


def _shelf(width: int, seed: int) -> Rects:
    tones = [("#35505C", "#2A404A"), ("#5A3A26", "#472D1D"), ("#4F4A3F", "#3F3B32"), ("#5E4A24", "#4A3A1C"), ("#4A3040", "#3A2632")]
    rects: Rects = []
    dice, x = _random(seed), 2
    while x < width - 6:
        p = next(dice)
        if p < 0.1:
            x += 3 + int(next(dice) * 3)
        elif p < 0.22:
            rects += [(x, 8, 9, 3, "#8A7650"), (x, 8, 9, 1, "#A08A5E"), (x, 8, 1, 3, "#6A5A3C"), (x + 4, 8, 1, 3, "#5E3A2A")]
            x += 10
        else:
            w, h = 2 + int(next(dice) * 3), 6 + int(next(dice) * 4)
            light, dark = tones[int(next(dice) * len(tones))]
            if x + w > width - 2:
                break
            rects += [(x, 11 - h, w, h, light), (x + w - 1, 11 - h, 1, h, dark)]
            if next(dice) < 0.5:
                rects.append((x, 12 - h, w, 1, "#8A7038"))
            x += w
    return rects + [(0, 11, width, 2, "#4B3726"), (0, 11, width, 1, "#5E4630"), (0, 13, width, 1, "#120F0C"),
                    (3, 13, 2, 3, "#3A2A1D"), (width - 5, 13, 2, 3, "#3A2A1D")]


@cache
def furniture_positions(width: int) -> dict[str, int]:
    """Left edges of everything on the floor, in art pixels; label_1 to label_3 are the words of the stations."""
    gap = max(0, width - 295) / 5
    x, at = 4 + gap * 0.6, {}
    for name, w, after in [("basket", 28, 3), ("label_1", 40, 3 + gap), ("desk", 52, 5 + gap), ("bench", 41, 3),
                           ("label_2", 50, 3 + gap * 1.4), ("chest", 32, 3), ("label_3", 26, 0)]:
        at[name] = math.floor(x + 0.5)
        x += w + after
    return at


@cache
def draw_room(width: int, height: int, asleep: bool) -> QImage:
    """Everything that never moves."""
    image, at = paint_rectangles(width, height, _wall(width, height)), furniture_positions(width)
    if height >= 46:
        painter = QPainter(image)
        painter.drawImage(at["basket"] - 5, -1, paint_rectangles(34, 16, _shelf(34, 5)))
        if not asleep:
            painter.drawImage(at["bench"] - 6, -1, paint_rectangles(47, 16, _shelf(47, 12)))
        painter.end()
    return image


# ---- the desk

SCROLLS = [(12, -12), (5, -10), (18, -10), (8, -7), (15, -7)]  # from the upper left corner of the basket
FALL = [30, 14, 5, 0]  # how high a scroll still is, frame by frame
LOOT = [("hash", 3, -10, -1, 9), ("star", 13, -12, 0, 12), ("quote", 22, -10, 1, 8), ("coin", 8, -8, -2, 5), ("coin", 19, -8, 2, 6)]


class _Flight:
    """A thing on its way: it starts at a, lands at b after four frames and rises by arc in between."""

    def __init__(self, name: str, a: tuple[int, int], b: tuple[int, int], arc: int, wait: int = 0, home: bool = False) -> None:
        self.name, self.a, self.b, self.arc, self.frame = name, a, b, arc, -wait
        self.home = home  # it will stand on the bench, so the bench does not show it yet

    def layer(self) -> tuple[str, int, int]:
        u = max(0.0, (self.frame + 1) / 5)
        x = self.a[0] + (self.b[0] - self.a[0]) * u
        y = self.a[1] + (self.b[1] - self.a[1]) * u - self.arc * 4 * u * (1 - u)
        return self.name, math.floor(x + 0.5), math.floor(y + 0.5)


class DeskScene:
    """The picture at the top of the window. The window keeps the four numbers and busy up to date."""

    def __init__(self, width: int, height: int, calm: bool = False) -> None:
        self.width, self.height, self.calm = width, height, calm
        self.files = self.waiting = self.converted = self.failed = 0
        self.busy = False
        self.lid = 0  # 0 closed, 3 open
        self.frame = 0
        self._drop: int | None = None
        self._drop_ends = 0
        self._flights: list[_Flight] = []
        self._opening = self._loot_at = 0
        self._loot: int | None = None
        self._shown: list[tuple[str, int, int]] = []
        self._background = self.image = QImage()

    # what happened

    def added(self) -> None:
        """Files came into the list; call it after waiting has grown."""
        if not self.calm:
            self._drop, self._drop_ends = 0, min(5, self.waiting) + 3

    def started(self) -> None:
        at, floor = furniture_positions(self.width), self._floor
        self._fly("scroll", (at["basket"] + 11, floor - 28), (at["desk"] + 20, floor - 28), 6)

    def finished(self, good: bool) -> None:
        """A file is done; call it after converted has grown."""
        at, floor = furniture_positions(self.width), self._floor
        if good:
            self._fly("book", (at["desk"] + 30, floor - 26), (at["bench"] + 3 + min(4, self.converted - 1) * 7, floor - 24), 8, home=True)
        else:
            self._fly("torn", (at["desk"] + 16, floor - 26), (at["basket"] + 8, floor - 24), 8)

    def saved(self, files: int) -> None:
        """Files are on the disk; call it after converted has shrunk."""
        if self.calm:
            self.lid = 3
            return
        at, floor, books = furniture_positions(self.width), self._floor, min(5, files)
        self._flights += [_Flight("book", (at["bench"] + 3 + i * 7, floor - 24), (at["chest"] + 12, floor - 27), 8, 1 + books - i) for i in range(books)]
        self.lid, self._opening, self._loot_at = 0, 1, books + 5

    # the clock

    @property
    def moving(self) -> bool:
        return not self.calm and (self.busy or self._drop is not None or bool(self._flights) or self._loot is not None or self._opening > 0)

    def tick(self) -> QRect:
        """One frame further. Returns what has to be repainted, in art pixels; empty when nothing changed."""
        self.frame += 1
        if self._drop is not None:
            self._drop = self._drop + 1 if self._drop < self._drop_ends else None
        for flight in self._flights:
            flight.frame += 1
        self._flights = [flight for flight in self._flights if flight.frame < 4]
        if self._opening:
            self._opening += 1
            self.lid = min(3, self._opening - 1)
            if self._opening == self._loot_at:
                self._loot, self._opening = 0, 0
        if self._loot is not None:
            self._loot = self._loot + 1 if self._loot < 7 else None
        return self.refresh()

    def refresh(self) -> QRect:
        """Paint what differs from the last picture."""
        layers = self.layers()
        background, area = draw_room(self.width, self.height, not self.files), QRect()
        if background is not self._background:  # another width, or the first files
            self._background, self.image, area = background, background.copy(), background.rect()
        changed = set(layers) ^ set(self._shown)
        poses = [layer for layer in changed if layer[0].startswith("desk_")]
        if len(poses) == 2 and poses[0][1:] == poses[1][1:]:
            area |= _difference(poses[0][0], poses[1][0]).translated(*poses[0][1:])
            changed -= set(poses)
        for name, x, y in changed:
            area |= QRect(x, y, *_names()[name][3:])
        area &= self.image.rect()
        if not area.isEmpty():
            painter = QPainter(self.image)
            painter.setClipRect(area)
            painter.drawImage(0, 0, background)
            for name, x, y in layers:
                painter.drawImage(x, y, load_picture(name))
            painter.end()
        self._shown = layers
        return area

    def layers(self) -> list[tuple[str, int, int]]:
        """Name and place of every picture, from back to front."""
        at, floor = furniture_positions(self.width), self._floor
        waiting, basket, top = min(5, self.waiting), at["basket"], floor - 14
        out = [("torn", basket + (11 if waiting else 6), top - 9)] if self.failed else []
        for i in reversed(range(waiting)):
            high = 0 if self._drop is None else FALL[max(0, min(3, self._drop - i))]
            out.append(("scroll", basket + SCROLLS[i][0] - (5 if self.failed else 2), top + SCROLLS[i][1] - high))
        step = (self.frame if not self.calm else 2) // 2 % 4 + 1
        pose = "asleep" if not self.files else f"write_{step}" if self.busy else "ready" if self.waiting else "done"
        out += [("basket", basket, top), ("desk_" + pose, at["desk"], top - 24), ("bench", at["bench"], floor - 10)]
        landing = sum(flight.home for flight in self._flights)
        out += [("book", at["bench"] + 3 + i * 7, floor - 24) for i in range(max(0, min(5, self.converted) - landing))]
        chest = "chest3e" if self.lid == 3 and 0 < self._opening < 7 else f"chest{self.lid}"
        out.append((chest, at["chest"], floor - load_picture(chest).height() + 2))
        if self._loot is not None and self._loot < 7:
            t = self._loot
            for name, x, y, drift, up in LOOT:
                rise = math.floor(up * math.sin(math.pi * min(1, (t + 1) / 6)) + 0.5)
                out.append(("loot_" + name, at["chest"] + x + drift * t, floor - 20 + y - rise + (4 if t > 5 else 0)))
        return out + [flight.layer() for flight in self._flights]

    @property
    def _floor(self) -> int:
        return self.height - floor_line_y(self.height)

    def _fly(self, name: str, a: tuple[int, int], b: tuple[int, int], arc: int, home: bool = False) -> None:
        if not self.calm and len(self._flights) < 8:  # small files finish faster than eight pictures a second
            self._flights.append(_Flight(name, a, b, arc, home=home))


# ---- frames; rect is what the widget occupies, without the outline of a key and the shadow of a panel


def draw_focus_ring(painter: QPainter, rect: QRect, width: int, colour: str) -> None:
    """An empty frame inside rect."""
    x, y, w, h = rect.getRect()
    for part in [(x, y, w, width), (x, y + h - width, w, width), (x, y, width, h), (x + w - width, y, width, h)]:
        painter.fillRect(*part, QColor(colour))


def draw_panel_frame(painter: QPainter, rect: QRect) -> None:
    painter.fillRect(rect.translated(4, 4), QColor(SHADOW))
    painter.fillRect(rect, QColor(SURFACE))
    draw_focus_ring(painter, rect, 6, DARK_TEXT)
    draw_focus_ring(painter, rect.adjusted(2, 2, -2, -2), 2, BORDER)
    painter.fillRect(rect.x() + 2, rect.y() + 2, rect.width() - 4, 2, QColor(LINE_LIGHT))
    draw_gold_corners(painter, rect)


def draw_gold_corners(painter: QPainter, rect: QRect) -> None:
    for name, x, y in [("tl", 0, 0), ("tr", rect.width() - 16, 0), ("bl", 0, rect.height() - 16), ("br", rect.width() - 16, rect.height() - 16)]:
        draw_picture(painter, rect.x() + x, rect.y() + y, load_picture("corner_" + name))


def draw_inset_frame(painter: QPainter, rect: QRect) -> None:
    """Lists and the reading pane."""
    painter.fillRect(rect, QColor(INSET_BACKGROUND))
    draw_focus_ring(painter, rect, 2, DARK_TEXT)
    painter.fillRect(rect.x(), rect.bottom() + 1, rect.width(), 2, QColor(INSET_EDGE))


_LIGHT, _DARK = _tone("#5A5348", "#FFFFFF"), _tone("#1B1916", "#FFFFFF")
KEYS = {  # fill, upper edge, lower edge
    "key": (RAISED, _LIGHT, _DARK), "key hover": (HOVER_BACKGROUND, _LIGHT, _DARK),
    "gold": (GOLD, GOLD_LIGHT, GOLD_DEEP), "gold hover": ("#FACB66", GOLD_LIGHT, GOLD_DEEP), "gold down": ("#D9A238", GOLD_LIGHT, GOLD_DEEP),
    "off": (KEY_OFF, None, None), "well": (INSET_BACKGROUND, None, None),
}


def draw_button(painter: QPainter, rect: QRect, look: str = "key", down: bool = False) -> None:
    """A button without its label. Pressed, the edges change places and the label moves 2 px down."""
    x, y, w, h = rect.getRect()
    fill, light, dark = KEYS[look]
    painter.fillRect(x - 2, y, w + 4, h, QColor(DARK_TEXT))  # the outline has no corners
    painter.fillRect(x, y - 2, w, h + 4, QColor(DARK_TEXT))
    painter.fillRect(rect, QColor(fill))
    if light and dark and _CONTRAST:  # a key needs all four sides on black
        draw_focus_ring(painter, rect, 2, BORDER)
    elif light and dark:
        upper, lower = (4, 2) if down else (2, 4)
        painter.fillRect(x, y, w, upper, QColor(dark if down else light))
        painter.fillRect(x, y + h - lower, w, lower, QColor(light if down else dark))


# ---- small pictures


def progress_bar_picture(done: float, total: float, width: int = 42, frame: int = 0, height: int = 8) -> QImage:
    """Progress in blocks. total 0: the file is read in one piece, three blocks wander."""
    blocks = (width - 3) // 4
    lit = range(int(blocks * done / total)) if total else [(frame + i) % blocks for i in range(3)]
    rects: Rects = [(0, 0, width, height, DARK_TEXT), (1, 1, width - 2, height - 2, "#2C2924")]
    for i in lit:
        rects.append((2 + i * 4, 2, 3, height - 4, GOLD))
        if height == 10:  # the large one at the bottom right has a dark lower edge
            rects.append((2 + i * 4, 7, 3, 1, "#D0892A"))
    return paint_rectangles(width, height, rects)


def ribbon_picture(letters: int, frame: int = 4) -> QImage:
    """The ribbon behind the headline of a finished batch; frame 1 to 4 unrolls it."""
    full = letters * 8 + 14
    w = max(18, math.floor(full * frame / 4 + 0.5))
    rects: Rects = []
    for x, notch in [(0, 0), (w + 5, w + 10)]:
        rects += [(x, 3, 7, 14, DARK_TEXT), (x + (1 if not x else 0), 4, 6, 12, "#97581A"), (notch, 8, 2, 4, DARK_TEXT)]
    rects += [(4, 0, w + 4, 16, DARK_TEXT), (5, 1, w + 2, 14, GOLD), (5, 1, w + 2, 1, "#FDE3A2"), (5, 13, w + 2, 2, "#D0892A")]
    return paint_rectangles(full + 12, 18, rects)


def page_progress_picture(share: float) -> QImage:
    """A page that is Markdown above the line and still paper below it."""
    image = QImage(40, 50, QImage.Format.Format_ARGB32_Premultiplied)
    image.fill(Qt.GlobalColor.transparent)
    cut, painter = math.floor(share * 46 + 0.5), QPainter(image)
    if cut < 46:  # a height of 0 would mean "all of it" to Qt
        painter.drawImage(2, cut, load_picture("page"), 0, cut, 36, 46 - cut)
    if cut > 0:
        painter.drawImage(2, 0, load_picture("page_markdown"), 0, 0, 36, cut)
    if 0 < cut < 46:
        painter.fillRect(0, cut - 1, 40, 2, QColor(DARK_TEXT))
        painter.fillRect(0, cut - 1, 40, 1, QColor(GOLD))
    painter.end()
    return image
