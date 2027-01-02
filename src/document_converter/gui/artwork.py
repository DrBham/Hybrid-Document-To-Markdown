"""The pictures of the window: loads the picture sheets and paints the desk scene, frames, buttons and small signs.

Everything is drawn in art pixels into small images; draw_picture() puts one art pixel on 2 x 2 pixels of the window.
The widgets of status_strip.py, widgets.py and file_list.py hold the state and use these functions.
"""

from __future__ import annotations

import json
import math
from collections.abc import Iterator
from functools import cache

from PySide6.QtCore import QRect, Qt
from PySide6.QtGui import QColor, QFont, QImage, QPainter

from .theme import COLORS, PROJECT_ROOT, is_high_contrast_on

PICTURES_FOLDER = PROJECT_ROOT / "assets" / "window"
_IS_HIGH_CONTRAST = is_high_contrast_on()  # COLORS holds pure tones then


def _pick_colour(usual: str, high_contrast: str) -> str:
    return high_contrast if _IS_HIGH_CONTRAST else usual


OUTLINE, SHADOW, INSET_BACKGROUND, SURFACE, BORDER, LINE_LIGHT = (
    COLORS[name] for name in ("ink", "shadow", "well", "surface", "line", "line_light"))
RAISED, HOVER_BACKGROUND, ROW_HOVER, BUTTON_OFF_BACKGROUND = (
    COLORS[name] for name in ("raised", "hover", "row_hover", "key_off"))
TEXT, STRONG_TEXT, MUTED_TEXT, DISABLED_TEXT, TEXT_ON_GOLD = (
    COLORS[name] for name in ("text", "strong", "muted", "off", "on_gold"))
GOLD, GOLD_LIGHT, GOLD_DEEP, GREEN, ORANGE, RED = (
    COLORS[name] for name in ("gold", "gold_light", "gold_deep", "green", "orange", "red"))
ROW_LINE, INSET_EDGE = _pick_colour("#1D1B18", "#FFFFFF"), _pick_colour("#3A352D", "#FFFFFF")
DROP_AREA_DASHES = _pick_colour("#97581A", GOLD)  # around the place for dropped files

SCALE = 2  # pixels of the window for one art pixel
# Every letter of a font has the same width. Measures in pixels of the window.
LETTER_WIDTH, LINE_HEIGHT = 10, 25
BIG_LETTER_WIDTH, BIG_LINE_HEIGHT = 16, 16

Rectangles = list[tuple[int, int, int, int, str]]  # x, y, width, height and colour of each


@cache
def pixel_font(is_big: bool = False) -> QFont:
    """The font of titles or of all other text, at the size where its pixels meet the pixels of the screen."""
    font = QFont("Press Start 2P" if is_big else "VT323")
    font.setPixelSize(16 if is_big else 25)
    font.setHintingPreference(QFont.HintingPreference.PreferNoHinting)
    font.setFeature(QFont.Tag("liga"), 0)  # "fi" as one letter looks squeezed
    return font


def draw_text(painter: QPainter, x: int, y: int, text: str, colour: str, is_big: bool = False) -> None:
    """One line of text; y is the upper edge of the line, see LINE_HEIGHT and BIG_LINE_HEIGHT."""
    baseline = 16 if is_big else 20
    painter.setFont(pixel_font(is_big))
    painter.setPen(QColor(colour))
    painter.drawText(x, y + baseline, text)


@cache
def _load_picture_places() -> dict[str, list]:
    """The sheet, x, y, width and height of every picture, by its name."""
    return json.loads((PICTURES_FOLDER / "pictures.json").read_text("utf-8"))["at"]


@cache
def _load_sheet(name: str) -> QImage:
    return QImage(str(PICTURES_FOLDER / name)).convertToFormat(QImage.Format.Format_ARGB32_Premultiplied)


@cache
def load_picture(name: str) -> QImage:
    """One picture by its name in pictures.json, for example "book", "desk_write_1" or "icon_save@on-gold"."""
    sheet_name, x, y, width, height = _load_picture_places()[name]
    return _load_sheet(sheet_name).copy(x, y, width, height)


@cache
def _find_difference(first_name: str, second_name: str) -> QRect:
    """Where two pictures of the same size differ, so that a new pose of the scribe repaints only his hand."""
    first = load_picture(first_name)
    line_size = first.bytesPerLine()
    first_bytes, second_bytes = bytes(first.constBits()), bytes(load_picture(second_name).constBits())

    def differs(start: int, size: int) -> bool:
        return first_bytes[start:start + size] != second_bytes[start:start + size]

    lines = [y for y in range(first.height()) if differs(y * line_size, line_size)]
    columns = [x for x in range(first.width()) if any(differs(y * line_size + x * 4, 4) for y in lines)]
    return QRect(columns[0], lines[0], columns[-1] - columns[0] + 1, lines[-1] - lines[0] + 1)


def paint_rectangles(width: int, height: int, rectangles: Rectangles) -> QImage:
    """A transparent image with these rectangles on it."""
    image = QImage(width, height, QImage.Format.Format_ARGB32_Premultiplied)
    image.fill(Qt.GlobalColor.transparent)
    painter = QPainter(image)
    for x, y, rectangle_width, rectangle_height, colour in rectangles:
        painter.fillRect(x, y, rectangle_width, rectangle_height, QColor(colour))
    painter.end()
    return image


def draw_picture(painter: QPainter, x: int, y: int, image: QImage, part: QRect | None = None) -> None:
    """Draw an image of art pixels at x, y of the window; part is the piece to repaint, in art pixels."""
    part = part or image.rect()
    target = QRect(x + part.x() * SCALE, y + part.y() * SCALE, part.width() * SCALE, part.height() * SCALE)
    if (SCALE * painter.device().devicePixelRatio()).is_integer():  # 100 %, 150 %, 200 %: whole pixels, sharp
        painter.drawImage(target, image, part)
        return
    painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)  # 125 %, 175 %: four times as large, then down
    large = image.copy(part).scaled(
        part.size() * 4, Qt.AspectRatioMode.IgnoreAspectRatio, Qt.TransformationMode.FastTransformation)
    painter.drawImage(target, large)


# ---- the room behind the desk: wall, floor and shelves, drawn once for each width


def _random_numbers(seed: int) -> Iterator[float]:
    """Numbers from 0 to 1 that are the same for a seed every time, so that the wall always looks the same."""
    while True:
        seed = seed * 16807 % 2147483647
        yield seed / 2147483647


def floor_height(scene_height: int) -> int:
    return 3 if scene_height < 46 else 5


def _wall_and_floor(width: int, height: int) -> Rectangles:
    floor_top = height - floor_height(height)
    wall = [(0, 0, width, height, "#1B1916")]
    return (wall + _bricks(width, height, floor_top) + _skirting_board(width, floor_top)
            + _floor(width, height, floor_top))


def _bricks(width: int, height: int, floor_top: int) -> Rectangles:
    """A third of the bricks stands out from the wall, some of them more."""
    rectangles: Rectangles = []
    random_numbers = _random_numbers(7)
    for row, y in enumerate(range(-((50 - height) % 6), floor_top - 3, 6)):
        for x in range(-7 if row % 2 else 0, width, 14):
            chance, left = next(random_numbers), max(0, x)
            brick_width = min(width, x + 13) - left
            if chance <= 0.34 and y >= 0 and brick_width >= 3:
                is_light = chance < 0.12
                rectangles += [(left, y, brick_width, 5, "#23201B" if is_light else "#1F1C18"),
                               (left, y, brick_width, 1, "#2B2722" if is_light else "#25221D")]
    return rectangles


def _skirting_board(width: int, floor_top: int) -> Rectangles:
    board = [(0, floor_top - 3, width, 3, "#2A2620"), (0, floor_top - 3, width, 1, "#3A352D"),
             (0, floor_top - 1, width, 1, "#1A1815")]
    return board + [(x, floor_top - 2, 1, 2, "#1A1815") for x in range(9, width, 22)]


def _floor(width: int, height: int, floor_top: int) -> Rectangles:
    """One or two boards, with nails at uneven distances."""
    rectangles = [(0, floor_top, width, height - floor_top, "#33251A"), (0, floor_top, width, 1, "#4B3726"),
                  (0, floor_top + 2, width, 1, "#281C13")]
    first_nails = [(6, floor_top + 1)]
    if height - floor_top > 4:
        rectangles.append((0, floor_top + 4, width, 1, "#1C130D"))
        first_nails.append((13, floor_top + 3))
    random_numbers = _random_numbers(21)
    for x, y in first_nails:
        while x < width:
            rectangles.append((x, y, 1, 1, "#1F160F"))
            x += 14 + int(next(random_numbers) * 12)
    return rectangles


def _bookshelf(width: int, seed: int) -> Rectangles:
    """A shelf with books, a few scrolls and gaps."""
    book_colours = [("#35505C", "#2A404A"), ("#5A3A26", "#472D1D"), ("#4F4A3F", "#3F3B32"), ("#5E4A24", "#4A3A1C"),
                    ("#4A3040", "#3A2632")]  # the cover and its shaded edge
    rectangles: Rectangles = []
    random_numbers, x = _random_numbers(seed), 2
    while x < width - 6:
        chance = next(random_numbers)
        if chance < 0.1:  # a gap
            x += 3 + int(next(random_numbers) * 3)
        elif chance < 0.22:  # a scroll that lies there
            rectangles += [(x, 8, 9, 3, "#8A7650"), (x, 8, 9, 1, "#A08A5E"), (x, 8, 1, 3, "#6A5A3C"),
                           (x + 4, 8, 1, 3, "#5E3A2A")]
            x += 10
        else:
            book_width = 2 + int(next(random_numbers) * 3)
            book_height = 6 + int(next(random_numbers) * 4)
            cover, shaded_edge = book_colours[int(next(random_numbers) * len(book_colours))]
            if x + book_width > width - 2:
                break
            rectangles += [(x, 11 - book_height, book_width, book_height, cover),
                           (x + book_width - 1, 11 - book_height, 1, book_height, shaded_edge)]
            if next(random_numbers) < 0.5:
                rectangles.append((x, 12 - book_height, book_width, 1, "#8A7038"))
            x += book_width
    return rectangles + [(0, 11, width, 2, "#4B3726"), (0, 11, width, 1, "#5E4630"), (0, 13, width, 1, "#120F0C"),
                         (3, 13, 2, 3, "#3A2A1D"), (width - 5, 13, 2, 3, "#3A2A1D")]


@cache
def furniture_positions(width: int) -> dict[str, int]:
    """Left edges of everything on the floor, in art pixels; label_1 to label_3 are the three counters of files."""
    spare = max(0, width - 295) / 5
    x, left_by_name = 4 + spare * 0.6, {}
    for name, item_width, space_after in [
            ("basket", 28, 3), ("label_1", 40, 3 + spare), ("desk", 52, 5 + spare), ("bench", 41, 3),
            ("label_2", 50, 3 + spare * 1.4), ("chest", 32, 3), ("label_3", 26, 0)]:
        left_by_name[name] = math.floor(x + 0.5)
        x += item_width + space_after
    return left_by_name


@cache
def draw_room(width: int, height: int, is_asleep: bool) -> QImage:
    """Everything that never moves. While the scribe is asleep, no shelf hangs over the bench."""
    image, left = paint_rectangles(width, height, _wall_and_floor(width, height)), furniture_positions(width)
    if height >= 46:
        painter = QPainter(image)
        painter.drawImage(left["basket"] - 5, -1, paint_rectangles(34, 16, _bookshelf(34, 5)))
        if not is_asleep:
            painter.drawImage(left["bench"] - 6, -1, paint_rectangles(47, 16, _bookshelf(47, 12)))
        painter.end()
    return image


# ---- the desk with the scribe; "frame" counts the pictures of an effect, eight a second

SCROLL_OFFSETS = [(12, -12), (5, -10), (18, -10), (8, -7), (15, -7)]  # from the upper left corner of the basket
FALL_HEIGHTS = [30, 14, 5, 0]  # how high a scroll still is, frame by frame
MAX_BOOKS, BOOK_DISTANCE = 5, 7  # on the bench
LID_OPEN = 3  # the last picture of the lid
FLIGHT_FRAMES = 4
LAST_ITEM_FRAME = 7
# What jumps out of the chest: picture, x, y from the chest, sideways movement in each frame, height of the jump.
CHEST_ITEMS = [("hash", 3, -10, -1, 9), ("star", 13, -12, 0, 12), ("quote", 22, -10, 1, 8), ("coin", 8, -8, -2, 5),
               ("coin", 19, -8, 2, 6)]

Layer = tuple[str, int, int]  # name of a picture and its place in the scene


class _FlyingPicture:
    """A picture on its way: it lands at ``end`` after four frames and rises by ``arc_height`` in between."""

    def __init__(self, name: str, start: tuple[int, int], end: tuple[int, int], arc_height: int, delay: int = 0,
                 lands_on_bench: bool = False) -> None:
        self.name, self.start, self.end, self.arc_height = name, start, end, arc_height
        self.frame = -delay
        self.lands_on_bench = lands_on_bench  # then the bench does not show it yet

    def layer(self) -> Layer:
        progress = max(0.0, (self.frame + 1) / (FLIGHT_FRAMES + 1))
        (start_x, start_y), (end_x, end_y) = self.start, self.end
        x = start_x + (end_x - start_x) * progress
        y = start_y + (end_y - start_y) * progress - self.arc_height * 4 * progress * (1 - progress)
        return self.name, math.floor(x + 0.5), math.floor(y + 0.5)


class DeskScene:
    """The picture at the top of the window. The status strip keeps the four counts and is_busy up to date."""

    def __init__(self, width: int, height: int, is_motion_reduced: bool = False) -> None:
        self.width, self.height, self.is_motion_reduced = width, height, is_motion_reduced
        self.file_count = self.waiting_count = self.converted_count = self.failed_count = 0
        self.is_busy = False
        self.lid_frame = 0  # 0 closed, LID_OPEN open
        self.frame = 0
        self._drop_frame: int | None = None  # of the scrolls that fall into the basket
        self._last_drop_frame = 0
        self._flying_pictures: list[_FlyingPicture] = []
        self._opening_frame = self._items_start_frame = 0  # of the chest; 0 when it does not open
        self._items_frame: int | None = None  # of CHEST_ITEMS
        self._painted_layers: list[Layer] = []
        self._background = self.image = QImage()

    # what happened

    def show_added_files(self) -> None:
        """Files came into the list; call it after waiting_count has grown."""
        if not self.is_motion_reduced:
            self._drop_frame = 0
            self._last_drop_frame = min(len(SCROLL_OFFSETS), self.waiting_count) + 3

    def show_started_file(self) -> None:
        left, floor_top = furniture_positions(self.width), self._floor_top
        self._start_flight("scroll", (left["basket"] + 11, floor_top - 28), (left["desk"] + 20, floor_top - 28), 6)

    def show_finished_file(self, is_converted: bool) -> None:
        """A file is done; call it after converted_count has grown."""
        left, floor_top = furniture_positions(self.width), self._floor_top
        if is_converted:
            book_x = left["bench"] + 3 + min(MAX_BOOKS - 1, self.converted_count - 1) * BOOK_DISTANCE
            self._start_flight("book", (left["desk"] + 30, floor_top - 26), (book_x, floor_top - 24), 8,
                               lands_on_bench=True)
        else:
            self._start_flight("torn", (left["desk"] + 16, floor_top - 26), (left["basket"] + 8, floor_top - 24), 8)

    def show_saved_files(self, saved_count: int) -> None:
        """Files are on the disk; call it after converted_count has shrunk."""
        if self.is_motion_reduced:
            self.lid_frame = LID_OPEN
            return
        left, floor_top = furniture_positions(self.width), self._floor_top
        book_count = min(MAX_BOOKS, saved_count)
        for index in range(book_count):
            bench_place = left["bench"] + 3 + index * BOOK_DISTANCE, floor_top - 24
            chest_place = left["chest"] + 12, floor_top - 27
            self._flying_pictures.append(
                _FlyingPicture("book", bench_place, chest_place, 8, delay=1 + book_count - index))
        self.lid_frame, self._opening_frame, self._items_start_frame = 0, 1, book_count + 5

    # the clock

    @property
    def is_moving(self) -> bool:
        return not self.is_motion_reduced and (
            self.is_busy or self._drop_frame is not None or bool(self._flying_pictures)
            or self._items_frame is not None or self._opening_frame > 0)

    def advance_frame(self) -> QRect:
        """One frame further. Returns what has to be repainted, in art pixels; empty when nothing changed."""
        self.frame += 1
        if self._drop_frame is not None:
            self._drop_frame = self._drop_frame + 1 if self._drop_frame < self._last_drop_frame else None
        for flying_picture in self._flying_pictures:
            flying_picture.frame += 1
        self._flying_pictures = [
            flying_picture for flying_picture in self._flying_pictures if flying_picture.frame < FLIGHT_FRAMES]
        if self._opening_frame:
            self._opening_frame += 1
            self.lid_frame = min(LID_OPEN, self._opening_frame - 1)
            if self._opening_frame == self._items_start_frame:
                self._items_frame, self._opening_frame = 0, 0
        if self._items_frame is not None:
            self._items_frame = self._items_frame + 1 if self._items_frame < LAST_ITEM_FRAME else None
        return self.refresh()

    def refresh(self) -> QRect:
        """Paint what differs from the last picture. Returns its area in art pixels."""
        layers = self.layers()
        background, area = draw_room(self.width, self.height, not self.file_count), QRect()
        if background is not self._background:  # another width, or the first files
            self._background, self.image, area = background, background.copy(), background.rect()
        changed_layers = set(layers) ^ set(self._painted_layers)
        poses = [layer for layer in changed_layers if layer[0].startswith("desk_")]
        if len(poses) == 2:
            (first_name, *first_place), (second_name, *second_place) = poses
            if first_place == second_place:
                area |= _find_difference(first_name, second_name).translated(*first_place)
                changed_layers -= set(poses)
        for name, x, y in changed_layers:
            _sheet_name, _x, _y, width, height = _load_picture_places()[name]
            area |= QRect(x, y, width, height)
        area &= self.image.rect()
        if not area.isEmpty():
            painter = QPainter(self.image)
            painter.setClipRect(area)
            painter.drawImage(0, 0, background)
            for name, x, y in layers:
                painter.drawImage(x, y, load_picture(name))
            painter.end()
        self._painted_layers = layers
        return area

    def layers(self) -> list[Layer]:
        """Name and place of every picture, from back to front."""
        left, floor_top = furniture_positions(self.width), self._floor_top
        layers = self._scroll_layers(left["basket"], floor_top - 14)
        layers += [("basket", left["basket"], floor_top - 14), ("desk_" + self._pose(), left["desk"], floor_top - 38),
                   ("bench", left["bench"], floor_top - 10)]
        landing_count = sum(flying_picture.lands_on_bench for flying_picture in self._flying_pictures)
        book_count = max(0, min(MAX_BOOKS, self.converted_count) - landing_count)
        layers += [("book", left["bench"] + 3 + index * BOOK_DISTANCE, floor_top - 24) for index in range(book_count)]
        layers += self._chest_layers(left["chest"], floor_top)
        return layers + [flying_picture.layer() for flying_picture in self._flying_pictures]

    def _scroll_layers(self, basket_x: int, basket_top: int) -> list[Layer]:
        """What stands in the basket: a torn page when files failed, and up to five scrolls for files that wait."""
        scroll_count = min(len(SCROLL_OFFSETS), self.waiting_count)
        layers: list[Layer] = []
        if self.failed_count:
            layers.append(("torn", basket_x + (11 if scroll_count else 6), basket_top - 9))
        for index in reversed(range(scroll_count)):
            fall_height = 0
            if self._drop_frame is not None:
                fall_height = FALL_HEIGHTS[max(0, min(3, self._drop_frame - index))]
            offset_x, offset_y = SCROLL_OFFSETS[index]
            layers.append(("scroll", basket_x + offset_x - (5 if self.failed_count else 2),
                           basket_top + offset_y - fall_height))
        return layers

    def _pose(self) -> str:
        """The last part of the name of the picture with the scribe at the desk."""
        if not self.file_count:
            return "asleep"
        if self.is_busy:
            frame = 2 if self.is_motion_reduced else self.frame
            return f"write_{frame // 2 % 4 + 1}"
        return "ready" if self.waiting_count else "done"

    def _chest_layers(self, chest_x: int, floor_top: int) -> list[Layer]:
        has_glow = self.lid_frame == LID_OPEN and 0 < self._opening_frame < 7
        chest = "chest3e" if has_glow else f"chest{self.lid_frame}"
        layers = [(chest, chest_x, floor_top - load_picture(chest).height() + 2)]
        frame = self._items_frame
        if frame is not None and frame < LAST_ITEM_FRAME:
            for name, x, y, drift, jump_height in CHEST_ITEMS:
                rise = math.floor(jump_height * math.sin(math.pi * min(1, (frame + 1) / 6)) + 0.5)
                layers.append(("loot_" + name, chest_x + x + drift * frame,
                               floor_top - 20 + y - rise + (4 if frame > 5 else 0)))
        return layers

    @property
    def _floor_top(self) -> int:
        return self.height - floor_height(self.height)

    def _start_flight(self, name: str, start: tuple[int, int], end: tuple[int, int], arc_height: int,
                      lands_on_bench: bool = False) -> None:
        # Not more than eight at a time: small files finish faster than eight pictures a second.
        if not self.is_motion_reduced and len(self._flying_pictures) < 8:
            self._flying_pictures.append(_FlyingPicture(name, start, end, arc_height, lands_on_bench=lands_on_bench))


# ---- frames and buttons; rect is what the widget occupies, without the outline of a button and the shadow of a panel


def draw_frame(painter: QPainter, rect: QRect, line_width: int, colour: str) -> None:
    """An empty frame inside rect."""
    x, y, width, height = rect.getRect()
    for side in [(x, y, width, line_width), (x, y + height - line_width, width, line_width),
                 (x, y, line_width, height), (x + width - line_width, y, line_width, height)]:
        painter.fillRect(*side, QColor(colour))


def draw_panel_frame(painter: QPainter, rect: QRect) -> None:
    """A panel with its shadow, which lies 4 px to the right and below."""
    painter.fillRect(rect.translated(4, 4), QColor(SHADOW))
    painter.fillRect(rect, QColor(SURFACE))
    draw_frame(painter, rect, 6, OUTLINE)
    draw_frame(painter, rect.adjusted(2, 2, -2, -2), 2, BORDER)
    painter.fillRect(rect.x() + 2, rect.y() + 2, rect.width() - 4, 2, QColor(LINE_LIGHT))
    draw_gold_corners(painter, rect)


def draw_gold_corners(painter: QPainter, rect: QRect) -> None:
    right, bottom = rect.width() - 16, rect.height() - 16
    for name, x, y in [("tl", 0, 0), ("tr", right, 0), ("bl", 0, bottom), ("br", right, bottom)]:
        draw_picture(painter, rect.x() + x, rect.y() + y, load_picture("corner_" + name))


def draw_inset_frame(painter: QPainter, rect: QRect) -> None:
    """The sunken frame of the list and of the reading pane."""
    painter.fillRect(rect, QColor(INSET_BACKGROUND))
    draw_frame(painter, rect, 2, OUTLINE)
    painter.fillRect(rect.x(), rect.bottom() + 1, rect.width(), 2, QColor(INSET_EDGE))


_BUTTON_LIGHT_EDGE, _BUTTON_DARK_EDGE = _pick_colour("#5A5348", "#FFFFFF"), _pick_colour("#1B1916", "#FFFFFF")
BUTTON_COLOURS = {  # background, upper edge, lower edge
    "normal": (RAISED, _BUTTON_LIGHT_EDGE, _BUTTON_DARK_EDGE),
    "normal hover": (HOVER_BACKGROUND, _BUTTON_LIGHT_EDGE, _BUTTON_DARK_EDGE),
    "gold": (GOLD, GOLD_LIGHT, GOLD_DEEP),
    "gold hover": ("#FACB66", GOLD_LIGHT, GOLD_DEEP),
    "gold down": ("#D9A238", GOLD_LIGHT, GOLD_DEEP),
    "off": (BUTTON_OFF_BACKGROUND, None, None),
    "inset": (INSET_BACKGROUND, None, None),
}


def draw_button(painter: QPainter, rect: QRect, state: str, is_down: bool = False) -> None:
    """A button without its label; state is a key of BUTTON_COLOURS. Pressed, the light edge is the lower one."""
    x, y, width, height = rect.getRect()
    background, light_edge, dark_edge = BUTTON_COLOURS[state]
    painter.fillRect(x - 2, y, width + 4, height, QColor(OUTLINE))  # the outline has no corners
    painter.fillRect(x, y - 2, width, height + 4, QColor(OUTLINE))
    painter.fillRect(rect, QColor(background))
    if not light_edge or not dark_edge:
        return
    if _IS_HIGH_CONTRAST:  # on black a button needs all four sides
        draw_frame(painter, rect, 2, BORDER)
        return
    upper_edge, lower_edge = (dark_edge, light_edge) if is_down else (light_edge, dark_edge)
    upper_height, lower_height = (4, 2) if is_down else (2, 4)
    painter.fillRect(x, y, width, upper_height, QColor(upper_edge))
    painter.fillRect(x, y + height - lower_height, width, lower_height, QColor(lower_edge))


# ---- small pictures

RIBBON_FRAMES = 4  # until the ribbon is unrolled


def progress_bar_picture(done: float, total: float, width: int = 42, frame: int = 0, height: int = 8) -> QImage:
    """Progress in blocks of 4 art pixels. Without a total the file is read in one piece, and three blocks wander."""
    block_count = (width - 3) // 4
    if total:
        filled_blocks = range(int(block_count * done / total))
    else:
        filled_blocks = [(frame + index) % block_count for index in range(3)]
    rectangles: Rectangles = [(0, 0, width, height, OUTLINE), (1, 1, width - 2, height - 2, "#2C2924")]
    for block in filled_blocks:
        rectangles.append((2 + block * 4, 2, 3, height - 4, GOLD))
        if height == 10:  # the large bar at the bottom right has a dark lower edge
            rectangles.append((2 + block * 4, 7, 3, 1, "#D0892A"))
    return paint_rectangles(width, height, rectangles)


def ribbon_picture(letter_count: int, frame: int = RIBBON_FRAMES) -> QImage:
    """The ribbon behind the headline of a finished batch; frame 1 to RIBBON_FRAMES unrolls it."""
    full_width = letter_count * 8 + 14
    width = max(18, math.floor(full_width * frame / RIBBON_FRAMES + 0.5))
    rectangles: Rectangles = []
    for x, notch_x in [(0, 0), (width + 5, width + 10)]:  # the two ends
        rectangles += [(x, 3, 7, 14, OUTLINE), (x + (1 if not x else 0), 4, 6, 12, "#97581A"),
                       (notch_x, 8, 2, 4, OUTLINE)]
    rectangles += [(4, 0, width + 4, 16, OUTLINE), (5, 1, width + 2, 14, GOLD), (5, 1, width + 2, 1, "#FDE3A2"),
                   (5, 13, width + 2, 2, "#D0892A")]
    return paint_rectangles(full_width + 12, 18, rectangles)


def page_progress_picture(share: float) -> QImage:
    """A page that is Markdown above a golden line and still the document below it."""
    page_width, page_height = 36, 46
    image = QImage(page_width + 4, page_height + 4, QImage.Format.Format_ARGB32_Premultiplied)
    image.fill(Qt.GlobalColor.transparent)
    line_y = math.floor(share * page_height + 0.5)
    painter = QPainter(image)
    if line_y < page_height:  # a height of 0 would mean "all of it" to Qt
        painter.drawImage(2, line_y, load_picture("page"), 0, line_y, page_width, page_height - line_y)
    if line_y > 0:
        painter.drawImage(2, 0, load_picture("page_markdown"), 0, 0, page_width, line_y)
    if 0 < line_y < page_height:
        painter.fillRect(0, line_y - 1, page_width + 4, 2, QColor(OUTLINE))
        painter.fillRect(0, line_y - 1, page_width + 4, 1, QColor(GOLD))
    painter.end()
    return image
