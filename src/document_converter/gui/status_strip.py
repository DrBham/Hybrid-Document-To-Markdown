"""The strip at the top: what is going on, in words on the left and as a picture on the right."""

from __future__ import annotations

import math
from textwrap import shorten, wrap

from PySide6.QtCore import QRect, QSize, Qt, Signal
from PySide6.QtGui import QColor, QPainter
from PySide6.QtWidgets import QAbstractButton, QSizePolicy, QWidget

from . import artwork as art
from .animation import animation_clock
from .widgets import FocusRingMixin, draw_keyboard_focus
from .messages import tooltip_html

SHADOW_WIDTH = 4
FRAME_WIDTH = 6
STRIP_HEIGHT, COMPACT_STRIP_HEIGHT = 112, 92  # without the shadow


class StripButton(FocusRingMixin, QAbstractButton):
    """The words "2 failed" or "1 to check" under a counter; a click leads to these files."""

    def __init__(self, colour: str, parent: QWidget) -> None:
        super().__init__(parent)
        self.colour = colour
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover)
        self.hide()

    def show_text(self, text: str) -> None:
        """Without a text the button hides."""
        if text != self.text():
            self.setText(text)
            self.setFixedSize(len(text) * art.LETTER_WIDTH, art.LINE_HEIGHT)
        self.setVisible(bool(text))
        self.update()

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        art.draw_text(painter, 0, 0, self.text(), self.colour)
        if self.underMouse():
            painter.fillRect(0, 23, self.width(), 2, QColor(self.colour))
        if self.has_focus_ring():
            draw_keyboard_focus(painter, self.rect())


class StatusStrip(QWidget):
    """Headline and sentence on the left, the desk of the scribe with three counters of files on the right."""

    failed_clicked = Signal()
    to_check_clicked = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self._is_compact = False
        self._headline = self._sentence = ""
        self._shown_sentence = ""  # as much of it as there is room for
        self._ribbon_frame = 0  # behind the headline: 0 none, 1 to art.RIBBON_FRAMES while it unrolls
        self._is_bad = False  # the sentence is bad news
        self._counts = (0, 0, 0, 0, 0, 0)  # see set_counts()
        self._desk_scene = art.DeskScene(1, 50, animation_clock().is_motion_reduced)
        self._failed_button = StripButton(art.RED, self)
        self._to_check_button = StripButton(art.ORANGE, self)
        self._failed_button.setToolTip("Go to the next file that failed and read why")
        self._to_check_button.setToolTip("Go to the next file with a place worth a look")
        self._failed_button.clicked.connect(self.failed_clicked)
        self._to_check_button.clicked.connect(self.to_check_clicked)

    # where things are

    def _full_height(self) -> int:
        return (COMPACT_STRIP_HEIGHT if self._is_compact else STRIP_HEIGHT) + SHADOW_WIDTH

    def sizeHint(self) -> QSize:
        return QSize(980, self._full_height())

    minimumSizeHint = sizeHint

    def _message_area(self) -> QRect:
        if self._is_compact:
            width = 364
        else:
            width = 520 if self.width() >= 1320 else 500
        return QRect(FRAME_WIDTH, FRAME_WIDTH, width, self.height() - SHADOW_WIDTH - 2 * FRAME_WIDTH)

    def _scene_area(self) -> QRect:
        left = self._message_area().right() + 1 + FRAME_WIDTH
        return QRect(left, FRAME_WIDTH, self.width() - SHADOW_WIDTH - FRAME_WIDTH - left,
                     self.height() - SHADOW_WIDTH - 2 * FRAME_WIDTH)

    def set_compact(self, is_compact: bool) -> None:
        self._is_compact = is_compact
        self.setFixedHeight(self._full_height())
        self._fit_layout()

    def resizeEvent(self, event) -> None:
        self._fit_layout()

    def _fit_layout(self) -> None:
        scene_area = self._scene_area()
        self._desk_scene.width = max(1, scene_area.width() // art.SCALE)
        self._desk_scene.height = max(1, scene_area.height() // art.SCALE)
        self._desk_scene.refresh()
        self._place_buttons()
        self._fit_sentence()
        self.update()

    # what happened

    def show_message(self, headline: str, sentence: str, has_ribbon: bool = False, is_bad: bool = False) -> None:
        if has_ribbon and not self._ribbon_frame:
            self._ribbon_frame = art.RIBBON_FRAMES if animation_clock().is_motion_reduced else 1
            animation_clock().run(self, self._next_frame)
        elif not has_ribbon:
            self._ribbon_frame = 0
        self._headline, self._sentence, self._is_bad = headline, sentence, is_bad
        self._fit_sentence()
        self.setAccessibleName(f"{headline}. {sentence}".replace("\n", ", "))
        self._update_message_area()

    def _update_message_area(self) -> None:
        self.update(self._message_area().adjusted(-1, -3, 1, 1))  # in a small window the ribbon covers the frame above

    def _fit_sentence(self) -> None:
        """There is room for two lines. A longer sentence ends in "…" there, and the tooltip has all of it."""
        letters_per_line = (self._message_area().width() - (14 if self._is_compact else 30)) // art.LETTER_WIDTH
        lines = [line for part in self._sentence.split("\n") for line in wrap(part, letters_per_line)]
        if len(lines) < 3:
            self._shown_sentence = self._sentence
            self.setToolTip("")
        else:
            second_line = shorten(" ".join(lines[1:]), letters_per_line, placeholder=" …")
            self._shown_sentence = f"{lines[0]}\n{second_line}"
            self.setToolTip(tooltip_html(self._sentence))

    def set_counts(self, files: int, waiting: int, converted: int, to_check: int, failed: int, saved: int) -> None:
        """How many files there are in all, and how many in each state; ``to_check`` counts among the converted."""
        counts = (files, waiting, converted, to_check, failed, saved)
        if counts == self._counts:
            return
        self._counts = counts
        scene = self._desk_scene
        scene.file_count, scene.waiting_count = files, waiting
        scene.converted_count, scene.failed_count = converted, failed
        if not saved:
            scene.lid_frame = 0
        self._failed_button.show_text(f"{failed:,} failed" if failed else "")
        self._to_check_button.show_text(f"{to_check:,} to check" if to_check else "")
        self._place_buttons()
        scene.refresh()
        self.update(self._scene_area())
        self.setAccessibleDescription(
            f"{waiting} waiting, {converted} converted, {saved} saved" if files else "")

    def set_busy(self, is_busy: bool) -> None:
        self._desk_scene.is_busy = is_busy
        self._start_animation()

    def show_added_files(self) -> None:
        self._desk_scene.show_added_files()
        self._start_animation()

    def show_started_file(self) -> None:
        self._desk_scene.show_started_file()
        self._start_animation()

    def show_finished_file(self, is_converted: bool) -> None:
        self._desk_scene.show_finished_file(is_converted)
        self._start_animation()

    def show_saved_files(self, saved_count: int) -> None:
        self._desk_scene.show_saved_files(saved_count)
        self._start_animation()

    # motion

    def _start_animation(self) -> None:
        self._update_scene(self._desk_scene.refresh())
        animation_clock().run(self, self._next_frame)

    def _update_scene(self, changed: QRect) -> None:
        """Let Qt repaint a part of the scene, given in art pixels."""
        if not changed.isEmpty():
            scene_area = self._scene_area()
            area = QRect(scene_area.x() + changed.x() * art.SCALE, scene_area.y() + changed.y() * art.SCALE,
                         changed.width() * art.SCALE, changed.height() * art.SCALE)
            self.update(area.adjusted(-1, -1, 1, 1))  # at 125 % an edge lies between two pixels of the screen

    def _next_frame(self) -> bool:
        """One step of the animation; returns whether there is more to come."""
        if self._desk_scene.is_moving:
            self._update_scene(self._desk_scene.advance_frame())
        if 0 < self._ribbon_frame < art.RIBBON_FRAMES:
            self._ribbon_frame += 1
            self._update_message_area()
        return self._desk_scene.is_moving or 0 < self._ribbon_frame < art.RIBBON_FRAMES

    # the picture

    def _counter_positions(self) -> list[tuple[int, int]]:
        """Upper left corners of the three counters: waiting, converted and saved."""
        scene_area, scene = self._scene_area(), self._desk_scene
        left = art.furniture_positions(scene.width)
        floor_top = scene_area.y() + (scene.height - art.floor_height(scene.height)) * art.SCALE
        file_count = self._counts[0]
        second_x = left["label_2"] if file_count else left["desk"] + 55
        return [(scene_area.x() + x * art.SCALE, floor_top - 72) for x in (left["label_1"], second_x, left["label_3"])]

    def _place_buttons(self) -> None:
        """Failed files stand below the first counter, files to check below the second."""
        (waiting_x, waiting_y), (converted_x, converted_y), _saved = self._counter_positions()
        self._failed_button.move(waiting_x, waiting_y + 42)
        self._to_check_button.move(converted_x, converted_y + 42)

    def paintEvent(self, event) -> None:
        painter, dirty = QPainter(self), event.rect()
        frame = self.rect().adjusted(0, 0, -SHADOW_WIDTH, -SHADOW_WIDTH)
        message_area, scene_area = self._message_area(), self._scene_area()
        if not scene_area.contains(dirty):
            art.draw_panel_frame(painter, frame)
            painter.fillRect(message_area, QColor(art.INSET_BACKGROUND))
            painter.fillRect(scene_area.x() - 6, scene_area.y(), 6, scene_area.height(), QColor(art.OUTLINE))
            painter.fillRect(scene_area.x() - 4, scene_area.y(), 2, scene_area.height(), QColor(art.BORDER))
            self._paint_message(painter, message_area)
        part = dirty.translated(-scene_area.topLeft())
        # Two art pixels more on every side: at 125 % the edge of the piece is soft and must lie outside of what Qt
        # repaints.
        part = QRect(part.x() // 2 - 2, part.y() // 2 - 2, part.width() // 2 + 5, part.height() // 2 + 5)
        part &= self._desk_scene.image.rect()
        if not part.isEmpty():
            painter.setClipRect(scene_area)
            art.draw_picture(painter, scene_area.x(), scene_area.y(), self._desk_scene.image, part)
            self._paint_counters(painter, dirty)
            painter.setClipping(False)
        if not scene_area.adjusted(12, 12, -12, -12).contains(dirty):
            art.draw_gold_corners(painter, frame)

    def _paint_message(self, painter: QPainter, area: QRect) -> None:
        x = area.x() + (10 if self._is_compact else 18)
        y = area.y() + (8 if self._is_compact else 16)
        self._paint_headline(painter, area, x, y)
        y += 22 if self._is_compact else 26
        if self._ribbon_frame:
            y += 4
        painter.save()
        painter.setFont(art.pixel_font())
        painter.setPen(QColor(art.RED if self._is_bad else art.TEXT))
        right_margin = 4 if self._is_compact else 12
        sentence_area = QRect(x, y, area.right() + 1 - x - right_margin, 2 * art.LINE_HEIGHT)
        painter.setClipRect(sentence_area)
        painter.drawText(sentence_area, Qt.TextFlag.TextWordWrap, self._shown_sentence)
        painter.restore()

    def _paint_headline(self, painter: QPainter, area: QRect, x: int, y: int) -> None:
        letter_count = len(self._headline)
        if not self._ribbon_frame:
            # A headline like "1,200 converted, 35 failed" can be too long for the big letters.
            is_big = x + letter_count * art.BIG_LETTER_WIDTH <= area.right() + 1
            art.draw_text(painter, x, y if is_big else y - 5, self._headline, art.GOLD, is_big=is_big)
            return
        ribbon_x = area.x() + (0 if self._is_compact else 8)
        ribbon_y = area.y() + (-2 if self._is_compact else 6)
        art.draw_picture(painter, ribbon_x, ribbon_y, art.ribbon_picture(letter_count, self._ribbon_frame))
        shown_count = math.ceil(letter_count * self._ribbon_frame / art.RIBBON_FRAMES)
        art.draw_text(painter, x + 16, y, self._headline[:shown_count], art.TEXT_ON_GOLD, is_big=True)

    def _paint_counters(self, painter: QPainter, dirty: QRect) -> None:
        """The numbers of files with a word below each; the three steps of the app while the list is empty."""
        file_count, waiting, converted, _to_check, _failed, saved = self._counts
        if file_count:
            counters = [(waiting, "waiting"), (converted, "converted"), (saved, "saved")]
        else:
            counters = [(1, "Add"), (2, "Convert"), (3, "Save")]
        scene_right = self._scene_area().right()
        for (x, y), (number, label) in zip(self._counter_positions(), counters):
            if not dirty.intersects(QRect(x, y, 100, 45)):
                continue
            digits = f"{number:,}"
            room = {"waiting": 80, "converted": 100}.get(label, scene_right + 1 - x)
            is_big = len(digits) * art.BIG_LETTER_WIDTH <= room  # 10,000 is too long for the big letters
            if label == "saved":
                x = min(x, scene_right - 3 - len(digits) * (art.BIG_LETTER_WIDTH if is_big else art.LETTER_WIDTH))
            is_dim = file_count and not number
            if is_dim:
                number_colour, label_colour = art.MUTED_TEXT, art.MUTED_TEXT
            else:
                number_colour, label_colour = art.STRONG_TEXT if file_count else art.GOLD, art.TEXT
            art.draw_text(painter, x, y if is_big else y - 5, digits, number_colour, is_big=is_big)
            art.draw_text(painter, x, y + 20, label, label_colour)
