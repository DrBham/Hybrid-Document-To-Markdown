"""The strip at the top: what is going on, in words on the left and as a picture on the right."""

from __future__ import annotations

import math
from textwrap import shorten, wrap

from PySide6.QtCore import QRect, QSize, Qt, Signal
from PySide6.QtGui import QColor, QPainter
from PySide6.QtWidgets import QAbstractButton, QSizePolicy, QWidget

from . import pictures as art
from .motion import clock
from .parts import FocusRing, ring
from .wording import tip

SHADOW = 4


class _Word(FocusRing, QAbstractButton):
    """A word under a station that leads to the files it counts."""

    def __init__(self, colour: str, parent: QWidget) -> None:
        super().__init__(parent)
        self.colour = colour
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover)
        self.hide()

    def say(self, words: str, colour: str = "") -> None:
        self.colour = colour or self.colour
        if words != self.text():
            self.setText(words)
            self.setFixedSize(len(words) * 10, 25)
        self.setVisible(bool(words))
        self.update()

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        art.write(painter, 0, 0, self.text(), self.colour)
        if self.underMouse():
            painter.fillRect(0, 23, self.width(), 2, QColor(self.colour))
        if self.has_ring():
            ring(painter, self.rect())


class Strip(QWidget):
    """112 px high, 92 in a small window, and 4 px more for the hard shadow."""

    failed_clicked = Signal()
    check_clicked = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self._compact = False
        self._headline = self._sentence = self._shown = ""
        self._ribbon = 0  # 0 none, 1 to 4 unrolling
        self._bad = False
        self._numbers = (0, 0, 0, 0, 0, 0)
        self._busy = False
        self._desk = art.Desk(1, 50, clock().calm)
        self._failed = _Word(art.RED, self)
        self._check = _Word(art.ORANGE, self)
        self._failed.setToolTip("Go to the next file that failed and read why")
        self._check.setToolTip("Go to the next file with a place worth a look")
        self._failed.clicked.connect(self.failed_clicked)
        self._check.clicked.connect(self.check_clicked)
        clock().calm_changed.connect(self._set_calm)

    # where things are

    def sizeHint(self) -> QSize:
        return QSize(980, (92 if self._compact else 112) + SHADOW)

    minimumSizeHint = sizeHint

    def _words(self) -> QRect:
        high = self.height() - SHADOW - 12
        return QRect(6, 6, 364 if self._compact else 520 if self.width() >= 1320 else 500, high)

    def _scene(self) -> QRect:
        left = self._words().right() + 1 + 6
        return QRect(left, 6, self.width() - SHADOW - 6 - left, self.height() - SHADOW - 12)

    def set_compact(self, compact: bool) -> None:
        self._compact = compact
        self.setFixedHeight((92 if compact else 112) + SHADOW)
        self._fit()

    def resizeEvent(self, event) -> None:
        self._fit()

    def _fit(self) -> None:
        scene = self._scene()
        self._desk.width, self._desk.height = max(1, scene.width() // 2), max(1, scene.height() // 2)
        self._desk.refresh()
        self._place_words()
        self._shorten()
        self.update()

    # what happened

    def say(self, headline: str, sentence: str, ribbon: bool = False, bad: bool = False) -> None:
        if ribbon and not self._ribbon:
            self._ribbon = 4 if clock().calm else 1
            clock().run(self, self._step)
        elif not ribbon:
            self._ribbon = 0
        self._headline, self._sentence, self._bad = headline, sentence, bad
        self._shorten()
        self.setAccessibleName(f"{headline}. {sentence}".replace("\n", ", "))
        self.update(self._words().adjusted(-1, -3, 1, 1))  # the ribbon rises over the frame in a small window

    def _shorten(self) -> None:
        """There is room for two lines. A longer sentence ends in "…" there and stands in the hint as a whole."""
        letters = (self._words().width() - (14 if self._compact else 30)) // 10
        lines = [line for part in self._sentence.split("\n") for line in wrap(part, letters)]
        fits = len(lines) < 3
        self._shown = self._sentence if fits else f"{lines[0]}\n{shorten(' '.join(lines[1:]), letters, placeholder=' …')}"
        self.setToolTip("" if fits else tip(self._sentence))

    def count(self, files: int, waiting: int, converted: int, to_check: int, failed: int, saved: int) -> None:
        numbers = (files, waiting, converted, to_check, failed, saved)
        if numbers == self._numbers:
            return
        self._numbers = numbers
        desk = self._desk
        desk.files, desk.waiting, desk.converted, desk.failed = files, waiting, converted, failed
        if not saved:
            desk.lid = 0
        self._failed.say(f"{failed:,} failed" if failed else "")
        self._check.say(f"{to_check:,} to check" if to_check else "")
        self._place_words()
        desk.refresh()
        self.update(self._scene())
        scene = "" if not files else f"{waiting} waiting, {converted} converted, {saved} saved"
        self.setAccessibleDescription(scene)

    def set_busy(self, busy: bool) -> None:
        self._busy = self._desk.busy = busy
        self._move()

    def added(self) -> None:
        self._desk.added()
        self._move()

    def started(self) -> None:
        self._desk.started()
        self._move()

    def finished(self, good: bool) -> None:
        self._desk.finished(good)
        self._move()

    def saved(self, files: int) -> None:
        self._desk.saved(files)
        self._move()

    # motion

    def _set_calm(self, calm: bool) -> None:
        self._desk.calm = calm
        if calm:
            self._desk.settle()
            self._ribbon = min(1, self._ribbon) * 4
        self._move()

    def _move(self) -> None:
        self._repaint(self._desk.refresh())
        clock().run(self, self._step)

    def _repaint(self, art_rect: QRect) -> None:
        if not art_rect.isEmpty():
            scene = self._scene()
            changed = QRect(scene.x() + art_rect.x() * 2, scene.y() + art_rect.y() * 2, art_rect.width() * 2, art_rect.height() * 2)
            self.update(changed.adjusted(-1, -1, 1, 1))  # at 125 % an edge lies between two pixels of the screen

    def _step(self) -> bool:
        if self._desk.moving:
            self._repaint(self._desk.tick())
        if 0 < self._ribbon < 4:
            self._ribbon += 1
            self.update(self._words().adjusted(-1, -3, 1, 1))
        return self._desk.moving or 0 < self._ribbon < 4

    # the picture

    def _stations(self) -> list[tuple[int, int]]:
        scene, desk = self._scene(), self._desk
        at, top = art.places(desk.width), scene.y() + (desk.height - art.floor_height(desk.height)) * 2 - 72
        second = at["label_2"] if self._numbers[0] else at["desk"] + 55
        return [(scene.x() + x * 2, top) for x in (at["label_1"], second, at["label_3"])]

    def _place_words(self) -> None:
        first, second, _ = self._stations()
        self._failed.move(first[0], first[1] + 42)
        self._check.move(second[0], second[1] + 42)

    def paintEvent(self, event) -> None:
        painter, dirty = QPainter(self), event.rect()
        frame, words, scene = self.rect().adjusted(0, 0, -SHADOW, -SHADOW), self._words(), self._scene()
        if not scene.contains(dirty):
            art.panel(painter, frame)
            painter.fillRect(words, QColor(art.WELL))
            painter.fillRect(scene.x() - 6, scene.y(), 6, scene.height(), QColor(art.INK))
            painter.fillRect(scene.x() - 4, scene.y(), 2, scene.height(), QColor(art.LINE))
            self._paint_words(painter, words)
        part = dirty.translated(-scene.topLeft())
        # Two art pixels more on every side: at 125 % the edge of the piece is soft and must lie outside of what Qt repaints.
        part = QRect(part.x() // 2 - 2, part.y() // 2 - 2, part.width() // 2 + 5, part.height() // 2 + 5) & self._desk.image.rect()
        if not part.isEmpty():
            painter.setClipRect(scene)
            art.show(painter, scene.x(), scene.y(), self._desk.image, part)
            self._paint_stations(painter, dirty)
            painter.setClipping(False)
        if not scene.adjusted(12, 12, -12, -12).contains(dirty):
            art.corners(painter, frame)

    def _paint_words(self, painter: QPainter, area: QRect) -> None:
        x, y = area.x() + (10 if self._compact else 18), area.y() + (8 if self._compact else 16)
        headline = self._headline
        if self._ribbon:
            ribbon = art.ribbon(len(headline), self._ribbon)
            art.show(painter, area.x() + (0 if self._compact else 8), area.y() + (-2 if self._compact else 6), ribbon)
            headline = headline[:math.ceil(len(headline) * self._ribbon / 4)]
            art.write(painter, x + 16, y, headline, art.ON_GOLD, big=True)
        else:
            fits = x + len(headline) * 16 <= area.right() + 1  # else in the small letters: 1,200 converted, 35 failed
            art.write(painter, x, y if fits else y - 5, headline, art.GOLD, big=fits)
        painter.save()
        y += (22 if self._compact else 26) + (4 if self._ribbon else 0)
        painter.setFont(art.font())
        painter.setPen(QColor(art.RED if self._bad else art.TEXT))
        room = QRect(x, y, area.right() + 1 - x - (4 if self._compact else 12), 50)
        painter.setClipRect(room)
        painter.drawText(room, Qt.TextFlag.TextWordWrap, self._shown)
        painter.restore()

    def _paint_stations(self, painter: QPainter, dirty: QRect) -> None:
        files, waiting, converted, _, _, saved = self._numbers
        named = [(waiting, "waiting"), (converted, "converted"), (saved, "saved")] if files else [(1, "Add"), (2, "Convert"), (3, "Save")]
        for (x, y), (number, word) in zip(self._stations(), named):
            if not dirty.intersects(QRect(x, y, 100, 45)):
                continue
            dim = files and not number
            digits, room = f"{number:,}", {"waiting": 80, "converted": 100}.get(word, self._scene().right() + 1 - x)
            fits = len(digits) * 16 <= room  # else in the small letters: 10,000
            if word == "saved":
                x = min(x, self._scene().right() - 3 - len(digits) * (16 if fits else 10))
            art.write(painter, x, y if fits else y - 5, digits, art.MUTED if dim else art.STRONG if files else art.GOLD, big=fits)
            art.write(painter, x, y + 20, word, art.MUTED if dim else art.TEXT)
