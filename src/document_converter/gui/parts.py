"""Panels, buttons, tabs and the other parts of the window that paint themselves."""

from __future__ import annotations

import time

from PySide6.QtCore import QEvent, QPoint, QRect, QSize, Qt, Signal
from PySide6.QtGui import QColor, QPainter
from PySide6.QtWidgets import QAbstractButton, QFrame, QPushButton, QSizePolicy, QToolTip, QWidget

from . import pictures as art
from .motion import clock

RING = 4  # room around a key for its outline and the ring of the keyboard focus


def ring(painter: QPainter, rect: QRect) -> None:
    """The keyboard is here: a light ring of 2 px inside rect."""
    art.ring(painter, rect, 2, art.STRONG)


class FocusRing:
    """For widgets that show where the keyboard is: after Tab or a key, not after a click with the mouse."""

    _ring = False
    _typing = False  # shared: whether the last thing the user touched was the keyboard

    def has_ring(self) -> bool:
        return self._ring and self.hasFocus()

    def focusInEvent(self, event) -> None:
        reason = event.reason()
        if reason == Qt.FocusReason.OtherFocusReason:  # the window moved the focus itself
            self._ring = FocusRing._typing
        elif reason not in (Qt.FocusReason.ActiveWindowFocusReason, Qt.FocusReason.PopupFocusReason):
            self._ring = FocusRing._typing = reason != Qt.FocusReason.MouseFocusReason
        super().focusInEvent(event)

    def keyPressEvent(self, event) -> None:
        self._ring = FocusRing._typing = True
        super().keyPressEvent(event)

    def mousePressEvent(self, event) -> None:
        self._ring = FocusRing._typing = False
        super().mousePressEvent(event)


class Panel(QFrame):
    """A frame with gold corners and a hard shadow. The margins leave out frame and shadow."""

    def __init__(self, parent: QWidget | None = None, pad: int = 14) -> None:
        super().__init__(parent)
        self.set_pad(pad)

    def set_pad(self, pad: int) -> None:
        self.setContentsMargins(6 + pad, 6 + pad, 10 + pad, 10 + pad)

    def paintEvent(self, event) -> None:
        art.panel(QPainter(self), self.rect().adjusted(0, 0, -4, -4))


class Well(QFrame):
    """The sunken frame around the list and the reading pane."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setContentsMargins(2, 2, 2, 4)

    def paintEvent(self, event) -> None:
        art.well(QPainter(self), self.rect().adjusted(0, 0, 0, -2))


LOOKS = {  # height of the box, room beside the label
    "key": (36, 10), "gold key": (36, 10), "small": (30, 8), "tall": (44, 16), "gold": (44, 20), "answer": (40, 16), "gold answer": (40, 16),
}


class Key(FocusRing, QPushButton):
    """A button. Around its box are 4 px for outline and focus ring; join() takes them away on one side."""

    def __init__(self, text: str, icon: str = "", look: str = "key", parent: QWidget | None = None) -> None:
        super().__init__(text, parent)
        self.look, self._icon, self._hint, self._reason = look, icon, "", ""
        self._room = LOOKS[look][1]
        self._left = self._right = RING
        self._deaf_until = 0.0
        self.setSizePolicy(QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Fixed)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.installEventFilter(self)

    # what it says

    def show_as(self, text: str, icon: str = "") -> None:
        """Another meaning. The gold key is deaf for a moment then, so a double click cannot press the next step."""
        if icon != self._icon and self.look == "gold":
            self._deaf_until = time.monotonic() + 0.4
        self._icon = icon
        self.setText(text)
        self.updateGeometry()
        self.update()

    def set_off(self, reason: str) -> None:
        """Switch the key off and say why, or on again with an empty reason."""
        if reason and not self._reason:
            self._hint = self.toolTip()
        elif not reason and self._reason:
            super().setToolTip(self._hint)
        self._reason = reason
        if reason:
            super().setToolTip(reason)
        self.setAccessibleDescription(self.toolTip())
        self.setEnabled(not reason)

    def setToolTip(self, words: str) -> None:
        self._hint = words
        if not self._reason:
            super().setToolTip(words)
            self.setAccessibleDescription(words)

    def join(self, left: bool = False, right: bool = False) -> None:
        """Stand 2 px beside a neighbour: put both into a layout with spacing 0."""
        self._left, self._right = 1 if left else RING, 1 if right else RING
        self.updateGeometry()

    def set_room(self, room: int) -> None:
        """Space beside the label: the gold key has 20, and 12 in a small window."""
        self._room = room
        self.updateGeometry()

    # size and picture

    def box(self) -> QRect:
        return self.rect().adjusted(self._left, RING, -self._right, -RING)

    def sizeHint(self) -> QSize:
        height = LOOKS[self.look][0]
        letter, gap = (16, 12) if self.look == "gold" else (10, 6)
        words = len(self.text()) * letter
        width = 2 * self._room + words + (24 + (gap if words else 0) if self._icon else 0)
        if not self.text():
            width = 30 if self._icon == "down" else height
        return QSize(width + self._left + self._right, height + 2 * RING)

    minimumSizeHint = sizeHint

    def paintEvent(self, event) -> None:
        painter, box, gold = QPainter(self), self.box(), self.look.startswith("gold")
        off, down, over = not self.isEnabled(), self.isDown(), self.underMouse()
        state = "off" if off else ("gold" if gold else "key") + (" down" if gold and down else " hover" if over else "")
        art.key(painter, box, state, down)
        big = self.look == "gold"
        letter, high, gap = (16, 16, 12) if big else (10, 25, 6)
        words = len(self.text()) * letter
        x = box.x() + (box.width() - words - (24 + (gap if words else 0) if self._icon else 0)) // 2
        # The thick lower edge lifts the label a little; a narrow key with nothing but a sign has it in the middle.
        lift = 0 if off or not words and box.width() <= box.height() else 2
        middle = box.y() * 2 + box.height() - lift + (4 if down else 0)
        if self._icon:
            tint = "@off" if off else "@on-gold" if gold else ""
            art.show(painter, x, (middle - 24) // 2, art.picture(f"icon_{self._icon}{tint}"))
            x += 24 + gap
        if words:
            colour = art.OFF if off else art.ON_GOLD if gold else art.STRONG if over else art.TEXT
            art.write(painter, x, (middle - high + 1) // 2, self.text(), colour, big)
        if self.has_ring():
            ring(painter, self.rect())

    def keyPressEvent(self, event) -> None:
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter) and not event.modifiers():
            self.click()
            return
        super().keyPressEvent(event)

    def mousePressEvent(self, event) -> None:
        if time.monotonic() >= self._deaf_until:
            super().mousePressEvent(event)

    def eventFilter(self, watched, event) -> bool:
        if watched is self and event.type() == QEvent.Type.MouseButtonPress and self._reason:
            QToolTip.showText(event.globalPosition().toPoint() + QPoint(0, 12), self._reason, self)
        return False


class Tabs(FocusRing, QWidget):
    """The tabs above the reading pane: 36 px high, with 2 px above for the outline."""

    changed = Signal(str)

    def __init__(self, parent: QWidget | None = None, room: int = 14) -> None:
        super().__init__(parent)
        self._tabs: list[tuple[str, str]] = []
        self.current, self._room, self._over = "", room, ""
        self.setFixedHeight(38)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setMouseTracking(True)

    def set_room(self, room: int) -> None:
        """Space beside the labels: 14, or 10 in a small window."""
        self._room = room
        self.update()

    def set_tabs(self, tabs: list[tuple[str, str]], current: str = "") -> None:
        self._tabs = list(tabs)
        keys = [key for key, _ in tabs]
        self.current = current if current in keys else self.current if self.current in keys else keys[0] if keys else ""
        self._describe()
        self.updateGeometry()
        self.update()

    def _describe(self) -> None:
        self.setAccessibleName(", ".join(label for _, label in self._tabs))
        self.setAccessibleDescription(dict(self._tabs).get(self.current, "") + " is open")

    def _places(self) -> list[tuple[str, str, QRect]]:
        x, places = 0, []
        for key, label in self._tabs:
            width = len(label) * 10 + 2 * self._room
            places.append((key, label, QRect(x, 2, width, 36)))
            x += width + 4
        return places

    def sizeHint(self) -> QSize:
        places = self._places()
        return QSize(places[-1][2].right() + 3 if places else 0, 38)

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        for key, label, rect in self._places():
            here = key == self.current
            if here:
                painter.fillRect(rect.adjusted(-2, 0, 2, 0), QColor(art.INK))
                painter.fillRect(rect.adjusted(0, -2, 0, 0), QColor(art.INK))
                painter.fillRect(rect, QColor(art.WELL))
                painter.fillRect(rect.x(), rect.y(), rect.width(), 2, QColor(art.GOLD))
            colour = art.GOLD if here else art.STRONG if key == self._over else art.ORANGE if label[-1:].isdigit() else art.MUTED
            art.write(painter, rect.x() + self._room, rect.y() + 6, label, colour)
            if here and self.has_ring():
                ring(painter, rect.adjusted(2, 2, -2, -2))

    def _open(self, key: str) -> None:
        if key and key != self.current:
            self.current = key
            self._describe()
            self.update()
            self.changed.emit(key)

    def _at(self, point: QPoint) -> str:
        return next((key for key, _, rect in self._places() if rect.contains(point)), "")

    def mousePressEvent(self, event) -> None:
        super().mousePressEvent(event)
        self._open(self._at(event.position().toPoint()))
        self.update()

    def mouseMoveEvent(self, event) -> None:
        over = self._at(event.position().toPoint())
        if over != self._over:
            self._over = over
            self.setCursor(Qt.CursorShape.PointingHandCursor if over else Qt.CursorShape.ArrowCursor)
            self.update()

    def leaveEvent(self, event) -> None:
        self._over = ""
        self.update()

    def keyPressEvent(self, event) -> None:
        step = {Qt.Key.Key_Right: 1, Qt.Key.Key_Left: -1}.get(event.key())
        if not step or not self._tabs:
            super().keyPressEvent(event)
            return
        keys = [key for key, _ in self._tabs]
        self._ring = FocusRing._typing = True
        self._open(keys[(keys.index(self.current) + step) % len(keys)])


class Meter(QWidget):
    """How far a batch is, in the place of the gold key and as large as it."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._share, self._text = 0.0, ""
        self.setSizePolicy(QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Fixed)

    def set(self, done: float, total: float, text: str) -> None:
        share = min(1.0, done / total) if total else 0.0
        if (int(share * 19), text) != (int(self._share * 19), self._text):
            self.update()
        self._share, self._text = share, text
        self.setAccessibleName(f"{text}, {round(share * 100)} percent")

    def sizeHint(self) -> QSize:
        return QSize(max(316, 24 + len(self._text) * 10 + 12 + 164) + 2 * RING, 44 + 2 * RING)

    def minimumSizeHint(self) -> QSize:
        return QSize(284 + 2 * RING, 44 + 2 * RING)

    def paintEvent(self, event) -> None:
        painter, box = QPainter(self), self.rect().adjusted(RING, RING, -RING, -RING)
        painter.fillRect(box.x(), box.bottom() + 1, box.width(), 4, QColor(art.WELL_EDGE))
        art.key(painter, box, "well")
        art.write(painter, box.x() + 12, box.y() + 10, self._text, art.STRONG)
        # The bar gives way to the text: 19 blocks when there is room, fewer in a small window.
        blocks = min(19, (box.width() - 24 - len(self._text) * 10 - 12 - 12) // 8)
        if blocks > 2:
            width = blocks * 4 + 6 if blocks == 19 else blocks * 4 + 3
            art.show(painter, box.right() + 1 - 12 - width * 2, box.y() + 12, art.meter(self._share, 1, width, height=10))


class Torch(FocusRing, QAbstractButton):
    """Burns while animations are on; pressing it puts them out."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setFixedSize(44 + 2 * RING, 44 + 2 * RING)
        self.setCheckable(True)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setAccessibleName("Calm: no animations")
        self.clicked.connect(lambda: clock().set_calm(not clock().calm))
        clock().calm_changed.connect(self._show)
        self._show(clock().calm)

    def _show(self, calm: bool) -> None:
        self.setChecked(calm)
        self.setToolTip("Calm. Press to turn animations on." if calm else "Animations are on. Press for calm.")
        self.update()

    def paintEvent(self, event) -> None:
        painter, box = QPainter(self), self.rect().adjusted(RING, RING, -RING, -RING)
        art.key(painter, box, "key hover" if self.underMouse() else "key", self.isDown())
        art.show(painter, box.x() + 10, box.y() + (12 if self.isDown() else 10), art.picture("torch_off" if self.isChecked() else "torch_on"))
        if self.has_ring():
            ring(painter, self.rect())
