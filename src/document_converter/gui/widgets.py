"""Panels, buttons, tabs and the other parts of the window that paint themselves."""

from __future__ import annotations

import time

from PySide6.QtCore import QEvent, QPoint, QRect, QSize, Qt, Signal
from PySide6.QtGui import QColor, QPainter
from PySide6.QtWidgets import QFrame, QPushButton, QSizePolicy, QToolTip, QWidget

from . import artwork as art

FOCUS_RING_MARGIN = 4  # room around a button for its outline and the ring of the keyboard focus
ICON_SIZE = 24


def draw_keyboard_focus(painter: QPainter, rect: QRect) -> None:
    """The keyboard is here: a light ring of 2 px inside rect."""
    art.draw_frame(painter, rect, 2, art.STRONG_TEXT)


class FocusRingMixin:
    """For widgets that show where the keyboard is: after Tab or a key, not after a click with the mouse."""

    _is_keyboard_focus = False
    _is_keyboard_in_use = False  # shared by all: whether the last thing the user touched was the keyboard

    def has_focus_ring(self) -> bool:
        return self._is_keyboard_focus and self.hasFocus()

    def focusInEvent(self, event) -> None:
        reason = event.reason()
        if reason == Qt.FocusReason.OtherFocusReason:  # the window moved the focus itself
            self._is_keyboard_focus = FocusRingMixin._is_keyboard_in_use
        elif reason not in (Qt.FocusReason.ActiveWindowFocusReason, Qt.FocusReason.PopupFocusReason):
            self._set_keyboard_in_use(reason != Qt.FocusReason.MouseFocusReason)
        super().focusInEvent(event)

    def keyPressEvent(self, event) -> None:
        self._set_keyboard_in_use(True)
        super().keyPressEvent(event)

    def mousePressEvent(self, event) -> None:
        self._set_keyboard_in_use(False)
        super().mousePressEvent(event)

    def _set_keyboard_in_use(self, is_in_use: bool) -> None:
        self._is_keyboard_focus = FocusRingMixin._is_keyboard_in_use = is_in_use


class FramedPanel(QFrame):
    """A frame with gold corners and a hard shadow. The margins leave out frame and shadow."""

    def __init__(self, parent: QWidget | None = None, padding: int = 14) -> None:
        super().__init__(parent)
        self.set_padding(padding)

    def set_padding(self, padding: int) -> None:
        self.setContentsMargins(6 + padding, 6 + padding, 10 + padding, 10 + padding)

    def paintEvent(self, event) -> None:
        art.draw_panel_frame(QPainter(self), self.rect().adjusted(0, 0, -4, -4))


class InsetFrame(QFrame):
    """The sunken frame around the list and the reading pane."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setContentsMargins(2, 2, 2, 4)

    def paintEvent(self, event) -> None:
        art.draw_inset_frame(QPainter(self), self.rect().adjusted(0, 0, 0, -2))


BUTTON_LOOKS = {  # height of the box, space on each side of the label
    "normal": (36, 10), "gold normal": (36, 10), "small": (30, 8), "tall": (44, 16), "gold": (44, 20),
    "answer": (40, 16), "gold answer": (40, 16),
}


class PixelButton(FocusRingMixin, QPushButton):
    """A button. Around its box are 4 px for outline and focus ring; join() takes them away on one side.

    ``look`` is a key of BUTTON_LOOKS. Only "gold", the button for the next step, has the big letters.
    """

    CLICK_PAUSE_SECONDS = 0.4  # after the gold button got another meaning

    def __init__(self, text: str, icon: str = "", look: str = "normal", parent: QWidget | None = None) -> None:
        super().__init__(text, parent)
        self.look, self._icon = look, icon
        self._tooltip = self._disabled_reason = ""
        _height, self._label_margin = BUTTON_LOOKS[look]
        self.left_margin = self.right_margin = FOCUS_RING_MARGIN
        self._ignore_clicks_until = 0.0
        self.setSizePolicy(QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Fixed)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.installEventFilter(self)

    # what it says

    def show_as(self, text: str, icon: str = "") -> None:
        """Show another label. With another icon, the gold button ignores the mouse for a moment.

        Otherwise the second click of a double click would press the next step.
        """
        if icon != self._icon and self.look == "gold":
            self._ignore_clicks_until = time.monotonic() + self.CLICK_PAUSE_SECONDS
        self._icon = icon
        self.setText(text)
        self.updateGeometry()
        self.update()

    def set_disabled_reason(self, reason: str) -> None:
        """Switch the button off and say why, or on again with an empty reason."""
        if reason and not self._disabled_reason:
            self._tooltip = self.toolTip()
        elif not reason and self._disabled_reason:
            super().setToolTip(self._tooltip)
        self._disabled_reason = reason
        if reason:
            super().setToolTip(reason)
        self.setAccessibleDescription(self.toolTip())
        self.setEnabled(not reason)

    def setToolTip(self, text: str) -> None:
        """A button that is off keeps its reason there, and gets this text when it is on again."""
        self._tooltip = text
        if not self._disabled_reason:
            super().setToolTip(text)
            self.setAccessibleDescription(text)

    def join(self, left: bool = False, right: bool = False) -> None:
        """Stand 2 px beside a neighbour on this side: put both into a layout with spacing 0."""
        self.left_margin = 1 if left else FOCUS_RING_MARGIN
        self.right_margin = 1 if right else FOCUS_RING_MARGIN
        self.updateGeometry()

    def set_label_margin(self, margin: int) -> None:
        """Space on each side of the label: the gold button has 20, and 12 in a small window."""
        self._label_margin = margin
        self.updateGeometry()

    # size and picture

    def box(self) -> QRect:
        """The button itself, without its outline and the room for the focus ring."""
        return self.rect().adjusted(self.left_margin, FOCUS_RING_MARGIN, -self.right_margin, -FOCUS_RING_MARGIN)

    def _content_widths(self) -> tuple[int, int, int]:
        """Width of the label, of the gap between icon and label, and of icon, gap and label together."""
        letter_width, gap = (art.BIG_LETTER_WIDTH, 12) if self.look == "gold" else (art.LETTER_WIDTH, 6)
        label_width = len(self.text()) * letter_width
        icon_width = ICON_SIZE + (gap if label_width else 0) if self._icon else 0
        return label_width, gap, icon_width + label_width

    def sizeHint(self) -> QSize:
        height, _margin = BUTTON_LOOKS[self.look]
        if self.text():
            _label_width, _gap, content_width = self._content_widths()
            width = 2 * self._label_margin + content_width
        else:
            width = 30 if self._icon == "down" else height
        return QSize(width + self.left_margin + self.right_margin, height + 2 * FOCUS_RING_MARGIN)

    minimumSizeHint = sizeHint

    def paintEvent(self, event) -> None:
        painter, box = QPainter(self), self.box()
        is_gold, is_big = self.look.startswith("gold"), self.look == "gold"
        is_off, is_down, is_hovered = not self.isEnabled(), self.isDown(), self.underMouse()
        if is_off:
            state = "off"
        else:
            state = "gold" if is_gold else "normal"
            if is_gold and is_down:
                state += " down"
            elif is_hovered:
                state += " hover"
        art.draw_button(painter, box, state, is_down)

        label_width, gap, content_width = self._content_widths()
        x = box.x() + (box.width() - content_width) // 2
        # The thick lower edge lifts the label a little; a narrow button with nothing but an icon has it in the middle.
        is_icon_only = not label_width and box.width() <= box.height()
        lift = 0 if is_off or is_icon_only else 2
        double_middle = box.y() * 2 + box.height() - lift + (4 if is_down else 0)  # twice the y of the middle
        if self._icon:
            tint = "@off" if is_off else "@on-gold" if is_gold else ""
            icon = art.load_picture(f"icon_{self._icon}{tint}")
            art.draw_picture(painter, x, (double_middle - ICON_SIZE) // 2, icon)
            x += ICON_SIZE + gap
        if label_width:
            line_height = art.BIG_LINE_HEIGHT if is_big else art.LINE_HEIGHT
            art.draw_text(painter, x, (double_middle - line_height + 1) // 2, self.text(),
                          self._label_colour(is_off, is_gold, is_hovered), is_big)
        if self.has_focus_ring():
            draw_keyboard_focus(painter, self.rect())

    @staticmethod
    def _label_colour(is_off: bool, is_gold: bool, is_hovered: bool) -> str:
        if is_off:
            return art.DISABLED_TEXT
        if is_gold:
            return art.TEXT_ON_GOLD
        return art.STRONG_TEXT if is_hovered else art.TEXT

    def keyPressEvent(self, event) -> None:
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter) and not event.modifiers():
            self.click()
            return
        super().keyPressEvent(event)

    def mousePressEvent(self, event) -> None:
        if time.monotonic() >= self._ignore_clicks_until:
            super().mousePressEvent(event)

    def eventFilter(self, watched, event) -> bool:
        """A click on a button that is off shows at once why it is off."""
        if watched is self and event.type() == QEvent.Type.MouseButtonPress and self._disabled_reason:
            QToolTip.showText(event.globalPosition().toPoint() + QPoint(0, 12), self._disabled_reason, self)
        return False


class PixelTabs(FocusRingMixin, QWidget):
    """The tabs above the reading pane: 36 px high, with 2 px above for the outline.

    A tab has a key for the program and a label for the user; ``current`` is the key of the open one.
    """

    changed = Signal(str)  # the key of the tab that the user has opened

    TAB_HEIGHT, OUTLINE_WIDTH = 36, 2

    def __init__(self, parent: QWidget | None = None, label_margin: int = 14) -> None:
        super().__init__(parent)
        self._tabs: list[tuple[str, str]] = []  # key and label
        self._label_margin = label_margin
        self.current = self._hovered_tab = ""
        self.setFixedHeight(self.TAB_HEIGHT + self.OUTLINE_WIDTH)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setMouseTracking(True)

    def set_label_margin(self, margin: int) -> None:
        """Space on each side of the labels: 14, or 10 in a small window."""
        self._label_margin = margin
        self.update()

    def set_tabs(self, tabs: list[tuple[str, str]], current: str = "") -> None:
        """Show these tabs and open ``current``; else the open tab stays open, or the first one opens."""
        self._tabs = list(tabs)
        keys = [key for key, _label in tabs]
        if current in keys:
            self.current = current
        elif self.current not in keys:
            self.current = keys[0] if keys else ""
        self._update_accessible_text()
        self.updateGeometry()
        self.update()

    def _update_accessible_text(self) -> None:
        self.setAccessibleName(", ".join(label for _key, label in self._tabs))
        self.setAccessibleDescription(dict(self._tabs).get(self.current, "") + " is open")

    def _tab_areas(self) -> list[tuple[str, str, QRect]]:
        """Key, label and place of each tab."""
        x, areas = 0, []
        for key, label in self._tabs:
            width = len(label) * art.LETTER_WIDTH + 2 * self._label_margin
            areas.append((key, label, QRect(x, self.OUTLINE_WIDTH, width, self.TAB_HEIGHT)))
            x += width + 4
        return areas

    def sizeHint(self) -> QSize:
        width = 0
        if self._tabs:
            _key, _label, last_area = self._tab_areas()[-1]
            width = last_area.right() + 1 + self.OUTLINE_WIDTH
        return QSize(width, self.TAB_HEIGHT + self.OUTLINE_WIDTH)

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        for key, label, area in self._tab_areas():
            is_current = key == self.current
            if is_current:
                painter.fillRect(area.adjusted(-2, 0, 2, 0), QColor(art.OUTLINE))
                painter.fillRect(area.adjusted(0, -2, 0, 0), QColor(art.OUTLINE))
                painter.fillRect(area, QColor(art.INSET_BACKGROUND))
                painter.fillRect(area.x(), area.y(), area.width(), 2, QColor(art.GOLD))
                colour = art.GOLD
            elif key == self._hovered_tab:
                colour = art.STRONG_TEXT
            else:  # a number at the end counts places to check
                colour = art.ORANGE if label[-1:].isdigit() else art.MUTED_TEXT
            art.draw_text(painter, area.x() + self._label_margin, area.y() + 6, label, colour)
            if is_current and self.has_focus_ring():
                draw_keyboard_focus(painter, area.adjusted(2, 2, -2, -2))

    def _open_tab(self, key: str) -> None:
        if key and key != self.current:
            self.current = key
            self._update_accessible_text()
            self.update()
            self.changed.emit(key)

    def _tab_at(self, point: QPoint) -> str:
        return next((key for key, _label, area in self._tab_areas() if area.contains(point)), "")

    def mousePressEvent(self, event) -> None:
        super().mousePressEvent(event)
        self._open_tab(self._tab_at(event.position().toPoint()))
        self.update()

    def mouseMoveEvent(self, event) -> None:
        hovered_tab = self._tab_at(event.position().toPoint())
        if hovered_tab != self._hovered_tab:
            self._hovered_tab = hovered_tab
            self.setCursor(Qt.CursorShape.PointingHandCursor if hovered_tab else Qt.CursorShape.ArrowCursor)
            self.update()

    def leaveEvent(self, event) -> None:
        self._hovered_tab = ""
        self.update()

    def keyPressEvent(self, event) -> None:
        step = {Qt.Key.Key_Right: 1, Qt.Key.Key_Left: -1}.get(event.key())
        if not step or not self._tabs:
            super().keyPressEvent(event)
            return
        keys = [key for key, _label in self._tabs]
        self._set_keyboard_in_use(True)
        self._open_tab(keys[(keys.index(self.current) + step) % len(keys)])


class ProgressMeter(QWidget):
    """How far a batch is, in the place of the gold button and as large as it."""

    BOX_HEIGHT = 44
    PADDING = 12  # between the edge, the text and the bar
    MAX_BLOCKS = 19  # of the bar; fewer in a small window
    BLOCK_WIDTH = 4  # in art pixels

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._share, self._text = 0.0, ""
        self.setSizePolicy(QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Fixed)

    def set_progress(self, done: float, total: float, text: str) -> None:
        share = min(1.0, done / total) if total else 0.0
        is_other_picture = (int(share * self.MAX_BLOCKS), text) != (int(self._share * self.MAX_BLOCKS), self._text)
        if is_other_picture:
            self.update()
        self._share, self._text = share, text
        self.setAccessibleName(f"{text}, {round(share * 100)} percent")

    def _text_width(self) -> int:
        return len(self._text) * art.LETTER_WIDTH

    def sizeHint(self) -> QSize:
        width = max(316, 2 * self.PADDING + self._text_width() + self.PADDING + 164)  # 164: the longest bar
        return QSize(width + 2 * FOCUS_RING_MARGIN, self.BOX_HEIGHT + 2 * FOCUS_RING_MARGIN)

    def minimumSizeHint(self) -> QSize:
        return QSize(284 + 2 * FOCUS_RING_MARGIN, self.BOX_HEIGHT + 2 * FOCUS_RING_MARGIN)

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        margin = FOCUS_RING_MARGIN
        box = self.rect().adjusted(margin, margin, -margin, -margin)
        painter.fillRect(box.x(), box.bottom() + 1, box.width(), 4, QColor(art.INSET_EDGE))
        art.draw_button(painter, box, "inset")
        art.draw_text(painter, box.x() + self.PADDING, box.y() + 10, self._text, art.STRONG_TEXT)
        # The bar gives way to the text.
        room = box.width() - 2 * self.PADDING - self._text_width() - 2 * self.PADDING
        block_count = min(self.MAX_BLOCKS, room // (self.BLOCK_WIDTH * art.SCALE))
        if block_count > 2:
            bar_width = block_count * self.BLOCK_WIDTH + (6 if block_count == self.MAX_BLOCKS else 3)
            bar_x = box.right() + 1 - self.PADDING - bar_width * art.SCALE
            bar = art.progress_bar_picture(self._share, 1, bar_width, height=10)
            art.draw_picture(painter, bar_x, box.y() + 12, bar)
