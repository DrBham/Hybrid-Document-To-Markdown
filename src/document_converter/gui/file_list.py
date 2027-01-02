"""The list of files: every row with its picture, name, seal and word, painted from the roles of its item."""

from __future__ import annotations

from pathlib import PurePath

from PySide6.QtCore import QEvent, QModelIndex, QPoint, QRect, QSize, Qt, Signal
from PySide6.QtGui import QColor, QPainter, QPalette
from PySide6.QtWidgets import (
    QAbstractItemView, QFrame, QLineEdit, QStyle, QStyledItemDelegate, QTreeWidget, QTreeWidgetItem, QWidget,
)

from shiboken6 import isValid

from . import artwork as art
from .file_intake import KIND_BY_EXTENSION
from .animation import animation_clock
from .widgets import FocusRingMixin, PixelButton, draw_keyboard_focus
from .messages import shorten_middle

STATE_ROLE, STATUS_WORD_ROLE, REASON_ROLE, DONE_ROLE, TOTAL_ROLE, LOCKED_ROLE = (Qt.ItemDataRole.UserRole + 10 + n for n in range(6))

STATE_COLOURS = {"waiting": art.MUTED_TEXT, "writing": art.TEXT, "converted": art.GREEN, "check": art.ORANGE, "failed": art.RED, "not_saved": art.RED, "saved": art.TEXT}
STATE_WORDS = {"waiting": "Waiting", "writing": "reading", "converted": "Converted", "check": "To check", "failed": "Failed", "not_saved": "Not saved", "saved": "Saved"}
STATE_SEALS = {"waiting": "row_waiting", "converted": "row_converted", "check": "row_to_check", "failed": "row_failed", "not_saved": "row_failed", "saved": "row_saved"}
ATTENTION_STATES = ("check", "failed", "not_saved")

def file_kind_picture(name: str) -> str:
    """The name of the picture for a kind of file."""
    return "kind_" + KIND_BY_EXTENSION.get(PurePath(name).suffix.lower(), "txt")


class PasswordField(QWidget):
    """Second line of a file that needs a password. The password is handed on once and kept nowhere."""

    entered = Signal(str)
    left = Signal()

    def __init__(self, name: str, parent: QWidget) -> None:
        super().__init__(parent)
        self._words = ""
        self.field = QLineEdit(self)
        self.field.setEchoMode(QLineEdit.EchoMode.Password)
        self.field.setInputMethodHints(Qt.InputMethodHint.ImhSensitiveData | Qt.InputMethodHint.ImhNoPredictiveText)
        self.field.setContextMenuPolicy(Qt.ContextMenuPolicy.NoContextMenu)
        self.field.setAccessibleName(f"Password for {name}")
        self.field.setFont(art.pixel_font())
        self.field.ensurePolished()  # else Qt keeps the dot of its own style, which the pixel font does not have
        self.field.setStyleSheet(
            f"QLineEdit {{ background: {art.DARK_TEXT}; color: {art.STRONG_TEXT}; border: 2px solid {art.DISABLED_TEXT}; padding: 0 6px 2px 6px;"
            f" lineedit-password-character: 8226; selection-background-color: {art.HOVER_BACKGROUND}; }}"
            f"QLineEdit:focus {{ border-color: {art.STRONG_TEXT}; }}"
            f"QLineEdit:disabled {{ color: {art.DISABLED_TEXT}; border-color: {art.BORDER}; }}")
        self.key = PixelButton("Unlock", "", "small", self)
        self.field.returnPressed.connect(self._enter)
        self.key.clicked.connect(self._enter)
        self.set_off("")

    def say(self, words: str) -> None:
        self._words = words
        self.field.setAccessibleDescription(words)
        self.update()

    def set_off(self, reason: str) -> None:
        self.field.setEnabled(not reason)
        self.field.setToolTip(reason or "Type the password and press Enter. It is not shown and not kept.")
        self.key.set_off(reason)
        if not reason:
            self.key.setToolTip("Convert this file with the password")

    def _enter(self) -> None:
        typed = self.field.text()
        self.field.clear()
        if typed:
            self.entered.emit(typed)
        else:
            self.field.setFocus()

    def keyPressEvent(self, event) -> None:
        if event.key() == Qt.Key.Key_Escape:
            self.field.clear()
            self.left.emit()
        elif event.key() not in (Qt.Key.Key_Return, Qt.Key.Key_Enter):  # the field has used it
            super().keyPressEvent(event)

    def resizeEvent(self, event) -> None:
        left = len("Needs a password") * 10 + 8
        wide = min(264, self.width() - left - 6 - 84)
        self.field.setGeometry(left, 1, wide, 32)
        self.key.setGeometry(left + wide + 6, -2, 84, 38)

    def paintEvent(self, event) -> None:
        art.draw_text(QPainter(self), 0, 5, self._words, art.RED)


class RowPainter(QStyledItemDelegate):
    def sizeHint(self, option, index: QModelIndex) -> QSize:
        return QSize(100, 76 if index.data(LOCKED_ROLE) else 70 if index.data(REASON_ROLE) else 40)

    def updateEditorGeometry(self, editor: QWidget, option, index: QModelIndex) -> None:
        editor.setGeometry(self.parent().lock_area(option.rect))

    def paint(self, painter: QPainter, option, index: QModelIndex) -> None:
        self.parent().paint_row(painter, option, index)


class FileList(FocusRingMixin, QTreeWidget):
    """One column. The text of column 0 is the name of the file; the roles say the rest."""

    word_clicked = Signal(object)
    password_given = Signal(object, str)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setColumnCount(1)
        self.setHeaderHidden(True)
        self.setRootIsDecorated(False)
        self.setIndentation(0)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setItemDelegate(RowPainter(self))
        self.setUniformRowHeights(True)
        self.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerItem)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.setMouseTracking(True)
        self.setAccessibleName("Files")
        colours = self.palette()
        colours.setColor(QPalette.ColorRole.Base, QColor(art.INSET_BACKGROUND))
        self.setPalette(colours)
        self._compact = False
        self._writing: set[int] = set()
        self._stamps: dict[int, int] = {}
        self._new: dict[int, int] = {}
        self._items: dict[int, QTreeWidgetItem] = {}
        self._over: QTreeWidgetItem | None = None
        self._pressed: QTreeWidgetItem | None = None
        self._frame = self._queue = 0
        self._dirty = QRect()

    def set_compact(self, compact: bool) -> None:
        self._compact = compact
        self.viewport().update()

    # files that need a password

    def lock(self, item: QTreeWidgetItem, words: str = "Needs a password") -> None:
        """Ask for the password in the second line of the row."""
        line = self.itemWidget(item, 0)
        if line is None:
            item.setData(0, LOCKED_ROLE, True)
            line = PasswordField(item.text(0), self.viewport())
            line.entered.connect(lambda typed: self.password_given.emit(item, typed))
            line.left.connect(self.setFocus)
            self.setItemWidget(item, 0, line)
        line.say(words)

    def unlock(self, item: QTreeWidgetItem) -> None:
        if self.itemWidget(item, 0) is not None:
            self.removeItemWidget(item, 0)
            item.setData(0, LOCKED_ROLE, None)

    def set_locks_off(self, reason: str) -> None:
        """Switch every password field off and say why, or on again with an empty reason."""
        for line in self.viewport().findChildren(PasswordField):
            line.set_off(reason)

    def to_field(self, item: QTreeWidgetItem) -> None:
        line = self.itemWidget(item, 0)
        if line is not None:
            self.scrollToItem(item)
            line.field.setFocus()

    def lock_area(self, row: QRect) -> QRect:
        left = 46 if self._compact else 48
        return QRect(row.x() + left, row.y() + 36, row.width() - left - 6, 34)

    # motion

    def stamp(self, item: QTreeWidgetItem) -> None:
        """Press the seal of a finished row. Rows that are saved together follow one another, ten at most."""
        saved = item.data(0, STATE_ROLE) == "saved"
        self._start(self._stamps, item, -min(10, self._queue) if saved else 0)
        self._queue += saved

    def mark_new(self, items) -> None:
        """A gold edge at new rows for one second."""
        for item in items:
            self._start(self._new, item, 8)

    def _start(self, moving: dict[int, int], item: QTreeWidgetItem, frame: int) -> None:
        if animation_clock().calm:
            return
        self._items[id(item)] = item
        moving[id(item)] = frame
        animation_clock().run(self, self._step)

    def dataChanged(self, first: QModelIndex, last: QModelIndex, roles=()) -> None:
        super().dataChanged(first, last, roles)
        if STATE_ROLE in roles or REASON_ROLE in roles:
            item = self.itemFromIndex(first)
            if item is None:
                return
            if item.data(0, STATE_ROLE) == "writing":
                self._items[id(item)] = item
                self._writing.add(id(item))
                animation_clock().run(self, self._step)
            else:
                self._writing.discard(id(item))
        if REASON_ROLE in roles or LOCKED_ROLE in roles:  # one row gets higher or lower
            if self.uniformRowHeights():
                self.setUniformRowHeights(False)
            self.scheduleDelayedItemsLayout()

    def _step(self) -> bool:
        self._frame += 1
        self._queue = 0
        for key in [key for key, item in self._items.items() if not isValid(item) or item.treeWidget() is None]:
            del self._items[key]  # the row is gone
            self._writing.discard(key)
            self._stamps.pop(key, None)
            self._new.pop(key, None)
        for key in list(self._new):
            self._new[key] -= 1
            if self._new[key] <= 0:
                del self._new[key]
                self._show(key, whole=True)
        for key in list(self._stamps):
            self._stamps[key] += 1
            if self._stamps[key] == 0:
                self._show(key, whole=True)
            elif self._stamps[key] > 3:
                del self._stamps[key]
            self._show(key)
        for key in self._writing:
            if not self._frame % 2 or not self._items[key].data(0, TOTAL_ROLE):
                self._show(key)
        moving = self._writing | self._stamps.keys() | self._new.keys()
        self._items = {key: item for key, item in self._items.items() if key in moving}
        return bool(moving)

    def _show(self, key: int, whole: bool = False) -> None:
        item = self._items.get(key)
        if item is None:
            return
        rect = self.visualItemRect(item)
        if not rect.isEmpty():
            seal, _word = self._columns(rect)
            wanders = item.data(0, STATE_ROLE) == "writing" and not item.data(0, TOTAL_ROLE)  # blocks of a file without a page count
            wide = 40 + (92 if wanders else 0)
            self.viewport().update(rect if whole else QRect(seal, rect.y(), wide, 40))

    def clear(self) -> None:
        for moving in (self._writing, self._stamps, self._new, self._items):
            moving.clear()
        self._over = self._pressed = None
        super().clear()
        self.setUniformRowHeights(True)

    # the picture

    def paintEvent(self, event) -> None:
        self._dirty = event.region().boundingRect()
        super().paintEvent(event)

    def _columns(self, row: QRect) -> tuple[int, int]:
        word = row.right() + 1 - (156 if self._compact else 182)
        return word - 40, word

    def paint_row(self, painter: QPainter, option, index: QModelIndex) -> None:
        row, item = option.rect, self.itemFromIndex(index)
        key, state = id(item), index.data(STATE_ROLE) or "waiting"
        selected = bool(option.state & QStyle.StateFlag.State_Selected)
        over = bool(option.state & QStyle.StateFlag.State_MouseOver)
        words = index.data(STATUS_WORD_ROLE) or STATE_WORDS.get(state, "")
        if self._stamps.get(key, 0) < 0:  # its turn has not come: it still looks converted
            state, words = ("check", words.removeprefix("Saved, ")) if "check" in words else ("converted", STATE_WORDS["converted"])
        words = self._fitted(words)
        painter.fillRect(row, QColor(art.HOVER_BACKGROUND if selected else art.ROW_HOVER if over else art.INSET_BACKGROUND))
        if selected or key in self._new:
            painter.fillRect(row.x(), row.y(), 4, row.height(), QColor(art.GOLD))
        painter.fillRect(row.x(), row.bottom() - 1, row.width(), 2, QColor(art.ROW_LINE))
        seal, word = self._columns(row)
        left, top = row.x() + (46 if self._compact else 48), row.y()
        if self._dirty.x() < seal:  # else only the quill moves, eight times a second
            name = index.data(Qt.ItemDataRole.DisplayRole) or ""
            art.draw_picture(painter, row.x() + 12, top + 6, art.load_picture(file_kind_picture(name)))
            art.draw_text(painter, left, top + 8, shorten_middle(name, (seal - left - 4) // 10), art.STRONG_TEXT if selected else art.TEXT)
        art.draw_picture(painter, seal, top, art.load_picture(self._seal(key, state)))
        if self._dirty.right() >= word:
            self._paint_word(painter, index, state, words, word, top, item is self._over)
        reason = index.data(REASON_ROLE)
        if reason:
            letters = (row.width() - 60) // 10
            art.draw_text(painter, left, top + 36, reason if len(reason) <= letters else reason[:letters - 1] + "\u2026", art.RED)
        if self.has_ring() and self.currentIndex() == index:
            draw_keyboard_focus(painter, row)

    def _fitted(self, words: str) -> str:
        """Saved, 2 to check is too long for the small window: Saved, check 2."""
        if self._compact and words.startswith("Saved, ") and words.endswith(" to check"):
            return "Saved, check " + words[7:-9]
        return words

    def _seal(self, key: int, state: str) -> str:
        if state == "writing":
            return f"row_converting_{1 if animation_clock().calm else self._frame // 2 % 2 + 1}"
        frame = self._stamps.get(key, -1)
        return STATE_SEALS.get(state, "row_waiting") + (f"_{frame + 1}" if frame >= 0 and state != "waiting" else "")

    def _paint_word(self, painter: QPainter, index: QModelIndex, state: str, words: str, x: int, top: int, over: bool) -> None:
        if state == "writing":
            done, total = index.data(DONE_ROLE) or 0, index.data(TOTAL_ROLE) or 0
            text = index.data(STATUS_WORD_ROLE) or (f"{done} of {total}" if total else "reading")
            # The bar gives way to "148 of 160".
            width = min(30 if self._compact else 42, (self.viewport().width() - x - 14 - len(text) * 10) // 2)
            if width >= 11:
                art.draw_picture(painter, x, top + 12, art.progress_bar_picture(done, total, width, 0 if animation_clock().calm else self._frame))
                x += width * 2 + 8
            art.draw_text(painter, x, top + 8, text, art.TEXT)
            return
        art.draw_text(painter, x, top + 8, words, STATE_COLOURS.get(state, art.TEXT))
        if over:
            painter.fillRect(x, top + 31, len(words) * 10, 2, QColor(STATE_COLOURS.get(state, art.TEXT)))

    # words that lead somewhere, and the keyboard

    def keyPressEvent(self, event) -> None:
        item = self.currentItem()
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter) and not event.modifiers() and item and item.data(0, LOCKED_ROLE):
            self.to_field(item)
            return
        super().keyPressEvent(event)
        self.viewport().update()

    def focusInEvent(self, event) -> None:
        super().focusInEvent(event)
        self.viewport().update()

    def _word_at(self, point: QPoint) -> QTreeWidgetItem | None:
        item = self.itemAt(point)
        if item is None or item.data(0, STATE_ROLE) not in ATTENTION_STATES and not (item.data(0, STATE_ROLE) == "saved" and "check" in (item.data(0, STATUS_WORD_ROLE) or "")):
            return None
        rect = self.visualItemRect(item)
        words = self._fitted(item.data(0, STATUS_WORD_ROLE) or STATE_WORDS[item.data(0, STATE_ROLE)])
        return item if QRect(self._columns(rect)[1], rect.y(), len(words) * 10, 40).contains(point) else None

    def _hover(self, item: QTreeWidgetItem | None) -> None:
        if item is not self._over:
            self._over = item
            self.viewport().setCursor(Qt.CursorShape.PointingHandCursor if item else Qt.CursorShape.ArrowCursor)
            self.viewport().update()

    def mouseMoveEvent(self, event) -> None:
        super().mouseMoveEvent(event)
        self._hover(self._word_at(event.position().toPoint()))

    def viewportEvent(self, event) -> bool:
        if event.type() == QEvent.Type.Leave:
            self._hover(None)
        return super().viewportEvent(event)

    def mousePressEvent(self, event) -> None:
        plain = event.button() == Qt.MouseButton.LeftButton and not event.modifiers()
        self._pressed = self._word_at(event.position().toPoint()) if plain else None
        super().mousePressEvent(event)

    def mouseReleaseEvent(self, event) -> None:
        super().mouseReleaseEvent(event)
        pressed, self._pressed = self._pressed, None
        if pressed is not None and pressed is self._word_at(event.position().toPoint()):
            self.word_clicked.emit(pressed)
