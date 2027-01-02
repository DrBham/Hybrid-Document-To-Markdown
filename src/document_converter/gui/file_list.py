"""The list of files: every row with its picture, name and status, painted from the roles of its item."""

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

# What a row tells about its file: the state, other words for it, why it failed, how many parts are done, how many there
# are, and whether it has a field for the password.
STATE_ROLE, STATUS_WORD_ROLE, REASON_ROLE, DONE_ROLE, TOTAL_ROLE, LOCKED_ROLE = (
    Qt.ItemDataRole.UserRole + 10 + number for number in range(6))

STATE_COLOURS = {
    "waiting": art.MUTED_TEXT, "writing": art.TEXT, "converted": art.GREEN, "check": art.ORANGE, "failed": art.RED,
    "not_saved": art.RED, "saved": art.TEXT,
}
STATE_WORDS = {
    "waiting": "Waiting", "writing": "reading", "converted": "Converted", "check": "To check", "failed": "Failed",
    "not_saved": "Not saved", "saved": "Saved",
}
STATE_PICTURES = {
    "waiting": "row_waiting", "converted": "row_converted", "check": "row_to_check", "failed": "row_failed",
    "not_saved": "row_failed", "saved": "row_saved",
}
ATTENTION_STATES = ("check", "failed", "not_saved")

ROW_HEIGHT, REASON_ROW_HEIGHT, PASSWORD_ROW_HEIGHT = 40, 70, 76
SECOND_LINE_TOP = 36  # of the reason or the password field, from the top of the row
STATUS_PICTURE_WIDTH = 40
NEW_ROW_FRAMES = 8  # one second
LAST_STATUS_FRAME = 3
MAX_STATUS_DELAY = 10  # frames


def file_kind_picture(name: str) -> str:
    """The name of the picture for a kind of file."""
    return "kind_" + KIND_BY_EXTENSION.get(PurePath(name).suffix.lower(), "txt")


class PasswordField(QWidget):
    """Second line of a file that needs a password. The password is handed on once and kept nowhere."""

    entered = Signal(str)
    escaped = Signal()

    def __init__(self, file_name: str, parent: QWidget) -> None:
        super().__init__(parent)
        self._message = ""
        self.field = QLineEdit(self)
        self.field.setEchoMode(QLineEdit.EchoMode.Password)
        self.field.setInputMethodHints(
            Qt.InputMethodHint.ImhSensitiveData | Qt.InputMethodHint.ImhNoPredictiveText)
        self.field.setContextMenuPolicy(Qt.ContextMenuPolicy.NoContextMenu)
        self.field.setAccessibleName(f"Password for {file_name}")
        self.field.setFont(art.pixel_font())
        self.field.ensurePolished()  # else Qt keeps the dot of its own style, which the pixel font does not have
        self.field.setStyleSheet(
            f"QLineEdit {{ background: {art.OUTLINE}; color: {art.STRONG_TEXT};"
            f" border: 2px solid {art.DISABLED_TEXT}; padding: 0 6px 2px 6px;"
            f" lineedit-password-character: 8226; selection-background-color: {art.HOVER_BACKGROUND}; }}"
            f"QLineEdit:focus {{ border-color: {art.STRONG_TEXT}; }}"
            f"QLineEdit:disabled {{ color: {art.DISABLED_TEXT}; border-color: {art.BORDER}; }}")
        self.unlock_button = PixelButton("Unlock", "", "small", self)
        self.field.returnPressed.connect(self._submit)
        self.unlock_button.clicked.connect(self._submit)
        self.set_disabled_reason("")

    def set_message(self, message: str) -> None:
        self._message = message
        self.field.setAccessibleDescription(message)
        self.update()

    def set_disabled_reason(self, reason: str) -> None:
        """Switch field and button off and say why, or on again with an empty reason."""
        self.field.setEnabled(not reason)
        self.field.setToolTip(reason or "Type the password and press Enter. It is not shown and not kept.")
        self.unlock_button.set_disabled_reason(reason)
        if not reason:
            self.unlock_button.setToolTip("Convert this file with the password")

    def _submit(self) -> None:
        password = self.field.text()
        self.field.clear()
        if password:
            self.entered.emit(password)
        else:
            self.field.setFocus()

    def keyPressEvent(self, event) -> None:
        if event.key() == Qt.Key.Key_Escape:
            self.field.clear()
            self.escaped.emit()
        elif event.key() not in (Qt.Key.Key_Return, Qt.Key.Key_Enter):  # the field has used these two
            super().keyPressEvent(event)

    def resizeEvent(self, event) -> None:
        left = len("Needs a password") * art.LETTER_WIDTH + 8
        button_width, gap = 84, 6
        field_width = min(264, self.width() - left - gap - button_width)
        self.field.setGeometry(left, 1, field_width, 32)
        self.unlock_button.setGeometry(left + field_width + gap, -2, button_width, 38)

    def paintEvent(self, event) -> None:
        art.draw_text(QPainter(self), 0, 5, self._message, art.RED)


class RowDelegate(QStyledItemDelegate):
    """Gives Qt the sizes of the rows and lets the list paint them."""

    def sizeHint(self, option, index: QModelIndex) -> QSize:
        height = ROW_HEIGHT
        if index.data(LOCKED_ROLE):
            height = PASSWORD_ROW_HEIGHT
        elif index.data(REASON_ROLE):
            height = REASON_ROW_HEIGHT
        return QSize(100, height)

    def updateEditorGeometry(self, editor: QWidget, option, index: QModelIndex) -> None:
        editor.setGeometry(self.parent().password_field_area(option.rect))

    def paint(self, painter: QPainter, option, index: QModelIndex) -> None:
        self.parent().paint_row(painter, option, index)


class FileList(FocusRingMixin, QTreeWidget):
    """One column. The text of column 0 is the name of the file; the roles say the rest."""

    status_clicked = Signal(object)
    password_given = Signal(object, str)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setColumnCount(1)
        self.setHeaderHidden(True)
        self.setRootIsDecorated(False)
        self.setIndentation(0)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setItemDelegate(RowDelegate(self))
        self.setUniformRowHeights(True)
        self.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerItem)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.setMouseTracking(True)
        self.setAccessibleName("Files")
        palette = self.palette()
        palette.setColor(QPalette.ColorRole.Base, QColor(art.INSET_BACKGROUND))
        self.setPalette(palette)
        self._is_compact = False
        # The rows that move, by the id() of their item:
        self._animated_items: dict[int, QTreeWidgetItem] = {}
        self._converting_rows: set[int] = set()
        self._status_frames: dict[int, int] = {}  # frame of the new status picture; below 0 it still waits
        self._new_row_frames: dict[int, int] = {}  # how many frames the gold edge stays
        self._frame = 0
        self._queued_count = 0  # rows that were saved since the last frame
        self._hovered_item: QTreeWidgetItem | None = None  # the mouse is over its status
        self._pressed_item: QTreeWidgetItem | None = None
        self._repaint_area = QRect()

    def set_compact(self, is_compact: bool) -> None:
        self._is_compact = is_compact
        self.viewport().update()

    # files that need a password

    def show_password_field(self, item: QTreeWidgetItem, message: str = "Needs a password") -> None:
        """Ask for the password in the second line of the row."""
        password_field = self.itemWidget(item, 0)
        if password_field is None:
            item.setData(0, LOCKED_ROLE, True)
            password_field = PasswordField(item.text(0), self.viewport())
            password_field.entered.connect(lambda password: self.password_given.emit(item, password))
            password_field.escaped.connect(self.setFocus)
            self.setItemWidget(item, 0, password_field)
        password_field.set_message(message)

    def hide_password_field(self, item: QTreeWidgetItem) -> None:
        if self.itemWidget(item, 0) is not None:
            self.removeItemWidget(item, 0)
            item.setData(0, LOCKED_ROLE, None)

    def set_password_fields_disabled(self, reason: str) -> None:
        """Switch every password field off and say why, or on again with an empty reason."""
        for password_field in self.viewport().findChildren(PasswordField):
            password_field.set_disabled_reason(reason)

    def focus_password_field(self, item: QTreeWidgetItem) -> None:
        password_field = self.itemWidget(item, 0)
        if password_field is not None:
            self.scrollToItem(item)
            password_field.field.setFocus()

    def _name_indent(self) -> int:
        return 46 if self._is_compact else 48

    def password_field_area(self, row: QRect) -> QRect:
        indent = self._name_indent()
        return QRect(row.x() + indent, row.y() + SECOND_LINE_TOP, row.width() - indent - 6, 34)

    # motion

    def animate_status(self, item: QTreeWidgetItem) -> None:
        """Show how the new status of a finished row appears. Rows that are saved together follow one another."""
        is_saved = item.data(0, STATE_ROLE) == "saved"
        delay = min(MAX_STATUS_DELAY, self._queued_count) if is_saved else 0
        self._start_animation(self._status_frames, item, -delay)
        self._queued_count += is_saved

    def mark_new(self, items) -> None:
        """A gold edge at new rows for one second."""
        for item in items:
            self._start_animation(self._new_row_frames, item, NEW_ROW_FRAMES)

    def _start_animation(self, frame_by_row: dict[int, int], item: QTreeWidgetItem, frame: int) -> None:
        if animation_clock().is_motion_reduced:
            return
        self._animated_items[id(item)] = item
        frame_by_row[id(item)] = frame
        animation_clock().run(self, self._next_frame)

    def dataChanged(self, first: QModelIndex, last: QModelIndex, roles=()) -> None:
        super().dataChanged(first, last, roles)
        if STATE_ROLE in roles or REASON_ROLE in roles:
            item = self.itemFromIndex(first)
            if item is None:
                return
            if item.data(0, STATE_ROLE) == "writing":
                self._animated_items[id(item)] = item
                self._converting_rows.add(id(item))
                animation_clock().run(self, self._next_frame)
            else:
                self._converting_rows.discard(id(item))
        if REASON_ROLE in roles or LOCKED_ROLE in roles:  # one row gets higher or lower
            if self.uniformRowHeights():
                self.setUniformRowHeights(False)
            self.scheduleDelayedItemsLayout()

    def _next_frame(self) -> bool:
        """One step of all animations; returns whether there is more to come."""
        self._frame += 1
        self._queued_count = 0
        self._forget_removed_rows()
        for row_id in list(self._new_row_frames):
            self._new_row_frames[row_id] -= 1
            if self._new_row_frames[row_id] <= 0:
                del self._new_row_frames[row_id]
                self._repaint_row(row_id, is_whole_row=True)
        for row_id in list(self._status_frames):
            self._status_frames[row_id] += 1
            if self._status_frames[row_id] == 0:
                self._repaint_row(row_id, is_whole_row=True)
            elif self._status_frames[row_id] > LAST_STATUS_FRAME:
                del self._status_frames[row_id]
            self._repaint_row(row_id)
        for row_id in self._converting_rows:
            item = self._animated_items[row_id]
            if not self._frame % 2 or not item.data(0, TOTAL_ROLE):  # without a page count the bar moves every time
                self._repaint_row(row_id)
        moving_rows = self._converting_rows | self._status_frames.keys() | self._new_row_frames.keys()
        self._animated_items = {row_id: item for row_id, item in self._animated_items.items() if row_id in moving_rows}
        return bool(moving_rows)

    def _forget_removed_rows(self) -> None:
        removed_rows = [row_id for row_id, item in self._animated_items.items()
                        if not isValid(item) or item.treeWidget() is None]
        for row_id in removed_rows:
            del self._animated_items[row_id]
            self._converting_rows.discard(row_id)
            self._status_frames.pop(row_id, None)
            self._new_row_frames.pop(row_id, None)

    def _repaint_row(self, row_id: int, is_whole_row: bool = False) -> None:
        """Repaint a row, or only its status picture with the progress bar."""
        item = self._animated_items.get(row_id)
        if item is None:
            return
        row = self.visualItemRect(item)
        if not row.isEmpty():
            picture_x, _text_x = self._status_columns(row)
            # Without a page count the blocks of the bar wander, so the bar is painted again too.
            has_wandering_bar = item.data(0, STATE_ROLE) == "writing" and not item.data(0, TOTAL_ROLE)
            width = STATUS_PICTURE_WIDTH + (92 if has_wandering_bar else 0)
            self.viewport().update(row if is_whole_row else QRect(picture_x, row.y(), width, ROW_HEIGHT))

    def clear(self) -> None:
        for moving_rows in (self._converting_rows, self._status_frames, self._new_row_frames, self._animated_items):
            moving_rows.clear()
        self._hovered_item = self._pressed_item = None
        super().clear()
        self.setUniformRowHeights(True)

    # the picture

    def paintEvent(self, event) -> None:
        self._repaint_area = event.region().boundingRect()
        super().paintEvent(event)

    def _status_columns(self, row: QRect) -> tuple[int, int]:
        """Left edges of the status picture and of the status text."""
        text_x = row.right() + 1 - (156 if self._is_compact else 182)
        return text_x - STATUS_PICTURE_WIDTH, text_x

    def paint_row(self, painter: QPainter, option, index: QModelIndex) -> None:
        row, item = option.rect, self.itemFromIndex(index)
        row_id, state = id(item), index.data(STATE_ROLE) or "waiting"
        is_selected = bool(option.state & QStyle.StateFlag.State_Selected)
        is_hovered = bool(option.state & QStyle.StateFlag.State_MouseOver)
        status_text = index.data(STATUS_WORD_ROLE) or STATE_WORDS.get(state, "")
        if self._status_frames.get(row_id, 0) < 0:  # its turn has not come: it still looks converted
            if "check" in status_text:
                state, status_text = "check", status_text.removeprefix("Saved, ")
            else:
                state, status_text = "converted", STATE_WORDS["converted"]
        status_text = self._fit_status_text(status_text)

        background = art.HOVER_BACKGROUND if is_selected else art.ROW_HOVER if is_hovered else art.INSET_BACKGROUND
        painter.fillRect(row, QColor(background))
        if is_selected or row_id in self._new_row_frames:
            painter.fillRect(row.x(), row.y(), 4, row.height(), QColor(art.GOLD))
        painter.fillRect(row.x(), row.bottom() - 1, row.width(), 2, QColor(art.ROW_LINE))
        picture_x, text_x = self._status_columns(row)
        name_x, top = row.x() + self._name_indent(), row.y()
        if self._repaint_area.x() < picture_x:  # else only the quill moves, eight times a second
            name = index.data(Qt.ItemDataRole.DisplayRole) or ""
            art.draw_picture(painter, row.x() + 12, top + 6, art.load_picture(file_kind_picture(name)))
            shown_name = shorten_middle(name, (picture_x - name_x - 4) // art.LETTER_WIDTH)
            art.draw_text(painter, name_x, top + 8, shown_name, art.STRONG_TEXT if is_selected else art.TEXT)
        art.draw_picture(painter, picture_x, top, art.load_picture(self._status_picture(row_id, state)))
        if self._repaint_area.right() >= text_x:
            self._paint_status_text(painter, index, state, status_text, text_x, top, item is self._hovered_item)
        reason = index.data(REASON_ROLE)
        if reason:
            letter_count = (row.width() - 60) // art.LETTER_WIDTH
            if len(reason) > letter_count:
                reason = reason[:letter_count - 1] + "\u2026"
            art.draw_text(painter, name_x, top + SECOND_LINE_TOP, reason, art.RED)
        if self.has_focus_ring() and self.currentIndex() == index:
            draw_keyboard_focus(painter, row)

    def _fit_status_text(self, text: str) -> str:
        """"Saved, 2 to check" is too long for the small window: "Saved, check 2"."""
        if self._is_compact and text.startswith("Saved, ") and text.endswith(" to check"):
            return "Saved, check " + text.removeprefix("Saved, ").removesuffix(" to check")
        return text

    def _status_picture(self, row_id: int, state: str) -> str:
        """The name of the picture: one of two with the moving quill, or one step of how a status appears."""
        if state == "writing":
            return f"row_converting_{1 if animation_clock().is_motion_reduced else self._frame // 2 % 2 + 1}"
        picture, frame = STATE_PICTURES.get(state, "row_waiting"), self._status_frames.get(row_id, -1)
        return f"{picture}_{frame + 1}" if frame >= 0 and state != "waiting" else picture

    def _paint_status_text(self, painter: QPainter, index: QModelIndex, state: str, text: str, x: int, top: int,
                           is_hovered: bool) -> None:
        if state == "writing":
            self._paint_progress(painter, index, x, top)
            return
        colour = STATE_COLOURS.get(state, art.TEXT)
        art.draw_text(painter, x, top + 8, text, colour)
        if is_hovered:
            painter.fillRect(x, top + 31, len(text) * art.LETTER_WIDTH, 2, QColor(colour))

    def _paint_progress(self, painter: QPainter, index: QModelIndex, x: int, top: int) -> None:
        """A bar and "3 of 4". The bar gives way to a long text like "148 of 160"."""
        done, total = index.data(DONE_ROLE) or 0, index.data(TOTAL_ROLE) or 0
        text = index.data(STATUS_WORD_ROLE) or (f"{done} of {total}" if total else "reading")
        room = self.viewport().width() - x - 14 - len(text) * art.LETTER_WIDTH
        bar_width = min(30 if self._is_compact else 42, room // art.SCALE)  # in art pixels
        if bar_width >= 11:
            frame = 0 if animation_clock().is_motion_reduced else self._frame
            art.draw_picture(painter, x, top + 12, art.progress_bar_picture(done, total, bar_width, frame))
            x += bar_width * art.SCALE + 8
        art.draw_text(painter, x, top + 8, text, art.TEXT)

    # clicks on a status, and the keyboard

    def keyPressEvent(self, event) -> None:
        item = self.currentItem()
        is_enter = event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter) and not event.modifiers()
        if is_enter and item and item.data(0, LOCKED_ROLE):
            self.focus_password_field(item)
            return
        super().keyPressEvent(event)
        self.viewport().update()

    def focusInEvent(self, event) -> None:
        super().focusInEvent(event)
        self.viewport().update()

    def _clickable_status_at(self, point: QPoint) -> QTreeWidgetItem | None:
        """The row whose status is at this point, when a click on it leads to a reason or to places to check."""
        item = self.itemAt(point)
        if item is None:
            return None
        state, status_word = item.data(0, STATE_ROLE), item.data(0, STATUS_WORD_ROLE) or ""
        if state not in ATTENTION_STATES and not (state == "saved" and "check" in status_word):
            return None
        row = self.visualItemRect(item)
        _picture_x, text_x = self._status_columns(row)
        text_width = len(self._fit_status_text(status_word or STATE_WORDS[state])) * art.LETTER_WIDTH
        return item if QRect(text_x, row.y(), text_width, ROW_HEIGHT).contains(point) else None

    def _set_hovered_item(self, item: QTreeWidgetItem | None) -> None:
        if item is not self._hovered_item:
            self._hovered_item = item
            self.viewport().setCursor(Qt.CursorShape.PointingHandCursor if item else Qt.CursorShape.ArrowCursor)
            self.viewport().update()

    def mouseMoveEvent(self, event) -> None:
        super().mouseMoveEvent(event)
        self._set_hovered_item(self._clickable_status_at(event.position().toPoint()))

    def viewportEvent(self, event) -> bool:
        if event.type() == QEvent.Type.Leave:
            self._set_hovered_item(None)
        return super().viewportEvent(event)

    def mousePressEvent(self, event) -> None:
        is_plain_click = event.button() == Qt.MouseButton.LeftButton and not event.modifiers()
        self._pressed_item = self._clickable_status_at(event.position().toPoint()) if is_plain_click else None
        super().mousePressEvent(event)

    def mouseReleaseEvent(self, event) -> None:
        super().mouseReleaseEvent(event)
        pressed_item, self._pressed_item = self._pressed_item, None
        if pressed_item is not None and pressed_item is self._clickable_status_at(event.position().toPoint()):
            self.status_clicked.emit(pressed_item)
