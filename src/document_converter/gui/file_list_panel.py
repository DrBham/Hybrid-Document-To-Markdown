"""The left panel: the list of files, the ways to fill it, and the invitation while it is empty."""

from __future__ import annotations

from PySide6.QtCore import QEvent, QPoint, QRect, QSize, Qt, Signal
from PySide6.QtGui import QColor, QPainter
from PySide6.QtWidgets import QAbstractButton, QFrame, QGridLayout, QHBoxLayout, QSizePolicy, QVBoxLayout, QWidget

from . import artwork as art
from .file_intake import FILE_KINDS
from .widgets import PixelButton, FramedPanel, InsetFrame
from .file_list import FileList
from .messages import shorten_middle


class ElidedLine(QWidget):
    """One line of text that loses its middle when the room gets tight."""

    def __init__(self, text: str = "", colour: str = art.MUTED_TEXT, big: bool = False, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._colour, self._big, self._text = colour, big, text
        self.setFixedHeight(16 if big else 25)

    def text(self) -> str:
        return self._text

    def setText(self, text: str) -> None:
        if text != self._text:
            self._text = text
            self.setAccessibleName(text)
            self.updateGeometry()
            self.update()

    def sizeHint(self) -> QSize:
        return QSize(len(self._text) * (16 if self._big else 10), self.height())

    def minimumSizeHint(self) -> QSize:
        return self.sizeHint() if self._big else QSize(min(self.sizeHint().width(), 120), self.height())

    def paintEvent(self, event) -> None:
        letters = self.width() // (16 if self._big else 10)
        art.draw_text(QPainter(self), 0, 0, shorten_middle(self._text, letters), self._colour, self._big)


class FileKindButton(QAbstractButton):
    """Picture and name of one kind of file."""

    def __init__(self, picture: str, name: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._picture, self.compact = picture, False
        self.setText(name)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover)

    def sizeHint(self) -> QSize:
        return QSize(36 if self.compact else 48 + 10 * len(self.text()), 36)

    minimumSizeHint = sizeHint

    def set_compact(self, compact: bool) -> None:
        self.compact = compact
        self.updateGeometry()

    def keyPressEvent(self, event) -> None:
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            self.click()
        elif isinstance(self.parent(), PopupMenu) and event.key() != Qt.Key.Key_Space:
            event.ignore()  # the menu knows its rows
        else:
            super().keyPressEvent(event)

    def paint_back(self) -> None:
        painter = QPainter(self)
        if self.underMouse() or self.hasFocus():
            painter.fillRect(self.rect(), QColor(art.HOVER_BACKGROUND))
        if self.hasFocus():
            art.draw_focus_ring(painter, self.rect(), 2, art.STRONG_TEXT)

    def paintEvent(self, event) -> None:
        self.paint_back()
        painter = QPainter(self)
        picture = art.load_picture(self._picture)
        art.draw_picture(painter, 4 + (28 - 2 * picture.width()) // 2, (36 - 2 * picture.height()) // 2, picture)
        if not self.compact:
            art.draw_text(painter, 40, 5, self.text(), art.STRONG_TEXT if self.underMouse() else art.TEXT)


class PopupMenu(QFrame):
    """A small window with one or more keys to choose from; it closes on Esc and on a click beside it."""

    chosen = Signal(int)

    def __init__(self, parent: QWidget, name: str) -> None:
        super().__init__(parent, Qt.WindowType.Popup | Qt.WindowType.FramelessWindowHint)
        self.setAccessibleName(name)
        self.buttons: list[QAbstractButton] = []

    def _choose(self, number: int) -> None:
        self.close()
        self.chosen.emit(number)

    def _step(self, key: int, now: int) -> int | None:
        return {Qt.Key.Key_Down: 1, Qt.Key.Key_Up: -1, Qt.Key.Key_Home: -now, Qt.Key.Key_End: 99}.get(key)

    def keyPressEvent(self, event) -> None:
        now = next((place for place, button in enumerate(self.buttons) if button.hasFocus()), 0)
        step = self._step(event.key(), now)
        if step is None:
            super().keyPressEvent(event)
        else:
            self.buttons[max(0, min(len(self.buttons) - 1, now + step))].setFocus()

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        painter.fillRect(self.rect(), QColor(art.SURFACE))
        art.draw_focus_ring(painter, self.rect(), 6, art.DARK_TEXT)
        art.draw_focus_ring(painter, self.rect().adjusted(2, 2, -2, -2), 2, art.BORDER)


class FileKindMenu(PopupMenu):
    """The menu beside Add files: 0 for all files, else the place in FILE_KINDS plus one."""

    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent, "Kinds of files")
        grid = QGridLayout(self)
        grid.setContentsMargins(12, 12, 12, 12)
        grid.setHorizontalSpacing(2)
        grid.setVerticalSpacing(0)
        self.buttons = [FileKindButton("icon_file@gold", "All supported files"),
                        *(FileKindButton(f"kind_{picture}", name) for picture, name, _extensions in FILE_KINDS)]
        grid.addWidget(self.buttons[0], 0, 0, 1, 3)
        grid.setRowMinimumHeight(1, 10)
        for place, button in enumerate(self.buttons):
            if place:
                grid.addWidget(button, 2 + (place - 1) // 3, (place - 1) % 3)
            button.clicked.connect(lambda _checked=False, number=place: self._choose(number))

    def open_below(self, key: QWidget) -> None:
        self.adjustSize()
        corner = key.mapToGlobal(QPoint(key.width() - 4, key.height()))
        window = key.window()
        left = max(window.mapToGlobal(QPoint(8, 0)).x(), corner.x() - self.width() + 186)
        self.move(min(left, window.mapToGlobal(QPoint(window.width() - 8, 0)).x() - self.width()), corner.y())
        self.show()
        self.buttons[0].setFocus()

    def _step(self, key: int, now: int) -> int | None:
        return {Qt.Key.Key_Right: 1, Qt.Key.Key_Left: -1, Qt.Key.Key_Down: 3 if now else 1,
                Qt.Key.Key_Up: -3 if now > 3 else -now}.get(key, super()._step(key, now))

    def paintEvent(self, event) -> None:
        super().paintEvent(event)
        painter = QPainter(self)
        painter.fillRect(12, 12 + 36 + 4, self.width() - 24, 2, QColor(art.BORDER))


class EmptyListInvitation(QWidget):
    """What stands in the place of an empty list, and over the list while files are dragged in."""

    kind_chosen = Signal(int)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.dragging = False
        self.setAccessibleName("Drop files or folders here")
        self.files_key = PixelButton("Add files", "file", "gold key")
        self.files_key.setToolTip("Add files (Ctrl+O)")
        self.folder_key = PixelButton("Add folder", "folder")
        self.folder_key.setToolTip("Add every document in a folder and its subfolders (Ctrl+Shift+O)")
        keys = QHBoxLayout()
        keys.setSpacing(8)
        keys.addStretch()
        keys.addWidget(self.files_key)
        keys.addWidget(self.folder_key)
        keys.addStretch()
        self._kinds = [FileKindButton(f"kind_{picture}", name) for picture, name, _extensions in FILE_KINDS]
        for number, (button, (_picture, name, extensions)) in enumerate(zip(self._kinds, FILE_KINDS), 1):
            button.setAccessibleName(f"Add {name} files")
            button.setToolTip(f"Add {name} files only: {', '.join(extensions)}")
            button.clicked.connect(lambda _checked=False, place=number: self.kind_chosen.emit(place))
        self._grid = QGridLayout()
        self._grid.setVerticalSpacing(0)
        middle = QHBoxLayout()
        middle.addStretch()
        middle.addLayout(self._grid)
        middle.addStretch()
        self._page = QVBoxLayout(self)
        self._page.addStretch()
        self._page.addSpacing(0)
        self._page.addLayout(keys)
        self._page.addSpacing(0)
        self._page.addLayout(middle)
        self._page.addStretch()
        self._keys = keys
        self.set_compact(False)

    def set_compact(self, compact: bool) -> None:
        """Pictures of the kinds without names in a small window."""
        self._compact = compact
        for place, button in enumerate(self._kinds):
            button.set_compact(compact)
            self._grid.addWidget(button, *divmod(place, 9 if compact else 3))
        self._grid.setHorizontalSpacing(8 if compact else 10)
        self._place()

    def set_dragging(self, dragging: bool) -> None:
        self.dragging = dragging
        for widget in (self.files_key, self.folder_key, *self._kinds):
            widget.setVisible(not dragging)
        self.update()

    def _place(self) -> None:
        self._art = not self._compact and self.height() >= 430
        self._page.setSpacing(0)
        self._page.setContentsMargins(12, 12, 12, 12)
        # above the keys: picture, headline; below: the line about the kinds
        self._page.itemAt(1).spacerItem().changeSize(0, 127 if self._art else 23 if self._compact else 29)
        self._page.itemAt(3).spacerItem().changeSize(0, 41 if self._compact else 53)
        self._page.invalidate()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._place()

    def paintEvent(self, event) -> None:
        painter, area = QPainter(self), self.rect()
        painter.fillRect(area, QColor("#2A2215" if self.dragging else art.INSET_BACKGROUND))
        edge = QColor(art.GOLD if self.dragging else art.DROP_AREA_DASHES)
        box = area.adjusted(8, 8, -8, -8)
        for x in range(box.left(), box.right() - 2, 12):
            width = min(8, box.right() + 1 - x)
            painter.fillRect(x, box.top(), width, 2, edge)
            painter.fillRect(x, box.bottom() - 1, width, 2, edge)
        for y in range(box.top(), box.bottom() - 2, 12):
            height = min(8, box.bottom() + 1 - y)
            painter.fillRect(box.left(), y, 2, height, edge)
            painter.fillRect(box.right() - 1, y, 2, height, edge)
        if self.dragging:
            top = (self.height() - 84 - 14 - 16 - 14 - 25) // 2
            self._basket(painter, top, True)
            self._words(painter, top + 84 + 14, "Let go to add them", art.STRONG_TEXT, True)
            self._words(painter, top + 84 + 14 + 16 + 14, "Any mix of documents, and whole folders", art.TEXT)
            return
        keys = self._keys.geometry()
        headline = keys.top() - (23 if self._compact else 29)
        if self._art:
            self._basket(painter, headline - 16 - 76, False)
        self._words(painter, headline, "Drop files or folders here", art.STRONG_TEXT, True)
        self._words(painter, keys.bottom() - 3 + (19 if self._compact else 25), "Or look for one kind only:", art.MUTED_TEXT)

    def _words(self, painter: QPainter, y: int, text: str, colour: str, big: bool = False) -> None:
        art.draw_text(painter, (self.width() - len(text) * (16 if big else 10)) // 2, y, text, colour, big)

    def _basket(self, painter: QPainter, y: int, up: bool) -> None:
        x = self.width() // 2 - 28
        for name, right, down in (("scroll", 11, 2 if up else 4), ("scroll", 3, 19), ("scroll", 18, 18), ("basket", 0, 28)):
            art.draw_picture(painter, x + 2 * right, y + 2 * (down - 4), art.load_picture(name))


class FileListPanel(FramedPanel):
    """Quest log: head with the ways to add files, the list, and its foot."""

    kind_chosen = Signal(int)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent, 0)
        self.title = ElidedLine("Quest log", art.GOLD, big=True)
        self.files_key = PixelButton("Add files", "file")
        self.files_key.setToolTip("Add files (Ctrl+O)")
        self.files_key.join(right=True)
        self.kind_key = PixelButton("", "down")
        self.kind_key.setAccessibleName("Add one kind of file")
        self.kind_key.setToolTip("Show one kind of file only")
        self.kind_key.join(left=True)
        self.folder_key = PixelButton("Add folder", "folder")
        self.folder_key.setToolTip("Add every document in a folder and its subfolders (Ctrl+Shift+O)")
        self.menu = FileKindMenu(self)
        self.menu.chosen.connect(self.kind_chosen)
        self.kind_key.clicked.connect(lambda: self.menu.open_below(self.kind_key))
        for key in (self.files_key, self.kind_key, self.folder_key):
            key.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)
        self._head = QHBoxLayout()
        self._head.setSpacing(0)
        self._head.addWidget(self.title)
        self._head.addStretch()
        self._head.addWidget(self.files_key)
        self._head.addWidget(self.kind_key)
        self._head.addSpacing(4)
        self._head.addWidget(self.folder_key)

        self.well = InsetFrame()
        self.list = FileList()
        self.list.setAccessibleName("Files to convert")
        self.invitation = EmptyListInvitation(self.well)
        self.invitation.kind_chosen.connect(self.kind_chosen)
        inside = QVBoxLayout(self.well)
        inside.setContentsMargins(0, 0, 0, 0)
        inside.addWidget(self.list)
        self.well.installEventFilter(self)
        self._middle = QHBoxLayout()
        self._middle.addWidget(self.well)

        self.count = ElidedLine()
        self.failed_key = PixelButton("Show failed", "next", "small")
        self.failed_key.setToolTip("Go to the next file that failed and read why")
        self.remove_key = PixelButton("Remove", "trash", "small")
        self.remove_key.setToolTip("Remove the selected files from the list (Delete); the documents stay where they are")
        self.clear_key = PixelButton("Clear all", "cross", "small")
        self.clear_key.setToolTip("Empty the list; the documents stay where they are")
        self.foot = QWidget()
        self._foot = QHBoxLayout(self.foot)
        self._foot.setSpacing(4)
        self._foot.addWidget(self.count)
        self._foot.addSpacing(6)
        self._foot.addWidget(self.failed_key)
        self._foot.addStretch()
        self._foot.addWidget(self.remove_key)
        self._foot.addWidget(self.clear_key)

        page = QVBoxLayout(self)
        page.setSpacing(0)
        page.addLayout(self._head)
        page.addLayout(self._middle, stretch=1)
        page.addWidget(self.foot)
        self._page = page
        self.compact = False
        self.set_compact(False)
        self.set_empty(True)

    def set_compact(self, compact: bool) -> None:
        self.compact, pad = compact, 8 if compact else 14
        self._page.setContentsMargins(0, pad - 2, 0, pad - 2)
        self._head.setContentsMargins(pad, 0, pad - 2, 4 if compact else 8)
        self._middle.setContentsMargins(pad, 0, pad, 0)
        self._foot.setContentsMargins(pad, 2 if compact else 6, pad - 2, 0)
        self.invitation.set_compact(compact)

    def set_empty(self, empty: bool) -> None:
        self._empty = empty
        for widget in (self.files_key, self.kind_key, self.folder_key):
            widget.setVisible(not empty)
        self._head.itemAt(1).spacerItem().changeSize(0, 44)  # the head keeps its height without keys
        self._head.invalidate()
        self.foot.setVisible(not empty)
        self.list.setVisible(not empty)
        self.invitation.setVisible(empty)

    def set_dragging(self, dragging: bool) -> None:
        self.invitation.set_dragging(dragging)
        self.invitation.setVisible(dragging or self._empty)
        self.invitation.raise_()

    def eventFilter(self, watched, event) -> bool:
        if watched is self.well and event.type() == QEvent.Type.Resize:
            self.invitation.setGeometry(QRect(QPoint(2, 2), event.size() - QSize(4, 6)))
        return False
