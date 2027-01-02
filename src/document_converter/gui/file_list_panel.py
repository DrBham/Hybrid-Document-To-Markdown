"""The left panel: the list of files, the ways to fill it, and the invitation to add files while it is empty."""

from __future__ import annotations

from PySide6.QtCore import QEvent, QPoint, QRect, QSize, Qt, Signal
from PySide6.QtGui import QColor, QPainter
from PySide6.QtWidgets import QAbstractButton, QFrame, QGridLayout, QHBoxLayout, QSizePolicy, QVBoxLayout, QWidget

from . import artwork as art
from .file_intake import FILE_KINDS
from .widgets import PixelButton, FramedPanel, InsetFrame
from .file_list import FileList
from .messages import shorten_middle

ADD_FILES_HINT = "Add files (Ctrl+O)"
ADD_FOLDER_HINT = "Add every document in a folder and its subfolders (Ctrl+Shift+O)"


class ElidedLine(QWidget):
    """One line of text that loses its middle when the room gets tight. Big text never gives way."""

    def __init__(self, text: str = "", colour: str = art.MUTED_TEXT, is_big: bool = False,
                 parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._colour, self._is_big, self._text = colour, is_big, text
        self._letter_width = art.BIG_LETTER_WIDTH if is_big else art.LETTER_WIDTH
        self.setFixedHeight(art.BIG_LINE_HEIGHT if is_big else art.LINE_HEIGHT)

    def text(self) -> str:
        return self._text

    def setText(self, text: str) -> None:
        if text != self._text:
            self._text = text
            self.setAccessibleName(text)
            self.updateGeometry()
            self.update()

    def sizeHint(self) -> QSize:
        return QSize(len(self._text) * self._letter_width, self.height())

    def minimumSizeHint(self) -> QSize:
        return self.sizeHint() if self._is_big else QSize(min(self.sizeHint().width(), 120), self.height())

    def paintEvent(self, event) -> None:
        shown_text = shorten_middle(self._text, self.width() // self._letter_width)
        art.draw_text(QPainter(self), 0, 0, shown_text, self._colour, self._is_big)


class FileKindButton(QAbstractButton):
    """Picture and name of one kind of file; the picture alone in a small window."""

    HEIGHT = 36
    PICTURE_COLUMN_WIDTH = 28  # the picture stands in the middle of it

    def __init__(self, picture: str, name: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._picture, self._is_compact = picture, False
        self.setText(name)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover)

    def sizeHint(self) -> QSize:
        width = 36 if self._is_compact else 48 + art.LETTER_WIDTH * len(self.text())
        return QSize(width, self.HEIGHT)

    minimumSizeHint = sizeHint

    def set_compact(self, is_compact: bool) -> None:
        self._is_compact = is_compact
        self.updateGeometry()

    def keyPressEvent(self, event) -> None:
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            self.click()
        elif isinstance(self.parent(), PopupMenu) and event.key() != Qt.Key.Key_Space:
            event.ignore()  # the menu moves the focus with the arrow keys
        else:
            super().keyPressEvent(event)

    def paint_background(self) -> None:
        painter = QPainter(self)
        if self.underMouse() or self.hasFocus():
            painter.fillRect(self.rect(), QColor(art.HOVER_BACKGROUND))
        if self.hasFocus():
            art.draw_frame(painter, self.rect(), 2, art.STRONG_TEXT)

    def paintEvent(self, event) -> None:
        self.paint_background()
        painter = QPainter(self)
        picture = art.load_picture(self._picture)
        x = 4 + (self.PICTURE_COLUMN_WIDTH - art.SCALE * picture.width()) // 2
        art.draw_picture(painter, x, (self.HEIGHT - art.SCALE * picture.height()) // 2, picture)
        if not self._is_compact:
            art.draw_text(painter, 40, 5, self.text(), art.STRONG_TEXT if self.underMouse() else art.TEXT)


class PopupMenu(QFrame):
    """A small window with buttons to choose from; it closes on Esc and on a click beside it."""

    chosen = Signal(int)  # the index of the button

    def __init__(self, parent: QWidget, name: str) -> None:
        super().__init__(parent, Qt.WindowType.Popup | Qt.WindowType.FramelessWindowHint)
        self.setAccessibleName(name)
        self.buttons: list[QAbstractButton] = []

    def choose(self, index: int) -> None:
        self.close()
        self.chosen.emit(index)

    def _index_step(self, key: int, focused_index: int) -> int | None:
        """How many buttons further a key moves the focus; None for a key that does not move it."""
        to_the_end = 99  # more than there are buttons; keyPressEvent() stops at the last one
        return {Qt.Key.Key_Down: 1, Qt.Key.Key_Up: -1, Qt.Key.Key_Home: -focused_index,
                Qt.Key.Key_End: to_the_end}.get(key)

    def keyPressEvent(self, event) -> None:
        focused_index = next((index for index, button in enumerate(self.buttons) if button.hasFocus()), 0)
        step = self._index_step(event.key(), focused_index)
        if step is None:
            super().keyPressEvent(event)
        else:
            last_index = len(self.buttons) - 1
            self.buttons[max(0, min(last_index, focused_index + step))].setFocus()

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        painter.fillRect(self.rect(), QColor(art.SURFACE))
        art.draw_frame(painter, self.rect(), 6, art.OUTLINE)
        art.draw_frame(painter, self.rect().adjusted(2, 2, -2, -2), 2, art.BORDER)


class FileKindMenu(PopupMenu):
    """The menu beside Add files. Button 0 is for all files; the others stand in three columns, as in FILE_KINDS."""

    COLUMN_COUNT = 3
    MARGIN = 12

    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent, "Kinds of files")
        grid = QGridLayout(self)
        grid.setContentsMargins(self.MARGIN, self.MARGIN, self.MARGIN, self.MARGIN)
        grid.setHorizontalSpacing(2)
        grid.setVerticalSpacing(0)
        all_files_button = FileKindButton("icon_file@gold", "All supported files")
        kind_buttons = [FileKindButton(f"kind_{picture}", name) for picture, name, _extensions in FILE_KINDS]
        self.buttons = [all_files_button, *kind_buttons]
        grid.addWidget(all_files_button, 0, 0, 1, self.COLUMN_COUNT)
        grid.setRowMinimumHeight(1, 10)  # for the line between all files and the kinds
        for place, button in enumerate(kind_buttons):
            row, column = divmod(place, self.COLUMN_COUNT)
            grid.addWidget(button, 2 + row, column)
        for index, button in enumerate(self.buttons):
            button.clicked.connect(lambda _checked=False, chosen_index=index: self.choose(chosen_index))

    def open_below(self, button: QWidget) -> None:
        """Open below a button, but not closer than 8 px to the sides of the window."""
        self.adjustSize()
        corner = button.mapToGlobal(QPoint(button.width() - 4, button.height()))
        window = button.window()
        window_left = window.mapToGlobal(QPoint(8, 0)).x()
        window_right = window.mapToGlobal(QPoint(window.width() - 8, 0)).x()
        left = max(window_left, corner.x() - self.width() + 186)
        self.move(min(left, window_right - self.width()), corner.y())
        self.show()
        self.buttons[0].setFocus()

    def _index_step(self, key: int, focused_index: int) -> int | None:
        columns = self.COLUMN_COUNT
        steps = {
            Qt.Key.Key_Right: 1, Qt.Key.Key_Left: -1,
            Qt.Key.Key_Down: columns if focused_index else 1,
            Qt.Key.Key_Up: -columns if focused_index > columns else -focused_index,
        }
        return steps.get(key, super()._index_step(key, focused_index))

    def paintEvent(self, event) -> None:
        super().paintEvent(event)
        painter = QPainter(self)
        line_y = self.MARGIN + FileKindButton.HEIGHT + 4
        painter.fillRect(self.MARGIN, line_y, self.width() - 2 * self.MARGIN, 2, QColor(art.BORDER))


class EmptyListInvitation(QWidget):
    """What stands in the place of an empty list, and over the list while files are dragged in."""

    kind_chosen = Signal(int)  # the place in FILE_KINDS plus one, as in FileKindMenu

    BASKET_HEIGHT = 84
    PICTURE_FROM_HEIGHT = 430  # below this height there is no room for the picture of the basket

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.is_dragging = False
        self.setAccessibleName("Drop files or folders here")
        self._buttons_layout = self._create_add_buttons()
        self._kind_buttons = self._create_kind_buttons()
        self._kinds_grid = QGridLayout()
        self._kinds_grid.setVerticalSpacing(0)
        kinds_layout = QHBoxLayout()
        kinds_layout.addStretch()
        kinds_layout.addLayout(self._kinds_grid)
        kinds_layout.addStretch()
        self._layout = QVBoxLayout(self)
        self._layout.addStretch()
        self._layout.addSpacing(0)  # _fit_spacing() makes room here for what paintEvent() draws
        self._layout.addLayout(self._buttons_layout)
        self._layout.addSpacing(0)  # and here
        self._layout.addLayout(kinds_layout)
        self._layout.addStretch()
        self.set_compact(False)

    def _create_add_buttons(self) -> QHBoxLayout:
        self.files_button = PixelButton("Add files", "file", "gold normal")
        self.files_button.setToolTip(ADD_FILES_HINT)
        self.folder_button = PixelButton("Add folder", "folder")
        self.folder_button.setToolTip(ADD_FOLDER_HINT)
        layout = QHBoxLayout()
        layout.setSpacing(8)
        layout.addStretch()
        layout.addWidget(self.files_button)
        layout.addWidget(self.folder_button)
        layout.addStretch()
        return layout

    def _create_kind_buttons(self) -> list[FileKindButton]:
        buttons = []
        for number, (picture, name, extensions) in enumerate(FILE_KINDS, 1):
            button = FileKindButton(f"kind_{picture}", name)
            button.setAccessibleName(f"Add {name} files")
            button.setToolTip(f"Add {name} files only: {', '.join(extensions)}")
            button.clicked.connect(lambda _checked=False, kind_number=number: self.kind_chosen.emit(kind_number))
            buttons.append(button)
        return buttons

    def set_compact(self, is_compact: bool) -> None:
        """Pictures of the kinds without names in a small window."""
        self._is_compact = is_compact
        column_count = 9 if is_compact else 3
        for place, button in enumerate(self._kind_buttons):
            button.set_compact(is_compact)
            row, column = divmod(place, column_count)
            self._kinds_grid.addWidget(button, row, column)
        self._kinds_grid.setHorizontalSpacing(8 if is_compact else 10)
        self._fit_spacing()

    def set_dragging(self, is_dragging: bool) -> None:
        self.is_dragging = is_dragging
        for button in (self.files_button, self.folder_button, *self._kind_buttons):
            button.setVisible(not is_dragging)
        self.update()

    def _fit_spacing(self) -> None:
        self._has_picture = not self._is_compact and self.height() >= self.PICTURE_FROM_HEIGHT
        self._layout.setSpacing(0)
        self._layout.setContentsMargins(12, 12, 12, 12)
        # Above the buttons: picture and headline; below them: the line about the kinds.
        space_above = 127 if self._has_picture else 23 if self._is_compact else 29
        self._layout.itemAt(1).spacerItem().changeSize(0, space_above)
        self._layout.itemAt(3).spacerItem().changeSize(0, 41 if self._is_compact else 53)
        self._layout.invalidate()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._fit_spacing()

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        painter.fillRect(self.rect(), QColor("#2A2215" if self.is_dragging else art.INSET_BACKGROUND))
        self._draw_dashed_border(painter)
        if self.is_dragging:
            self._paint_drop_text(painter)
        else:
            self._paint_invitation(painter)

    def _draw_dashed_border(self, painter: QPainter) -> None:
        colour = QColor(art.GOLD if self.is_dragging else art.DROP_AREA_DASHES)
        dash_length, dash_distance = 8, 12
        box = self.rect().adjusted(8, 8, -8, -8)
        for x in range(box.left(), box.right() - 2, dash_distance):
            width = min(dash_length, box.right() + 1 - x)
            painter.fillRect(x, box.top(), width, 2, colour)
            painter.fillRect(x, box.bottom() - 1, width, 2, colour)
        for y in range(box.top(), box.bottom() - 2, dash_distance):
            height = min(dash_length, box.bottom() + 1 - y)
            painter.fillRect(box.left(), y, 2, height, colour)
            painter.fillRect(box.right() - 1, y, 2, height, colour)

    def _paint_drop_text(self, painter: QPainter) -> None:
        """The basket with two lines below it, together in the middle."""
        gap = 14
        content_height = self.BASKET_HEIGHT + gap + art.BIG_LINE_HEIGHT + gap + art.LINE_HEIGHT
        basket_y = (self.height() - content_height) // 2
        headline_y = basket_y + self.BASKET_HEIGHT + gap
        self._draw_basket(painter, basket_y, is_scroll_raised=True)
        self._draw_centered_text(painter, headline_y, "Let go to add them", art.STRONG_TEXT, is_big=True)
        self._draw_centered_text(painter, headline_y + art.BIG_LINE_HEIGHT + gap,
                                 "Any mix of documents, and whole folders", art.TEXT)

    def _paint_invitation(self, painter: QPainter) -> None:
        buttons_area = self._buttons_layout.geometry()
        headline_y = buttons_area.top() - (23 if self._is_compact else 29)
        if self._has_picture:
            self._draw_basket(painter, headline_y - 16 - 76, is_scroll_raised=False)
        self._draw_centered_text(painter, headline_y, "Drop files or folders here", art.STRONG_TEXT, is_big=True)
        kinds_line_y = buttons_area.bottom() - 3 + (19 if self._is_compact else 25)
        self._draw_centered_text(painter, kinds_line_y, "Or look for one kind only:", art.MUTED_TEXT)

    def _draw_centered_text(self, painter: QPainter, y: int, text: str, colour: str, is_big: bool = False) -> None:
        text_width = len(text) * (art.BIG_LETTER_WIDTH if is_big else art.LETTER_WIDTH)
        art.draw_text(painter, (self.width() - text_width) // 2, y, text, colour, is_big)

    def _draw_basket(self, painter: QPainter, y: int, is_scroll_raised: bool) -> None:
        """The basket with three scrolls; one of them stands higher while files are dragged."""
        left = self.width() // 2 - 28
        for name, offset_x, offset_y in (("scroll", 11, -2 if is_scroll_raised else 0), ("scroll", 3, 15),
                                         ("scroll", 18, 14), ("basket", 0, 24)):
            art.draw_picture(painter, left + art.SCALE * offset_x, y + art.SCALE * offset_y, art.load_picture(name))


class FileListPanel(FramedPanel):
    """The ways to add files at the top, the list, and below it the count of files and what to do with them."""

    kind_chosen = Signal(int)  # see FileKindMenu

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent, 0)
        self._top_layout = self._create_top_row()
        self._list_layout = self._create_list_area()
        self._bottom_layout = self._create_bottom_bar()
        self._panel_layout = QVBoxLayout(self)
        self._panel_layout.setSpacing(0)
        self._panel_layout.addLayout(self._top_layout)
        self._panel_layout.addLayout(self._list_layout, stretch=1)
        self._panel_layout.addWidget(self.bottom_bar)
        self.set_compact(False)
        self.set_empty(True)

    def _create_top_row(self) -> QHBoxLayout:
        self.title = ElidedLine("Quest log", art.GOLD, is_big=True)
        self.files_button = PixelButton("Add files", "file")
        self.files_button.setToolTip(ADD_FILES_HINT)
        self.files_button.join(right=True)
        self.kind_button = PixelButton("", "down")
        self.kind_button.setAccessibleName("Add one kind of file")
        self.kind_button.setToolTip("Show one kind of file only")
        self.kind_button.join(left=True)
        self.folder_button = PixelButton("Add folder", "folder")
        self.folder_button.setToolTip(ADD_FOLDER_HINT)
        self.kind_menu = FileKindMenu(self)
        self.kind_menu.chosen.connect(self.kind_chosen)
        self.kind_button.clicked.connect(lambda: self.kind_menu.open_below(self.kind_button))
        for button in (self.files_button, self.kind_button, self.folder_button):
            button.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)
        layout = QHBoxLayout()
        layout.setSpacing(0)
        layout.addWidget(self.title)
        layout.addStretch()
        layout.addWidget(self.files_button)
        layout.addWidget(self.kind_button)
        layout.addSpacing(4)
        layout.addWidget(self.folder_button)
        return layout

    def _create_list_area(self) -> QHBoxLayout:
        """The list and the invitation lie in the same frame; the invitation covers all of it, see eventFilter()."""
        self.list_frame = InsetFrame()
        self.list = FileList()
        self.list.setAccessibleName("Files to convert")
        self.invitation = EmptyListInvitation(self.list_frame)
        self.invitation.kind_chosen.connect(self.kind_chosen)
        frame_layout = QVBoxLayout(self.list_frame)
        frame_layout.setContentsMargins(0, 0, 0, 0)
        frame_layout.addWidget(self.list)
        self.list_frame.installEventFilter(self)
        layout = QHBoxLayout()
        layout.addWidget(self.list_frame)
        return layout

    def _create_bottom_bar(self) -> QHBoxLayout:
        self.count_label = ElidedLine()
        self.show_failed_button = PixelButton("Show failed", "next", "small")
        self.show_failed_button.setToolTip("Go to the next file that failed and read why")
        self.remove_button = PixelButton("Remove", "trash", "small")
        self.remove_button.setToolTip(
            "Remove the selected files from the list (Delete); the documents stay where they are")
        self.clear_button = PixelButton("Clear all", "cross", "small")
        self.clear_button.setToolTip("Empty the list; the documents stay where they are")
        self.bottom_bar = QWidget()
        layout = QHBoxLayout(self.bottom_bar)
        layout.setSpacing(4)
        layout.addWidget(self.count_label)
        layout.addSpacing(6)
        layout.addWidget(self.show_failed_button)
        layout.addStretch()
        layout.addWidget(self.remove_button)
        layout.addWidget(self.clear_button)
        return layout

    def set_compact(self, is_compact: bool) -> None:
        margin = 8 if is_compact else 14
        self._panel_layout.setContentsMargins(0, margin - 2, 0, margin - 2)
        self._top_layout.setContentsMargins(margin, 0, margin - 2, 4 if is_compact else 8)
        self._list_layout.setContentsMargins(margin, 0, margin, 0)
        self._bottom_layout.setContentsMargins(margin, 2 if is_compact else 6, margin - 2, 0)
        self.invitation.set_compact(is_compact)

    def set_empty(self, is_empty: bool) -> None:
        """Show the invitation in the place of the list, or the list with its buttons."""
        self._is_empty = is_empty
        for button in (self.files_button, self.kind_button, self.folder_button):
            button.setVisible(not is_empty)
        self._top_layout.itemAt(1).spacerItem().changeSize(0, 44)  # the top keeps its height without buttons
        self._top_layout.invalidate()
        self.bottom_bar.setVisible(not is_empty)
        self.list.setVisible(not is_empty)
        self.invitation.setVisible(is_empty)

    def set_dragging(self, is_dragging: bool) -> None:
        self.invitation.set_dragging(is_dragging)
        self.invitation.setVisible(is_dragging or self._is_empty)
        self.invitation.raise_()

    def eventFilter(self, watched, event) -> bool:
        if watched is self.list_frame and event.type() == QEvent.Type.Resize:
            self.invitation.setGeometry(QRect(QPoint(2, 2), event.size() - QSize(4, 6)))
        return False
