"""The bottom row: the update button, where the files go, and the button for the next step."""

from __future__ import annotations

from PySide6.QtCore import QPoint, QSize, Signal
from PySide6.QtGui import QPainter
from PySide6.QtWidgets import QHBoxLayout, QSizePolicy, QVBoxLayout, QWidget

from . import artwork as art
from .file_list_panel import FileKindButton, ElidedLine, PopupMenu
from .widgets import PixelButton, ProgressMeter

# Name and description. The index says whether the pictures lie beside the Markdown file: 0 no, 1 yes.
PICTURE_PLACES = (
    ("Inside the file", "One file to send or to keep. It gets large."),
    ("In a folder beside the file", "report.md, and report_files with image1.png"),
)
NEXT_BUTTON_WIDTH, COMPACT_NEXT_BUTTON_WIDTH = 324, 292  # at least; the progress meter is as wide


class PicturePlaceButton(FileKindButton):
    """One place for the pictures with a description; a tick stands at the chosen one."""

    def __init__(self, name: str, description: str, parent: QWidget | None = None) -> None:
        super().__init__("icon_tick@gold", name, parent)
        self._description = description
        self.setCheckable(True)
        self.setAccessibleDescription(description)

    def sizeHint(self) -> QSize:
        return QSize(480, 64)

    minimumSizeHint = sizeHint

    def paintEvent(self, event) -> None:
        self.paint_background()
        painter = QPainter(self)
        if self.isChecked():
            art.draw_picture(painter, 8, 20, art.load_picture(self._picture))
        art.draw_text(painter, 42, 6, self.text(), art.STRONG_TEXT)
        art.draw_text(painter, 42, 32, self._description, art.MUTED_TEXT)


class Footer(QWidget):
    """The gold button is always the next step; while the app works, its progress stands there."""

    pictures_beside_changed = Signal(bool)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._is_compact = self._is_beside = False
        self._create_output_buttons()
        self._create_picture_menu()
        self.second_button = PixelButton("", "", "tall")
        self.next_button = PixelButton("Convert", "pen", "gold")
        self.progress_meter = ProgressMeter()
        self._build_row()
        self.second_button.hide()
        self.progress_meter.hide()
        for button in (self.update_button, self.change_button, self.pictures_button, self.second_button,
                       self.next_button):
            button.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)
        self.set_compact(False)

    def _create_output_buttons(self) -> None:
        self.update_button = PixelButton("Update", "retry")
        self.update_button.setAccessibleName("Check for updates")
        self.update_button.setToolTip("Ask GitHub whether there is a newer version")
        self.folder_label = ElidedLine(colour=art.STRONG_TEXT)
        self.change_button = PixelButton("Change", "folder")
        self.change_button.setAccessibleName("Change the folder")
        self.change_button.setToolTip("Choose where the Markdown files are saved")
        self.change_button.join(right=True)
        self.pictures_button = PixelButton("Pictures inside", "picin")
        self.pictures_button.join(left=True)
        self.pictures_button.clicked.connect(self._open_picture_menu)

    def _create_picture_menu(self) -> None:
        self.picture_menu = PopupMenu(self, "Where pictures are saved")
        layout = QVBoxLayout(self.picture_menu)
        layout.setContentsMargins(8, 8, 8, 8)
        layout.setSpacing(0)
        for index, (name, description) in enumerate(PICTURE_PLACES):
            button = PicturePlaceButton(name, description)
            button.clicked.connect(lambda _checked=False, chosen_index=index: self.picture_menu.choose(chosen_index))
            layout.addWidget(button)
            self.picture_menu.buttons.append(button)
        self.picture_menu.chosen.connect(lambda index: self.pictures_beside_changed.emit(bool(index)))

    def _build_row(self) -> None:
        row = QHBoxLayout(self)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(0)
        row.addWidget(self.update_button)
        row.addSpacing(14)
        row.addWidget(ElidedLine("Save to"))
        row.addSpacing(10)
        row.addWidget(self.folder_label)
        row.addSpacing(6)
        row.addWidget(self.change_button)
        row.addWidget(self.pictures_button)
        row.addStretch(1)
        row.addSpacing(8)
        row.addWidget(self.second_button)
        row.addSpacing(4)
        row.addWidget(self.next_button)
        row.addWidget(self.progress_meter)

    def set_compact(self, is_compact: bool) -> None:
        """In a small window the buttons show only their icons."""
        self._is_compact = is_compact
        self.update_button.show_as("" if is_compact else "Update", "retry")
        self.change_button.show_as("" if is_compact else "Change", "folder")
        self.change_button.setMinimumWidth(55 if is_compact else 0)
        self.next_button.set_label_margin(12 if is_compact else 20)
        self.progress_meter.setMinimumWidth(self._next_button_width())
        self._fit_next_button()
        self.set_pictures_beside(self._is_beside)

    def _next_button_width(self) -> int:
        return COMPACT_NEXT_BUTTON_WIDTH if self._is_compact else NEXT_BUTTON_WIDTH

    def _fit_next_button(self) -> None:
        """The gold button grows with "Convert 2,000 files"; the name of the folder gives way to it."""
        self.next_button.setMinimumWidth(max(self._next_button_width(), self.next_button.sizeHint().width()))

    def set_pictures_beside(self, is_beside: bool) -> None:
        """Pictures go into a folder beside the Markdown file, or stay inside it."""
        self._is_beside = is_beside
        label = "Pictures beside" if is_beside else "Pictures inside"
        self.pictures_button.show_as("" if self._is_compact else label, "picby" if is_beside else "picin")
        place_name, _description = PICTURE_PLACES[is_beside]
        self.pictures_button.setAccessibleName(f"Pictures: {place_name.lower()}")
        self.pictures_button.setToolTip(
            f"Pictures are saved {'in a folder beside' if is_beside else 'inside'} the Markdown file. "
            "Press to change that.")
        self._tick_chosen_place()

    def _tick_chosen_place(self) -> None:
        for index, button in enumerate(self.picture_menu.buttons):
            button.setChecked(index == self._is_beside)

    def _open_picture_menu(self) -> None:
        """Open the menu above the button."""
        self.picture_menu.adjustSize()
        self._tick_chosen_place()
        corner = self.change_button.mapToGlobal(QPoint(4, 0))
        self.picture_menu.move(corner.x(), corner.y() - self.picture_menu.height() - 2)
        self.picture_menu.show()
        self.picture_menu.buttons[self._is_beside].setFocus()

    def show_next_step(self, text: str, icon: str, hint: str, disabled_reason: str = "") -> None:
        """What the gold button does; it takes the place of the progress again."""
        self.progress_meter.hide()
        self.next_button.show()
        self.next_button.show_as(text, icon)
        self._fit_next_button()
        self.next_button.setToolTip(hint)
        self.next_button.set_disabled_reason(disabled_reason)

    def show_second_button(self, text: str = "", icon: str = "", hint: str = "", disabled_reason: str = "") -> None:
        """Another action beside the next step; without a text the button hides."""
        self.second_button.setVisible(bool(text))
        if text:
            self.second_button.show_as(text, icon)
            self.second_button.setToolTip(hint)
            self.second_button.set_disabled_reason(disabled_reason)

    def show_progress(self, done: float, total: float, text: str) -> None:
        """Progress in the place of the gold button."""
        self.progress_meter.set_progress(done, total, text)
        self.next_button.hide()
        self.progress_meter.show()
