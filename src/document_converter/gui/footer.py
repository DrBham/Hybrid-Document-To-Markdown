"""The bottom row: calm, where the files go, and the next step."""

from __future__ import annotations

from PySide6.QtCore import QPoint, QSize, Signal
from PySide6.QtGui import QPainter
from PySide6.QtWidgets import QHBoxLayout, QSizePolicy, QVBoxLayout, QWidget

from . import artwork as art
from .file_list_panel import FileKindButton, ElidedLine, PopupMenu
from .widgets import PixelButton, ProgressMeter

PICTURE_PLACES = (("Inside the file", "One file to send or to keep. It gets large."),
          ("In a folder beside the file", "report.md, and report_files with image1.png"))


class PicturePlaceButton(FileKindButton):
    """One place for the pictures, with a word about it; a tick stands at the present one."""

    def __init__(self, name: str, about: str, parent: QWidget | None = None) -> None:
        super().__init__("icon_tick@gold", name, parent)
        self._about = about
        self.setCheckable(True)
        self.setAccessibleDescription(about)

    def sizeHint(self) -> QSize:
        return QSize(480, 64)

    minimumSizeHint = sizeHint

    def paintEvent(self, event) -> None:
        self.paint_back()
        painter = QPainter(self)
        if self.isChecked():
            art.draw_picture(painter, 8, 20, art.load_picture(self._picture))
        art.draw_text(painter, 42, 6, self.text(), art.STRONG_TEXT)
        art.draw_text(painter, 42, 32, self._about, art.MUTED_TEXT)


class Footer(QWidget):
    """The gold key is always the next step; while the app works, its progress stands there."""

    beside_changed = Signal(bool)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.update_key = PixelButton("Update", "retry")
        self.update_key.setAccessibleName("Check for updates")
        self.update_key.setToolTip("Ask GitHub whether there is a newer version")
        self.path = ElidedLine(colour=art.STRONG_TEXT)
        self.change = PixelButton("Change", "folder")
        self.change.setAccessibleName("Change the folder")
        self.change.setToolTip("Choose where the Markdown files are saved")
        self.change.join(right=True)
        self.pictures = PixelButton("Pictures inside", "picin")
        self.pictures.join(left=True)
        self.pictures.clicked.connect(self._open_places)
        self.places = PopupMenu(self, "Where pictures are saved")
        column = QVBoxLayout(self.places)
        column.setContentsMargins(8, 8, 8, 8)
        column.setSpacing(0)
        for number, place in enumerate(PICTURE_PLACES):
            button = PicturePlaceButton(*place)
            button.clicked.connect(lambda _checked=False, chosen=number: self.places._choose(chosen))
            column.addWidget(button)
            self.places.buttons.append(button)
        self.places.chosen.connect(lambda chosen: self.beside_changed.emit(bool(chosen)))
        self.second = PixelButton("", "", "tall")
        self.next = PixelButton("Convert", "pen", "gold")
        self.meter = ProgressMeter()
        self._row = QHBoxLayout(self)
        self._row.setContentsMargins(0, 0, 0, 0)
        self._row.setSpacing(0)
        self._row.addWidget(self.update_key)
        self._row.addSpacing(14)
        self._row.addWidget(ElidedLine("Save to"))
        self._row.addSpacing(10)
        self._row.addWidget(self.path)
        self._row.addSpacing(6)
        self._row.addWidget(self.change)
        self._row.addWidget(self.pictures)
        self._row.addStretch(1)
        self._row.addSpacing(8)
        self._row.addWidget(self.second)
        self._row.addSpacing(4)
        self._row.addWidget(self.next)
        self._row.addWidget(self.meter)
        self.second.hide()
        self.meter.hide()
        for key in (self.update_key, self.change, self.pictures, self.second, self.next):
            key.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)
        self._compact = self._beside = False
        self.set_compact(False)

    def set_compact(self, compact: bool) -> None:
        self._compact = compact
        self.update_key.show_as("" if compact else "Update", "retry")
        self.change.show_as("" if compact else "Change", "folder")
        self.change.setMinimumWidth(55 if compact else 0)
        self.next.set_room(12 if compact else 20)
        self.meter.setMinimumWidth(292 if compact else 324)
        self._widen()
        self.set_beside(self._beside)

    def _widen(self) -> None:
        """The gold key grows with "Convert 2,000 files"; the path gives way to it."""
        self.next.setMinimumWidth(max(292 if self._compact else 324, self.next.sizeHint().width()))

    def set_beside(self, beside: bool) -> None:
        """Pictures go into a folder beside the Markdown file, or stay inside it."""
        self._beside = beside
        self.pictures.show_as("" if self._compact else "Pictures beside" if beside else "Pictures inside",
                              "picby" if beside else "picin")
        self.pictures.setAccessibleName(f"Pictures: {PICTURE_PLACES[beside][0].lower()}")
        self.pictures.setToolTip(f"Pictures are saved {'in a folder beside' if beside else 'inside'} the Markdown file. "
                                 "Press to change that.")
        for number, button in enumerate(self.places.buttons):
            button.setChecked(number == beside)

    def _open_places(self) -> None:
        self.places.adjustSize()
        for number, button in enumerate(self.places.buttons):
            button.setChecked(number == self._beside)
        corner = self.change.mapToGlobal(QPoint(4, 0))
        self.places.move(corner.x(), corner.y() - self.places.height() - 2)
        self.places.show()
        self.places.buttons[self._beside].setFocus()

    def show_step(self, text: str, icon: str, hint: str, off: str = "") -> None:
        self.meter.hide()
        self.next.show()
        self.next.show_as(text, icon)
        self._widen()
        self.next.setToolTip(hint)
        self.next.set_off(off)

    def show_second(self, text: str = "", icon: str = "", hint: str = "", off: str = "") -> None:
        self.second.setVisible(bool(text))
        if text:
            self.second.show_as(text, icon)
            self.second.setToolTip(hint)
            self.second.set_off(off)

    def show_progress(self, done: float, total: float, text: str) -> None:
        self.meter.set(done, total, text)
        self.next.hide()
        self.meter.show()
