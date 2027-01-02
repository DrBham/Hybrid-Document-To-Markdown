"""Questions in the look of the window. The app asks only when something would be lost."""

from PySide6.QtCore import QEvent, QPoint, QRect, Qt
from PySide6.QtGui import QColor, QImage, QPainter
from PySide6.QtWidgets import QDialog, QGridLayout, QHBoxLayout, QLabel, QWidget

from . import artwork as art
from .widgets import PixelButton, FramedPanel
from .messages import with_break_points

DIALOG_WIDTH = 640


class MascotFace(QWidget):
    """The scribe looks up from the desk."""

    def __init__(self) -> None:
        super().__init__()
        self.setFixedSize(92, 80)

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        for inset, colour in ((0, art.DARK_TEXT), (2, art.BORDER), (4, art.DARK_TEXT)):
            painter.fillRect(self.rect().adjusted(inset, inset, -inset, -inset), QColor(colour))
        scene = QImage(40, 34, QImage.Format.Format_ARGB32_Premultiplied)
        scene.fill(QColor("#1B1916"))
        inner = QPainter(scene)
        inner.drawImage(3, 10, art.load_picture("scribe"))
        inner.drawImage(14, 18, art.load_picture("eyes_open"))
        inner.end()
        art.draw_picture(painter, 6, 6, scene)


class QuestionDialog(QDialog):
    """Covers its window, dims it and stands in the middle."""

    def __init__(self, parent: QWidget | None, title: str, text: str, answers: tuple[str, ...], enter: int = 0) -> None:
        super().__init__(parent, Qt.WindowType.Dialog | Qt.WindowType.FramelessWindowHint)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
        self.setModal(True)
        self.setWindowTitle(title)
        self.setAccessibleName(title)
        self.setAccessibleDescription(text)
        self.answer = len(answers) - 1  # Esc and Alt+F4

        self.panel = FramedPanel(self, 18)
        self.panel.setContentsMargins(0, 0, 0, 0)  # a style sheet of the app takes them away; the layout keeps its own
        grid = QGridLayout(self.panel)
        grid.setContentsMargins(24, 24, 26, 24)
        grid.setHorizontalSpacing(20)
        grid.setVerticalSpacing(0)
        grid.setColumnStretch(1, 1)
        heading, words = QLabel(title), QLabel(with_break_points(text))
        for label, big, colour in ((heading, True, art.GOLD), (words, False, art.TEXT)):
            label.setTextFormat(Qt.TextFormat.PlainText)
            label.setWordWrap(True)
            label.setFont(art.pixel_font(big))
            label.setStyleSheet(f"color: {colour}; font: {'16px \"Press Start 2P\"' if big else '25px \"VT323\"'};"
                                " background: transparent; border: 0; padding: 0;")
        heading.setContentsMargins(0, 6, 0, 2)
        words.setContentsMargins(0, 10, 0, 0)
        words.setAlignment(Qt.AlignmentFlag.AlignTop)
        words.setAccessibleName(text)
        self.heading, self.words = heading, words
        grid.addWidget(MascotFace(), 0, 0, 2, 1, Qt.AlignmentFlag.AlignTop)
        grid.addWidget(heading, 0, 1)
        grid.addWidget(words, 1, 1)
        grid.setRowStretch(1, 1)

        row = QHBoxLayout()
        row.setContentsMargins(0, 21, 0, 0)
        row.setSpacing(6)  # each key brings 4 px of its own
        row.addStretch(1)
        self.keys: dict[int, PixelButton] = {}
        order = [number for number in reversed(range(len(answers))) if number != enter] + [enter]  # gold on the right
        for number in order:
            key = PixelButton(answers[number], look="gold answer" if number == enter else "answer")
            key.setAccessibleDescription(text)  # the focus starts here: a screen reader says the question too
            key.setAutoDefault(number == enter)
            key.setDefault(number == enter)
            key.clicked.connect(lambda _=False, number=number: self._choose(number))
            row.addWidget(key)
            self.keys[number] = key
        grid.addLayout(row, 2, 0, 1, 2)
        for before, after in zip(order, order[1:]):
            QWidget.setTabOrder(self.keys[before], self.keys[after])
        self.keys[enter].setFocus(Qt.FocusReason.OtherFocusReason)
        if parent is not None:
            parent.window().installEventFilter(self)
        self._cover()

    def _choose(self, number: int) -> None:
        self.answer = number
        self.accept()

    def _cover(self) -> None:
        """Lie over the window, also when Windows moves or resizes it meanwhile."""
        window = self.parentWidget().window() if self.parentWidget() else None
        if window is not None:
            self.setGeometry(QRect(window.mapToGlobal(QPoint(0, 0)), window.size()))
        else:
            self.resize(DIALOG_WIDTH + 40, 300)
        self._place()

    def _place(self) -> None:
        width = min(DIALOG_WIDTH, self.width() - 16) + 4
        height = max(self.panel.heightForWidth(width), self.panel.minimumSizeHint().height())
        self.panel.setGeometry((self.width() - width + 4) // 2, max(4, (self.height() - height + 4) // 2), width, height)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._place()

    def eventFilter(self, watched, event) -> bool:
        if event.type() in (QEvent.Type.Move, QEvent.Type.Resize):
            self._cover()
        return False

    def paintEvent(self, event) -> None:
        QPainter(self).fillRect(self.rect(), QColor(10, 9, 8, 189))  # 74 %


def ask_question(parent: QWidget, title: str, text: str, *answers: str, enter: int = 0) -> int:
    """The number of the answer. Gold and Enter mean the one at ``enter``: name the harmless one. Esc means the last."""
    window = parent.window() if parent is not None else None
    if window is not None and window.isMinimized():  # closed from the taskbar: nobody would see the question
        window.setWindowState(window.windowState() & ~Qt.WindowState.WindowMinimized)
    question = QuestionDialog(parent, title, text, answers, enter)
    question.exec()
    question.deleteLater()
    return question.answer
