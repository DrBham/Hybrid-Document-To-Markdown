"""The dialog for questions, in the look of the window. The app asks only when something would be lost."""

from PySide6.QtCore import QEvent, QPoint, QRect, Qt
from PySide6.QtGui import QColor, QImage, QPainter
from PySide6.QtWidgets import QDialog, QGridLayout, QHBoxLayout, QLabel, QWidget

from . import artwork as art
from .widgets import PixelButton, FramedPanel
from .messages import with_break_points

DIALOG_WIDTH = 640
SHADOW_WIDTH = 4  # pixels that the panel draws to the right of its frame and below it


class MascotFace(QWidget):
    """The picture beside the question: the scribe of the app looks up from the desk."""

    def __init__(self) -> None:
        super().__init__()
        self.setFixedSize(92, 80)

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        for inset, colour in ((0, art.OUTLINE), (2, art.BORDER), (4, art.OUTLINE)):
            painter.fillRect(self.rect().adjusted(inset, inset, -inset, -inset), QColor(colour))
        scene = QImage(40, 34, QImage.Format.Format_ARGB32_Premultiplied)
        scene.fill(QColor("#1B1916"))
        scene_painter = QPainter(scene)
        scene_painter.drawImage(3, 10, art.load_picture("scribe"))
        scene_painter.drawImage(14, 18, art.load_picture("eyes_open"))
        scene_painter.end()
        art.draw_picture(painter, 6, 6, scene)


class QuestionDialog(QDialog):
    """Covers the window, darkens it and shows a panel with the question in the middle.

    ``answer`` is the index of the chosen answer. Enter gives ``default_answer``, Esc and Alt+F4 the last one.
    """

    def __init__(self, parent: QWidget | None, title: str, text: str, answers: tuple[str, ...],
                 default_answer: int = 0) -> None:
        super().__init__(parent, Qt.WindowType.Dialog | Qt.WindowType.FramelessWindowHint)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
        self.setModal(True)
        self.setWindowTitle(title)
        self.setAccessibleName(title)
        self.setAccessibleDescription(text)
        self.answer = len(answers) - 1

        self.panel = FramedPanel(self, 18)
        self.panel.setContentsMargins(0, 0, 0, 0)  # the style sheet of the app would drop them; the layout has its own
        grid = QGridLayout(self.panel)
        grid.setContentsMargins(24, 24, 26, 24)
        grid.setHorizontalSpacing(20)
        grid.setVerticalSpacing(0)
        grid.setColumnStretch(1, 1)
        self._add_texts(grid, title, text)
        self._add_buttons(grid, text, answers, default_answer)
        if parent is not None:
            parent.window().installEventFilter(self)
        self._cover_window()

    def _add_texts(self, grid: QGridLayout, title: str, text: str) -> None:
        self.heading_label, self.text_label = QLabel(title), QLabel(with_break_points(text))
        for label, is_heading, colour in ((self.heading_label, True, art.GOLD), (self.text_label, False, art.TEXT)):
            label.setTextFormat(Qt.TextFormat.PlainText)
            label.setWordWrap(True)
            label.setFont(art.pixel_font(is_heading))
            font = '16px "Press Start 2P"' if is_heading else '25px "VT323"'
            label.setStyleSheet(f"color: {colour}; font: {font}; background: transparent; border: 0; padding: 0;")
        self.heading_label.setContentsMargins(0, 6, 0, 2)
        self.text_label.setContentsMargins(0, 10, 0, 0)
        self.text_label.setAlignment(Qt.AlignmentFlag.AlignTop)
        self.text_label.setAccessibleName(text)
        grid.addWidget(MascotFace(), 0, 0, 2, 1, Qt.AlignmentFlag.AlignTop)
        grid.addWidget(self.heading_label, 0, 1)
        grid.addWidget(self.text_label, 1, 1)
        grid.setRowStretch(1, 1)

    def _add_buttons(self, grid: QGridLayout, text: str, answers: tuple[str, ...], default_answer: int) -> None:
        """One button for each answer, from the last to the first; the golden one for Enter stands on the right."""
        row = QHBoxLayout()
        row.setContentsMargins(0, 21, 0, 0)
        row.setSpacing(6)  # each button has a margin of 4 pixels of its own
        row.addStretch(1)
        self.buttons: dict[int, PixelButton] = {}
        other_answers = [index for index in reversed(range(len(answers))) if index != default_answer]
        order = [*other_answers, default_answer]
        for index in order:
            is_default = index == default_answer
            button = PixelButton(answers[index], look="gold answer" if is_default else "answer")
            button.setAccessibleDescription(text)  # the focus starts on a button: a screen reader says the question too
            button.setAutoDefault(is_default)
            button.setDefault(is_default)
            button.clicked.connect(lambda _checked=False, index=index: self._choose(index))
            row.addWidget(button)
            self.buttons[index] = button
        grid.addLayout(row, 2, 0, 1, 2)
        for left, right in zip(order, order[1:]):
            QWidget.setTabOrder(self.buttons[left], self.buttons[right])
        self.buttons[default_answer].setFocus(Qt.FocusReason.OtherFocusReason)

    def _choose(self, answer: int) -> None:
        self.answer = answer
        self.accept()

    def _cover_window(self) -> None:
        """Lie exactly over the window, also when Windows moves or resizes it while the question is open."""
        window = self.parentWidget().window() if self.parentWidget() else None
        if window is not None:
            self.setGeometry(QRect(window.mapToGlobal(QPoint(0, 0)), window.size()))
        else:
            self.resize(DIALOG_WIDTH + 40, 300)
        self._place_panel()

    def _place_panel(self) -> None:
        width = min(DIALOG_WIDTH, self.width() - 16) + SHADOW_WIDTH
        height = max(self.panel.heightForWidth(width), self.panel.minimumSizeHint().height())
        left = (self.width() - width + SHADOW_WIDTH) // 2
        top = max(4, (self.height() - height + SHADOW_WIDTH) // 2)
        self.panel.setGeometry(left, top, width, height)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._place_panel()

    def eventFilter(self, watched, event) -> bool:
        if event.type() in (QEvent.Type.Move, QEvent.Type.Resize):
            self._cover_window()
        return False

    def paintEvent(self, event) -> None:
        QPainter(self).fillRect(self.rect(), QColor(10, 9, 8, 189))  # black that covers 74 %


def ask_question(parent: QWidget, title: str, text: str, *answers: str, default_answer: int = 0) -> int:
    """Ask, and return the index of the chosen answer.

    The golden button and Enter give ``default_answer``, which should be the harmless one. Esc gives the last answer.
    """
    window = parent.window() if parent is not None else None
    if window is not None and window.isMinimized():  # closed from the taskbar: nobody would see the question
        window.setWindowState(window.windowState() & ~Qt.WindowState.WindowMinimized)
    question = QuestionDialog(parent, title, text, answers, default_answer)
    question.exec()
    question.deleteLater()
    return question.answer
