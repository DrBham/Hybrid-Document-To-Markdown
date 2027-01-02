"""The panel on the right: the Markdown of one file, what to check in it, and why it failed."""

from __future__ import annotations

import re
from collections.abc import Callable, Iterable, Mapping
from pathlib import Path

from PySide6.QtCore import QEvent, QMargins, QSize, Qt, QTimer, Signal
from PySide6.QtGui import (
    QColor, QImage, QPainter, QPen, QSyntaxHighlighter, QTextBlockFormat, QTextCharFormat, QTextCursor, QTextOption,
)
from PySide6.QtWidgets import (
    QApplication, QFrame, QHBoxLayout, QLabel, QPlainTextEdit, QScrollArea, QSizePolicy, QStackedWidget,
    QTextEdit, QVBoxLayout, QWidget,
)

from ..core.models import FileConversionOutcome
from . import artwork as art
from .widgets import FOCUS_RING_MARGIN, PixelButton, FramedPanel, PixelTabs, InsetFrame
from .file_list import file_kind_picture
from .messages import (
    with_break_points, count_text, explain_failure, shorten_middle, one_line, places_to_check_text, progress_text,
    can_take_password, tooltip_html,
)

MAX_SHOWN_CHARACTERS, MAX_SHOWN_LINES = 200_000, 5_000  # more would freeze the window of an old computer
MAX_SHOWN_NOTES = 200
DETAILS_NAME_WIDTH = 112
CODE_COLOUR = "#86AAB8"
COPIED_MILLISECONDS = 1500  # how long a button says that the text was copied
# Styles of these widgets themselves are stronger than the stylesheet of the app.
LABEL_STYLE = 'font: 25px "VT323"; background: transparent; border: 0; padding: 0; margin: 0;'
TEXT_PANE_STYLE = (
    f'QAbstractScrollArea {{ font: 25px "VT323"; background: {art.INSET_BACKGROUND}; color: {art.TEXT}; border: 0;'
    f" padding: 0; selection-background-color: #4D4840; selection-color: {art.STRONG_TEXT}; }}")
SHORTENED_NOTE = "This is the beginning. Copy and Save take everything."
NO_TEXT_MESSAGE = "The file was converted, but it holds no text."
BUSY_HINT = "Not while files convert. Press Cancel, or wait until they are done."
# Why a converted file has no text here:
OUT_OF_MEMORY = "memory"
RESULT_GONE = "The result is gone from the temporary folder. Convert this file again."
EXAMPLE_MARKDOWN = """# Meeting notes

- The budget is approved
- Next meeting: **9 April**

| Item  |   Cost |
|-------|-------:|
| Roof  | 31,400 |
| Books | 43,000 |"""

# Pictures stay whole in Copy and Save; on the screen one of them is a line of tens of thousands of letters.
_DATA_URI_START = r"data:[\w.+-]+/[\w.+-]+;base64,"
_LONG_DATA_URI_PATTERN = re.compile(rf"({_DATA_URI_START})([A-Za-z0-9+/=]{{120,}})")
_ENDLESS_WORD_PATTERN = re.compile(r"([^\s\u0e00-\u18ff\u2e80-\uffff]{500})([^\s\u0e00-\u18ff\u2e80-\uffff]{300,})")
# Thai and its neighbours write no spaces, and Qt looks for words in them.
_UNSPACED_SCRIPT_PATTERN = re.compile(r"([\u0e00-\u18ff]{3000})([\u0e00-\u18ff]{300,})")
# "[hybrid-media-1]: data:image/png;base64,...", the line that holds a picture
_PICTURE_DEFINITION_PATTERN = re.compile(
    rf"^\[([^\]\n]+)\]:[ \t]*<?{_DATA_URI_START}[A-Za-z0-9+/=]*>?[ \t]*\n?", re.M)
# The end of a picture in the text: "][hybrid-media-1]" or "](data:image/png;base64,...)"
_PICTURE_END_PATTERN = re.compile(
    rf"\]\[([^\]\n]{{1,200}})\]|\]\(<?{_DATA_URI_START}[A-Za-z0-9+/=]*>?[^)\n]{{0,2000}}\)")
# The section at the end that holds the pictures, when nothing is left in it
_EMPTY_PICTURE_SECTION_PATTERN = re.compile(
    r"\n---\n\n# Embedded document images\n+(?:<!-- Source media: [^\n]*-->\n+)*\Z")
_IMG_TAG_PATTERN = re.compile(r"<img\b[^<>]*>", re.I)
_ALT_TEXT_PATTERN = re.compile(r'\balt="([^"]*)"', re.I)


def shorten_embedded_pictures(markdown: str) -> tuple[str, int]:
    """The Markdown with only the beginning of each embedded picture, and the number of these pictures."""
    def shorten(match: re.Match) -> str:
        return f"{match[1]}{match[2][:16]}… ({len(match[2]) * 3 / 4 / 1024:,.1f} KB, saved in full)"

    return _LONG_DATA_URI_PATTERN.subn(shorten, markdown)


def shorten_for_screen(text: str) -> str:
    """The beginning of a long text with a note, and the beginning of each endless word."""
    shown_text = text[:MAX_SHOWN_CHARACTERS]
    if shown_text.count("\n") > MAX_SHOWN_LINES:
        shown_text = "\n".join(shown_text.split("\n", MAX_SHOWN_LINES)[:MAX_SHOWN_LINES])
    is_cut = len(shown_text) < len(text)
    # Qt needs seconds to wrap a word of 200,000 letters. Scripts without spaces wrap anywhere and stay.
    for long_word_pattern in (_ENDLESS_WORD_PATTERN, _UNSPACED_SCRIPT_PATTERN):
        shown_text = long_word_pattern.sub(
            lambda match: f"{match[1]}… ({len(match[2]):,} more letters, saved in full)", shown_text)
    if is_cut:
        shown_text = f"{shown_text}\n\n{SHORTENED_NOTE}"
    return shown_text.rstrip("\n")


def _picture_name_text(name: str, next_character: str) -> str:
    """ "[Picture: name]" in the place of a picture, and never the start of a link with the text behind it."""
    end = "\\]" if next_character in ("(", "[", ":") else "]"
    return f"[Picture: {name}{end}" if name.strip() else f"[Picture{end}"


def _replace_img_tag(match: re.Match) -> str:
    tag = match[0]
    if 'src="data:' not in tag:
        return tag
    alt_text = _ALT_TEXT_PATTERN.search(tag)
    name = re.sub(r"([\\\[\]])", r"\\\1", alt_text[1]) if alt_text else ""
    return _picture_name_text(name, match.string[match.end():match.end() + 1])


def replace_pictures_with_names(markdown: str) -> str:
    """The text alone, for a chat or a note: every embedded picture becomes [Picture: its name]."""
    text, embedded_ids = markdown, set(_PICTURE_DEFINITION_PATTERN.findall(markdown))
    if embedded_ids:
        text = _PICTURE_DEFINITION_PATTERN.sub("", markdown).rstrip("\n") + "\n"
        text = _EMPTY_PICTURE_SECTION_PATTERN.sub("", text)

    parts, copied_end = [], 0
    for picture_end in _PICTURE_END_PATTERN.finditer(text):  # from its end back to its start: quick on any text
        name_end, picture_id = picture_end.start(), picture_end[1]
        start = text.rfind("![", max(copied_end, name_end - 5000), name_end + 1)
        is_embedded = picture_id is None or picture_id in embedded_ids
        if start >= 0 and is_embedded and "\n" not in text[start:name_end]:
            next_character = text[picture_end.end():picture_end.end() + 1]
            parts += [text[copied_end:start], _picture_name_text(text[start + 2:name_end], next_character)]
            copied_end = picture_end.end()
    text = "".join(parts) + text[copied_end:]
    return _IMG_TAG_PATTERN.sub(_replace_img_tag, text)


class MarkdownHighlighter(QSyntaxHighlighter):
    """Gold headings and list marks; tables, code and pictures in their own colours."""

    MAX_LINE_LENGTH = 4000  # a longer line is data
    IN_CODE_BLOCK = 1  # state of a line that Qt hands on to the next one
    # A heading; a line of a table, a comment or a rule; a quote; the mark of a list
    _LINE_START_PATTERN = re.compile(
        r"(#{1,6}\s)|(\|[\s:|-]+\|\s*$|<!--|-{3,}\s*$)|(>)|(\s*(?:[-*+]|\d+[.)]))\s")
    # A picture; bold text; code or a formula
    _INLINE_PATTERN = re.compile(
        r"(!\[[^\[\]]*\](?:\([^()]*\)|\[[^\[\]]*\]))|(\*\*[^*]+\*\*)"
        r"|(`[^`]+`|\$\$[^$]+\$\$|\$(?=\S)[^$]+(?<=\S)\$(?!\d))")

    def __init__(self, document) -> None:
        super().__init__(document)
        self._formats = {}
        for name, colour in (("gold", art.GOLD), ("dim", art.DISABLED_TEXT), ("quote", art.MUTED_TEXT),
                             ("strong", art.STRONG_TEXT), ("picture", art.GREEN), ("code", CODE_COLOUR)):
            self._formats[name] = QTextCharFormat()
            self._formats[name].setForeground(QColor(colour))

    def highlightBlock(self, text: str) -> None:
        formats = self._formats
        was_in_code = self.previousBlockState() == self.IN_CODE_BLOCK
        is_fence = text.lstrip().startswith("```")
        self.setCurrentBlockState(self.IN_CODE_BLOCK if was_in_code != is_fence else 0)
        if is_fence or len(text) > self.MAX_LINE_LENGTH or text.startswith("[hybrid-media-"):
            self.setFormat(0, len(text), formats["dim"])
            return
        if was_in_code:
            self.setFormat(0, len(text), formats["code"])
            return
        inline_start = 0
        if line_start := self._LINE_START_PATTERN.match(text):
            heading, divider, _quote, list_mark = line_start.groups()
            if not list_mark:
                self.setFormat(0, len(text), formats["gold" if heading else "dim" if divider else "quote"])
                return
            inline_start = line_start.end(4)
            self.setFormat(0, inline_start, formats["gold"])
        for match in self._INLINE_PATTERN.finditer(text, inline_start):
            picture, bold_text, _code = match.groups()
            format_name = "picture" if picture else "strong" if bold_text else "code"
            self.setFormat(match.start(), match.end() - match.start(), formats[format_name])


class TextView(QPlainTextEdit):
    """Text to read, select and copy, in whole lines. Margins: left, top, right and bottom."""

    def __init__(self, name: str, margins: tuple[int, int, int, int] = (10, 8, 4, 8)) -> None:
        super().__init__()
        self.setReadOnly(True)
        self.setAccessibleName(name)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setFont(art.pixel_font())
        self.setStyleSheet(TEXT_PANE_STYLE)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)  # every line wraps
        self.document().setDocumentMargin(0)
        self._margins = margins
        self.setViewportMargins(*margins)
        self.setWordWrapMode(QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere)  # only on the screen
        self.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse | Qt.TextInteractionFlag.TextSelectableByKeyboard)
        self.setTabChangesFocus(True)

    def minimumSizeHint(self) -> QSize:
        return QSize(60, 40)

    def set_margins(self, *margins: int) -> None:
        self._margins = margins
        self._fit_whole_lines()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._fit_whole_lines()

    def _fit_whole_lines(self) -> None:
        """Make the lower margin larger, so that no line is cut in half."""
        left, top, right, bottom = self._margins
        rest = max(0, self.height() - top - bottom) % art.LINE_HEIGHT
        margins = QMargins(left, top, right, bottom + rest)
        if self.viewportMargins() != margins:
            self.setViewportMargins(margins)


class DetailsView(QTextEdit):
    """Names on the left, values on the right; both can be copied."""

    def __init__(self) -> None:
        super().__init__()
        self.setReadOnly(True)
        self.setAccessibleName("Details of this file")
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setFont(art.pixel_font())
        self.setStyleSheet(TEXT_PANE_STYLE)
        self.document().setDocumentMargin(0)
        self.setTabStopDistance(DETAILS_NAME_WIDTH)
        self.setWordWrapMode(QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere)
        self.setTabChangesFocus(True)
        self._margin = 10
        self._rows: list[tuple[str, str]] = []

    def set_margin(self, margin: int) -> None:
        self._margin = margin
        self._fit_whole_lines()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._fit_whole_lines()

    def _fit_whole_lines(self) -> None:
        top = self._margin - 2
        rest = max(0, self.height() - top) % art.LINE_HEIGHT
        margins = QMargins(self._margin, top, 4, rest)
        if self.viewportMargins() != margins:
            self.setViewportMargins(margins)

    def show_rows(self, rows: list[tuple[str, str]]) -> None:
        """Show pairs of name and value."""
        if rows == self._rows:
            return
        self._rows = rows
        self.clear()
        row_format, text_format, cursor = QTextBlockFormat(), QTextCharFormat(), self.textCursor()
        row_format.setLeftMargin(DETAILS_NAME_WIDTH)
        row_format.setTextIndent(-DETAILS_NAME_WIDTH)
        for index, (name, value) in enumerate(rows):
            if index:
                cursor.insertBlock()
            cursor.setBlockFormat(row_format)
            text_format.setForeground(QColor(art.MUTED_TEXT))
            cursor.insertText(f"{name}\t", text_format)
            text_format.setForeground(QColor(art.TEXT))
            cursor.insertText(one_line(value), text_format)
        self.moveCursor(QTextCursor.MoveOperation.Start)


class PictureWidget(QWidget):
    """One or more images, each with its x and y in art pixels; ``top_margin`` is in pixels of the window."""

    def __init__(self, *placed_images: tuple[QImage, int, int], top_margin: int = 0) -> None:
        super().__init__()
        self._placed_images, self._top_margin = placed_images, top_margin
        width = max(x + image.width() for image, x, _y in placed_images)
        height = max(y + image.height() for image, _x, y in placed_images)
        self.setFixedSize(art.SCALE * width, art.SCALE * height + top_margin)

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        for image, x, y in self._placed_images:
            art.draw_picture(painter, art.SCALE * x, art.SCALE * y + self._top_margin, image)


def create_paragraph(text: str, colour: str = art.TEXT) -> QLabel:
    """A paragraph that wraps. A document's text is never read as HTML."""
    label = QLabel(with_break_points(text))
    label.setTextFormat(Qt.TextFormat.PlainText)
    label.setWordWrap(True)
    label.setFont(art.pixel_font())
    label.setStyleSheet(f"color: {colour}; {LABEL_STYLE}")
    label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
    label.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop)
    label.setAccessibleName(text)
    label.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
    return label


class MessagePage(QScrollArea):
    """Everything in the reading pane that is not plain text: a column of paragraphs, pictures and buttons."""

    margin = 10  # around the page; 8 in a small window

    def __init__(self) -> None:
        super().__init__()
        self.setWidgetResizable(True)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setStyleSheet(f"QScrollArea, QWidget#page {{ background: {art.INSET_BACKGROUND}; border: 0; }}")
        self.clear()

    def clear(self) -> None:
        """Start an empty page."""
        content = QWidget(objectName="page")
        self.column = QVBoxLayout(content)
        self.column.setContentsMargins(self.margin, self.margin - 2, self.margin, self.margin - 2)
        self.column.setSpacing(0)
        self._texts: list[str] = []
        old_content = self.takeWidget()
        if old_content is not None:  # setWidget() would delete it while one of its buttons is still pressed
            old_content.hide()
            old_content.deleteLater()
        self.setWidget(content)

    def _add_accessible_texts(self, *texts: str) -> None:
        """A screen reader reads all texts of the page as the name of it."""
        self._texts += texts
        self.setAccessibleName(" ".join(self._texts))

    def add_paragraph(self, text: str, colour: str = art.TEXT, space_above: int = 0,
                      marker: str | QWidget = "") -> None:
        """A paragraph, with a number or a picture before it if there is one."""
        paragraph = create_paragraph(text, colour)
        if space_above:
            self.column.addSpacing(space_above)
        if marker:
            row = QHBoxLayout()
            row.setSpacing(10)
            marker_widget = marker
            if isinstance(marker, str):
                marker_widget = create_paragraph(marker, art.GOLD)
                marker_widget.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Preferred)
                marker_widget.setFixedWidth(art.LETTER_WIDTH * len(marker))
            row.addWidget(marker_widget, 0, Qt.AlignmentFlag.AlignTop)
            row.addWidget(paragraph, 1)
            self.column.addLayout(row)
        else:
            self.column.addWidget(paragraph)
        self._add_accessible_texts(text)

    def add_picture_with_text(self, picture: PictureWidget, *paragraphs: tuple[str, str]) -> None:
        """A picture with a few paragraphs beside it, each a text and its colour."""
        row, text_column = QHBoxLayout(), QVBoxLayout()
        row.setSpacing(18)
        text_column.setSpacing(0)
        text_column.addStretch(1)
        for text, colour in paragraphs:
            text_column.addWidget(create_paragraph(text, colour))
        text_column.addStretch(1)
        row.addWidget(picture, 0, Qt.AlignmentFlag.AlignVCenter)
        row.addLayout(text_column, 1)
        self.column.addLayout(row)
        self._add_accessible_texts(*(text for text, _colour in paragraphs))

    def add_buttons(self, *buttons: PixelButton) -> None:
        self.column.addSpacing(10)
        row = QHBoxLayout()
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(8)
        for button in buttons:
            row.addWidget(button)
        row.addStretch(1)
        self.column.addLayout(row)


class ReadingPane(InsetFrame):
    """The frame around text, messages and details. It is light while the keyboard scrolls the page in it."""

    has_keyboard_focus = False

    def watch_focus(self, page: QWidget) -> None:
        page.installEventFilter(self)

    def eventFilter(self, watched, event) -> bool:
        if event.type() in (QEvent.Type.FocusIn, QEvent.Type.FocusOut):
            is_by_keyboard = event.reason() in (Qt.FocusReason.TabFocusReason, Qt.FocusReason.BacktabFocusReason)
            self.has_keyboard_focus = event.type() == QEvent.Type.FocusIn and is_by_keyboard
            self.update()
        return False

    def paintEvent(self, event) -> None:
        super().paintEvent(event)
        if self.has_keyboard_focus:
            painter = QPainter(self)
            painter.setPen(QPen(QColor(art.STRONG_TEXT), 2))
            painter.drawRect(self.rect().adjusted(1, 1, -1, -3))


class TitleLine(QWidget):
    """The picture of the kind and the file name in one line, or a title."""

    NAME_X = 36  # right of the picture

    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent)
        self._file_name, self._title, self._kind_picture = "", "", None

    def show_file(self, path: Path) -> None:
        self._file_name, self._title = path.name, ""
        self._kind_picture = art.load_picture(file_kind_picture(path.name))
        self.setToolTip(tooltip_html(one_line(str(path))))
        self.setAccessibleName(f"File: {one_line(path.name)}")
        self.update()

    def show_title(self, title: str) -> None:
        self._file_name, self._title, self._kind_picture = "", title, None
        self.setToolTip("")
        self.setAccessibleName(title)
        self.update()

    def shown_text(self) -> str:
        """The title, or as much of the file name as there is room for."""
        letter_count = max(4, (self.width() - self.NAME_X) // art.LETTER_WIDTH)
        return self._title or shorten_middle(self._file_name, letter_count)

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        if self._title:
            art.draw_text(painter, 0, 12, self._title, art.GOLD, is_big=True)
            return
        art.draw_picture(painter, 0, 6, self._kind_picture)
        art.draw_text(painter, self.NAME_X, 8, self.shown_text(), art.STRONG_TEXT)


class ResultPanel(FramedPanel):
    """Shows one file of the list. ``state`` is the state from file_list.py: waiting, writing, converted, check, failed,
    not_saved or saved. Without a file it says why: "" or "empty" when the list is empty, "waiting" when nothing is
    converted yet, "none" when no file is selected."""

    file_requested = Signal(str)  # show another file with something to check
    retry_requested = Signal(str)  # convert this file once more
    remove_requested = Signal(str)  # take this file out of the list
    copy_message = Signal(str)  # that the text was copied, for a screen reader, or why it was not

    def __init__(self, read_markdown: Callable[[FileConversionOutcome], str | None],
                 parent: QWidget | None = None) -> None:
        """read_markdown returns the whole text of a result, or None when there is not enough memory for it."""
        super().__init__(parent)
        self.setAccessibleName("Result")
        self._read_markdown = read_markdown
        self._path: Path | None = None
        self._outcome: FileConversionOutcome | None = None
        self._state = "empty"
        self._details: list[tuple[str, str]] = []  # rows that the window gives
        self._text_details: list[tuple[str, str]] = []  # rows about the text
        self._note_count_by_path: dict[Path, int] = {}  # all files with something to check
        self._progress = (0, 0)  # parts done, all parts
        self._is_busy = self._is_compact = False
        self._problem = ""  # OUT_OF_MEMORY or RESULT_GONE
        self._is_text_empty = False
        self._picture_count = 0
        self._text_counts = (0, 0, 0)  # lines, characters without the pictures, all characters
        self._show_count = 0  # calls of show_result()
        self._tab_for_next_file = ""
        self._page_state: tuple | None = None  # all that the present message page depends on

        self._create_header()
        self._create_pages()
        self._reset_timer = QTimer(self, interval=COPIED_MILLISECONDS, singleShot=True)
        self._connect_signals()
        for first, second in ((self.copy_button, self.copy_text_button), (self.copy_text_button, self.tabs),
                              (self.tabs, self.stack)):
            QWidget.setTabOrder(first, second)
        self.show_result(None, None, "empty")

    def _create_header(self) -> None:
        """Everything around the reading pane, and the pane itself."""
        self.title_line = TitleLine(self)
        self.copy_button = PixelButton("Copy", "copy", parent=self)
        self.copy_text_button = PixelButton("Text only", parent=self)
        self.copy_button.setAccessibleName("Copy the Markdown")
        self.copy_text_button.setAccessibleName("Copy the text without pictures")
        self.copy_button.join(right=True)
        self.copy_text_button.join(left=True)
        self.tabs = PixelTabs(self)
        self.reading_pane = ReadingPane(self)
        self.size_label = QLabel(self)
        self.size_label.setTextFormat(Qt.TextFormat.PlainText)
        self.size_label.setFont(art.pixel_font())
        self.size_label.setStyleSheet(f"color: {art.MUTED_TEXT}; {LABEL_STYLE}")
        self.size_label.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)

    def _create_pages(self) -> None:
        """The three pages of the reading pane: the Markdown, a page with messages, and the details."""
        self.stack = QStackedWidget(self.reading_pane)
        self.text_view = TextView("Markdown")
        self._highlighter = MarkdownHighlighter(self.text_view.document())
        self.message_page = MessagePage()
        self.details_page = QWidget(objectName="details")
        self.details_page.setStyleSheet(f"QWidget#details {{ background: {art.INSET_BACKGROUND}; }}")
        column = QVBoxLayout(self.details_page)
        column.setContentsMargins(0, 0, 0, 6)
        column.setSpacing(4)
        self.details_view = DetailsView()
        self.convert_again_button = PixelButton("Convert again", "retry")
        self.convert_again_button.setToolTip("For when the document has changed since")
        column.addWidget(self.details_view, 1)
        row = QHBoxLayout()
        row.setContentsMargins(6, 0, 6, 0)
        row.addWidget(self.convert_again_button)
        row.addStretch(1)
        column.addLayout(row)
        for page in (self.text_view, self.message_page, self.details_page):
            self.stack.addWidget(page)
        for page in (self.text_view, self.message_page, self.details_view):
            self.reading_pane.watch_focus(page)

    def _connect_signals(self) -> None:
        self.convert_again_button.clicked.connect(lambda: self.retry_requested.emit(str(self._path)))
        self._reset_timer.timeout.connect(self._reset_copy_buttons)
        self.copy_button.clicked.connect(lambda: self._copy(is_text_only=False))
        self.copy_text_button.clicked.connect(lambda: self._copy(is_text_only=True))
        self.tabs.changed.connect(lambda _key: self._show_tab())

    # ---- what the window tells

    def show_result(self, path: Path | None, outcome: FileConversionOutcome | None, state: str,
                    details: Iterable[tuple[str, str]] = ()) -> None:
        """details: rows of Details, for example Source, Size, Status, Output, and Error when it was not saved."""
        self._show_count += 1
        show_count, is_same_file = self._show_count, path == self._path
        needs_reading = not is_same_file or outcome is not self._outcome or bool(self._problem)
        self._path, self._outcome, self._state, self._details = path, outcome, state, list(details)
        if not is_same_file:
            self._progress = (0, 0)
        if needs_reading:
            self._load_text()
            if show_count != self._show_count:  # the window heard that the result is gone, and called this again
                return
        if not is_same_file and self._reset_timer.isActive():
            self._reset_timer.stop()
            self._reset_copy_buttons()
        tab = self.tabs.current if is_same_file else self._tab_for_next_file
        self._tab_for_next_file = ""
        self._show_parts(tab)

    def set_files_to_check(self, paths: Iterable[Path] | Mapping[Path, int]) -> None:
        """All files with notes, in the order of the list, starting after the shown one.

        A mapping also says how many notes each file has.
        """
        note_count_by_path = dict(paths) if isinstance(paths, Mapping) else dict.fromkeys(paths, 0)
        if list(note_count_by_path.items()) != list(self._note_count_by_path.items()):
            self._note_count_by_path = note_count_by_path
            if self.tabs.current == "check":
                self._show_tab()

    def set_progress(self, done: int, total: int) -> None:
        """How far the shown file is while it converts."""
        if (done, total) != self._progress:
            self._progress = (done, total)
            if self._state == "writing" and self.tabs.current == "markdown":
                self._show_tab()

    def set_busy(self, is_busy: bool) -> None:
        """While files convert, nothing can be tried again or removed."""
        if is_busy != self._is_busy:
            self._is_busy = is_busy
            self._show_tab()

    def open_tab(self, key: str) -> None:
        """markdown, check, details or happened; a tab this file does not have opens its first one."""
        if self._has_failed and key == "markdown":
            key = "happened"
        elif not self._has_failed and key == "happened":
            key = "markdown"
        self._show_parts(key)

    def set_compact(self, is_compact: bool) -> None:
        if is_compact != self._is_compact:
            self._is_compact = is_compact
            self.set_padding(8 if is_compact else 14)
            self.tabs.set_label_margin(10 if is_compact else 14)
            margin = 8 if is_compact else 10
            self.message_page.margin = margin
            self.text_view.set_margins(margin, margin - 2, 4, margin - 2)
            self.details_view.set_margin(margin)
            self._reset_copy_buttons()
            self._show_tab()

    # ---- the text

    @property
    def _has_result(self) -> bool:
        is_converting_again = self._state in ("waiting", "writing")  # then it waits like a new file
        return (self._outcome is not None and self._outcome.succeeded and self._problem != RESULT_GONE
                and not is_converting_again)

    @property
    def _has_failed(self) -> bool:
        return (self._path is not None and not self._has_result
                and (self._state == "failed" or self._problem == RESULT_GONE))

    def _load_text(self) -> None:
        """Take the result apart once: a large one comes from the disk."""
        self._problem, self._text_details, self._picture_count = "", [], 0
        self.text_view.clear()
        self.size_label.setText("")
        if self._outcome is None or not self._outcome.succeeded:
            return
        try:
            markdown = self._read_markdown(self._outcome)
            if markdown is None:
                self._problem = OUT_OF_MEMORY
                return
            text, self._picture_count = shorten_embedded_pictures(markdown)
            text_length = len(replace_pictures_with_names(markdown)) if self._picture_count else len(markdown)
            self.text_view.setPlainText(shorten_for_screen(text) if markdown.strip() else "")
        except MemoryError:
            self.text_view.clear()
            self._problem = OUT_OF_MEMORY
            return
        except OSError:
            self._problem = RESULT_GONE
            return
        line_count = markdown.count("\n") + (not markdown.endswith("\n"))
        self._is_text_empty = not markdown.strip()
        self._text_counts = (line_count, text_length, len(markdown))
        self._describe_text()

    def _describe_text(self) -> None:
        """Sizes of the text for Details and for the tooltips of the two copy buttons."""
        line_count, text_length, full_length = self._text_counts
        has_pictures = bool(self._picture_count)
        self._text_details = [
            ("Lines", f"{line_count:,}"),
            ("Characters", f"{text_length:,}" + (f", with the pictures {full_length:,}" if has_pictures else "")),
            ("Pictures", f"{self._picture_count:,}, inside the Markdown" if has_pictures else "none"),
        ]
        self.copy_button.setToolTip(
            f"Copy everything, with the pictures: {count_text(full_length, 'character')}" if has_pictures
            else "Copy the whole Markdown of this file")
        self.copy_text_button.setToolTip(
            f"Copy text only, for a chat or a note: {count_text(text_length, 'character')}. "
            "A picture becomes [Picture: its name].")

    def _copy(self, is_text_only: bool) -> None:
        if not self._has_result:
            return
        try:
            text = self._read_markdown(self._outcome)
            if text and is_text_only:
                text = replace_pictures_with_names(text)
        except (OSError, MemoryError):
            text = None
        button = self.copy_text_button if is_text_only else self.copy_button
        clipboard = QApplication.clipboard()
        if text is not None:
            clipboard.setText(text)
            if clipboard.ownsClipboard() or clipboard.text() == text:
                button.show_as("Done" if is_text_only and self._is_compact else "Copied")
                self.copy_message.emit("Copied.")
                self._reset_timer.start()
                return
            self.copy_message.emit(
                "Another program is using the clipboard, so nothing was copied. Try again in a moment.")
        else:
            self.copy_message.emit(
                "There was not enough memory to copy this text, or it is gone. Save the file instead.")
        button.show_as("Failed")
        self._reset_timer.start()

    def _reset_copy_buttons(self) -> None:
        """Their usual labels again, after "Copied" or "Failed"."""
        self.copy_button.show_as("Copy", "copy")
        self.copy_text_button.setText("Text" if self._is_compact else "Text only")
        self._place_parts()

    # ---- the parts of the panel

    def _show_parts(self, tab: str = "") -> None:
        """Title, tabs and sizes for this file, then the page of the tab."""
        path, has_result, has_failed = self._path, self._has_result, self._has_failed
        has_text = has_result and not self._problem
        for part in (self.copy_button, self.tabs):
            part.setVisible(path is not None)
        self.copy_text_button.setVisible(has_text and bool(self._picture_count))
        self.size_label.setVisible(has_text)
        if path is None:
            self.title_line.show_title("What you get" if self._state in ("", "empty") else "Result")
        else:
            self.title_line.show_file(path)
            tabs = [("happened", "What happened") if has_failed else ("markdown", "Markdown")]
            if has_result:
                note_count = len(self._outcome.result.warnings)
                tabs.append(("check", f"To check {note_count:,}" if note_count else "To check"))
            tabs.append(("details", "Details"))
            keys = [key for key, _label in tabs]
            self.tabs.set_tabs(tabs, tab if tab in keys else keys[0])
        self.copy_button.set_disabled_reason(self._copy_disabled_reason())
        self._place_parts()
        self._show_tab()

    def _copy_disabled_reason(self) -> str:
        if self._has_result and not self._problem:
            return ""
        if self._has_failed:
            return "There is no text to copy: this file could not be read."
        if self._problem:
            return "There is not enough free memory to copy this text now."
        return "There is no text to copy before this file is converted."

    def _place_parts(self) -> None:
        """Set all positions here; layouts cannot put buttons 2 px apart with their focus rings around them."""
        padding, gap, size_label_height = (14, 6, 32) if self._is_compact else (20, 10, 34)
        title_height, tabs_height = 40, 36
        left = top = padding
        right, bottom = self.width() - 4 - padding, self.height() - 4 - padding  # without the shadow
        width = right - left
        title_right = self._place_copy_buttons(right - 2, top)
        if self._path is not None:
            title_right -= 8
        self.title_line.setGeometry(left, top, max(40, title_right - left), title_height)
        y = top + title_height + gap
        if not self.tabs.isHidden():
            self.tabs.setGeometry(left, y - 2, width, tabs_height + 2)
            y += tabs_height
        pane_bottom = bottom
        if not self.size_label.isHidden():
            self.size_label.setGeometry(left, bottom - size_label_height, width, size_label_height)
            pane_bottom = bottom - size_label_height - gap
            self._show_text_size()
        self.reading_pane.setGeometry(left, y, width, max(20, pane_bottom - y + 2))
        self.stack.setGeometry(2, 2, self.reading_pane.width() - 4, self.reading_pane.height() - 6)

    def _place_copy_buttons(self, right: int, top: int) -> int:
        """Place the visible ones from the right to the left. Returns where the room for the title ends."""
        for button in (self.copy_text_button, self.copy_button):
            if button.isHidden():
                continue
            button.join(left=button is self.copy_text_button,
                        right=button is self.copy_button and not self.copy_text_button.isHidden())
            size = button.sizeHint()
            if button.text() in ("Copied", "Done", "Failed"):  # it keeps its size, so nothing moves under the mouse
                size.setWidth(button.width())
            button.setGeometry(right - size.width() + button.right_margin, top + 2 - FOCUS_RING_MARGIN,
                               size.width(), size.height())
            right -= size.width() - button.left_margin - button.right_margin + 2
        return right

    def _show_text_size(self) -> None:
        line_count, text_length, full_length = self._text_counts
        if not self._picture_count:
            text = f"{count_text(line_count, 'line')}, {count_text(text_length, 'character')}"
        else:
            text = f"{count_text(text_length, 'character')}, {full_length:,} "
            has_room = len(text) + len("with pictures") <= self.size_label.width() // art.LETTER_WIDTH
            text += "with pictures" if has_room else "in all"
        self.size_label.setText(text)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._place_parts()

    def sizeHint(self) -> QSize:
        return QSize(532, 604)

    def minimumSizeHint(self) -> QSize:
        return QSize(380, 240)

    def _show_tab(self) -> None:
        """Show the page of the open tab: the text, the details, or a page with messages."""
        tab, page = self.tabs.current, self.message_page
        focus_widget = QApplication.focusWidget()
        had_focus = focus_widget is not None and self.stack.isAncestorOf(focus_widget)
        if self._path is not None and tab == "details":
            self._show_details()
            self.stack.setCurrentWidget(self.details_page)
        elif self._has_result and tab == "markdown" and not self._problem and not self._is_text_empty:
            self.stack.setCurrentWidget(self.text_view)
        else:
            page_state = (self._path, id(self._outcome), self._state, tab, self._problem, self._is_busy,
                          self._is_compact, self._progress if self._state == "writing" else None,
                          tuple(self._note_count_by_path.items()) if tab == "check" else None)
            if page_state != self._page_state:  # the same page keeps its place and its focus
                self._page_state = page_state
                page.clear()
                self._fill_page(page, tab)
                page.column.addStretch(1)
            self.stack.setCurrentWidget(page)
        if had_focus and not self.stack.isAncestorOf(QApplication.focusWidget() or self):  # its button is gone
            self.tabs.setFocus(Qt.FocusReason.OtherFocusReason)

    def _show_details(self) -> None:
        rows = list(self._details)
        if self._path is not None and "Source" not in dict(rows):
            rows.insert(0, ("Source", str(self._path)))
        rows += self._text_details
        if self._problem == RESULT_GONE:
            error = self._problem
        else:
            error = self._outcome.error if self._outcome else ""
        if error and "Error" not in dict(rows):
            rows.append(("Error", error))
        self.details_view.show_rows(rows)
        self.convert_again_button.setVisible(self._has_result)
        self.convert_again_button.set_disabled_reason(BUSY_HINT if self._is_busy else "")

    # ---- the pages with messages

    def _fill_page(self, page: MessagePage, tab: str) -> None:
        if self._path is None:
            self._fill_page_without_file(page)
        elif self._has_failed:
            self._fill_failed_page(page)
        elif self._has_result and tab == "check":
            self._fill_check_page(page)
        elif self._problem:
            self._add_page_picture(
                page, 1, ("This text is too large to show now.", art.STRONG_TEXT),
                ("There is not enough free memory. Close other programs, then select the file again.", art.TEXT))
        elif self._has_result:
            self._add_page_picture(page, 1, (NO_TEXT_MESSAGE, art.TEXT))
        elif self._state == "writing":
            done, total = self._progress
            self._add_page_picture(
                page, done / total if total else 0.5,
                (progress_text(self._path.name, done, total), art.STRONG_TEXT),
                ("The Markdown shows here when the file is done.", art.TEXT))
        elif self._is_busy:
            self._add_page_picture(page, 0, ("This file is waiting.", art.STRONG_TEXT),
                                   ("It starts when one of the others is done.", art.TEXT))
        else:
            self._add_page_picture(page, 0, ("Not converted yet.", art.STRONG_TEXT),
                                   ("Press Convert to read it here as Markdown.", art.TEXT))

    @staticmethod
    def _add_page_picture(page: MessagePage, share: float, *paragraphs: tuple[str, str]) -> None:
        """A document that is Markdown down to this share of its height, with paragraphs beside it."""
        page.add_picture_with_text(PictureWidget((art.page_progress_picture(share), 0, 0)), *paragraphs)

    def _fill_page_without_file(self, page: MessagePage) -> None:
        if self._state in ("", "empty"):
            self._add_example(page)
            return
        title = "No file is selected."
        if self._is_busy:
            text = "Select a file in the list. Its Markdown shows here when the file is done."
        elif self._state == "waiting":
            title = "Nothing is converted yet."
            text = "Press Convert. Then select a file in the list to read its Markdown here."
        else:
            text = "Select a file in the list to read its Markdown here."
        self._add_page_picture(page, 0, (title, art.STRONG_TEXT), (text, art.TEXT))

    def _add_example(self, page: MessagePage) -> None:
        """What the app makes of a document, for an empty list."""
        arrow = art.paint_rectangles(14, 12, [
            (0, 4, 8, 4, art.OUTLINE), (0, 5, 9, 2, art.GOLD), (7, 1, 2, 10, art.GOLD), (9, 3, 2, 6, art.GOLD),
            (11, 5, 1, 2, art.GOLD)])
        picture = PictureWidget(
            (art.load_picture("page"), 0, 0), (arrow, 44, 17), (art.load_picture("page_markdown"), 64, 0))
        text = ("One text file per document, pictures inside." if self._is_compact else
                "One text file for each document. Headings, lists, tables and pictures stay.")
        page.add_picture_with_text(picture, (text, art.TEXT))
        page.add_paragraph("It looks like this:", art.MUTED_TEXT, space_above=6 if self._is_compact else 16)
        example = TextView("Example of Markdown", (0, 0, 0, 0))
        MarkdownHighlighter(example.document()).setParent(example.document())
        lines = EXAMPLE_MARKDOWN.split("\n")[:4 if self._is_compact else None]
        example.setPlainText("\n".join(lines))
        example.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        example.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        example.setFixedHeight(art.LINE_HEIGHT * len(lines))
        page.column.addSpacing(8)
        page.column.addWidget(example)

    def _fill_failed_page(self, page: MessagePage) -> None:
        error = self._outcome.error if self._outcome else ""
        reason = explain_failure(self._problem or error, one_line(self._path.name))
        if self._is_compact:
            page.add_paragraph(reason.title, art.RED)
        else:
            text = ("Its text is not here any more. The document itself was not changed." if self._problem else
                    "It could not be read. Nothing in it was changed.")
            page.add_picture_with_text(PictureWidget((art.load_picture("page_torn"), 0, 0)),
                                       (reason.title, art.RED), (text, art.TEXT))
        page.add_paragraph("What to do", art.STRONG_TEXT, space_above=4 if self._is_compact else 15)
        for number, step in enumerate(reason.steps, 1):
            page.add_paragraph(step, space_above=6 if number == 1 else 4, marker=str(number))
        path = str(self._path)
        needs_password = not self._problem and self._outcome and can_take_password(self._outcome.error)
        if needs_password:
            label, icon, hint = "Enter password", "next", "Go to the field in the list"
        else:
            label, icon, hint = "Try again", "retry", "Convert this file once more"
        page.add_buttons(
            self._create_button(label, icon, hint, lambda: self.retry_requested.emit(path)),
            self._create_button("Remove", "trash", "Remove this file from the list; the document stays where it is",
                                lambda: self.remove_requested.emit(path)))

    def _create_button(self, text: str, icon: str, hint: str, action: Callable[[], None]) -> PixelButton:
        """A button of a page that is off while files convert."""
        button = PixelButton(text, icon)
        button.setToolTip(hint)
        if self._is_busy:
            button.set_disabled_reason(BUSY_HINT)
        button.clicked.connect(action)
        return button

    def _fill_check_page(self, page: MessagePage) -> None:
        """The notes of this file, or the way to the next file that has notes."""
        notes = self._outcome.result.warnings
        if not notes:
            page.add_paragraph("Nothing to check in this file.")
            self._add_next_file_to_check(page)
            return
        page.add_paragraph("The file is converted. These places are worth a look.")
        for note in notes[:MAX_SHOWN_NOTES]:
            seal = PictureWidget((art.load_picture("seal_note"), 0, 0), top_margin=1)
            page.add_paragraph(note, space_above=10, marker=seal)
        if len(notes) > MAX_SHOWN_NOTES:
            page.add_paragraph(f"… and {len(notes) - MAX_SHOWN_NOTES:,} more.", art.MUTED_TEXT, space_above=10)

    def _add_next_file_to_check(self, page: MessagePage) -> None:
        other_paths = [path for path in self._note_count_by_path if path != self._path]
        if not other_paths:
            return
        next_path = other_paths[0]
        note_count = self._note_count_by_path[next_path]
        if len(other_paths) > 1:
            text = f"{len(other_paths):,} other files have places worth a look."
        elif note_count:
            text = places_to_check_text(note_count, next_path.name)
        else:
            text = f"{one_line(next_path.name)} has places worth a look."
        page.add_paragraph(text, space_above=10)

        def show_next_file() -> None:
            self._tab_for_next_file = "check"
            self.file_requested.emit(str(next_path))
            self._tab_for_next_file = ""
            self.tabs.setFocus(Qt.FocusReason.OtherFocusReason)

        button = PixelButton("Show the next one" if len(other_paths) > 1 else "Show it", "next")
        button.clicked.connect(show_next_file)
        page.add_buttons(button)
