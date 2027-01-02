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
from .widgets import FOCUS_RING_WIDTH, PixelButton, FramedPanel, PixelTabs, InsetFrame
from .file_list import file_kind_picture
from .messages import with_break_points, count_text, explain_failure, shorten_middle, one_line, places_to_check_text, progress_text, can_take_password, tooltip_html

SHOWN_CHARACTERS, SHOWN_LINES = 200_000, 5_000  # more would freeze the window of an old computer
SHOWN_NOTES = 200
RULE = 112  # width of the names in Details
BLUE = "#86AAB8"
LETTERS = 'font: 25px "VT323"; background: transparent; border: 0; padding: 0; margin: 0;'  # stronger than the sheet of the app
PANE = (f'QAbstractScrollArea {{ font: 25px "VT323"; background: {art.INSET_BACKGROUND}; color: {art.TEXT}; border: 0; padding: 0;'
        f" selection-background-color: #4D4840; selection-color: {art.STRONG_TEXT}; }}")
SHORTENED = "This is the beginning. Copy and Save take everything."
NO_TEXT = "The file was converted, but it holds no text."
LATER = "Not while files convert. Press Cancel, or wait until they are done."
RESULT_GONE = "The result is gone from the temporary folder. Convert this file again."
EXAMPLE = """# Meeting notes

- The budget is approved
- Next meeting: **9 April**

| Item  |   Cost |
|-------|-------:|
| Roof  | 31,400 |
| Books | 43,000 |"""

# Pictures stay whole in Copy and Save; on the screen one of them is a line of tens of thousands of letters.
_DATA = r"data:[\w.+-]+/[\w.+-]+;base64,"
_DATA_URI = re.compile(rf"({_DATA})([A-Za-z0-9+/=]{{120,}})")
_ENDLESS = re.compile(r"([^\s\u0e00-\u18ff\u2e80-\uffff]{500})([^\s\u0e00-\u18ff\u2e80-\uffff]{300,})")
_UNSPACED = re.compile(r"([\u0e00-\u18ff]{3000})([\u0e00-\u18ff]{300,})")  # Thai and its neighbours: Qt looks for words in it
_DEFINITION = re.compile(rf"^\[([^\]\n]+)\]:[ \t]*<?{_DATA}[A-Za-z0-9+/=]*>?[ \t]*\n?", re.M)
_USE = re.compile(rf"\]\[([^\]\n]{{1,200}})\]|\]\(<?{_DATA}[A-Za-z0-9+/=]*>?[^)\n]{{0,2000}}\)")
_SECTION = re.compile(r"\n---\n\n# Embedded document images\n+(?:<!-- Source media: [^\n]*-->\n+)*\Z")  # nothing left in it
_TAG = re.compile(r"<img\b[^<>]*>", re.I)
_ALT = re.compile(r'\balt="([^"]*)"', re.I)


def compact_embedded_media(markdown: str) -> tuple[str, int]:
    """The Markdown as it is shown, and its number of embedded pictures."""
    def shorten(match: re.Match) -> str:
        return f"{match[1]}{match[2][:16]}… ({len(match[2]) * 3 / 4 / 1024:,.1f} KB, saved in full)"

    return _DATA_URI.subn(shorten, markdown)


def without_pictures(markdown: str) -> str:
    """The text alone, for a chat or a note: every embedded picture becomes [Picture: its name]."""
    names = set(_DEFINITION.findall(markdown))
    text = _SECTION.sub("", _DEFINITION.sub("", markdown).rstrip("\n") + "\n") if names else markdown

    def name(label: str, after: str) -> str:
        end = "\\]" if after in tuple("([:") else "]"  # else the text behind it would make a link of the name
        return f"[Picture: {label}{end}" if label.strip() else f"[Picture{end}"

    parts, at = [], 0
    for use in _USE.finditer(text):  # from the end of each picture back to its start: quick on any text
        start = text.rfind("![", max(at, use.start() - 5000), use.start() + 1)
        if start >= 0 and (use[1] is None or use[1] in names) and "\n" not in text[start:use.start()]:
            parts += [text[at:start], name(text[start + 2:use.start()], text[use.end():use.end() + 1])]
            at = use.end()
    text = "".join(parts) + text[at:]

    def tag(match: re.Match) -> str:
        if 'src="data:' not in match[0]:
            return match[0]
        label = _ALT.search(match[0])
        return name(re.sub(r"([\\\[\]])", r"\\\1", label[1]) if label else "", match.string[match.end():match.end() + 1])

    return _TAG.sub(tag, text)


class Highlighter(QSyntaxHighlighter):
    """Gold headings and list marks; tables, code and pictures in their own colours."""

    MOST = 4000  # letters of a line; a longer one is data
    _LINE = re.compile(r"(#{1,6}\s)|(\|[\s:|-]+\|\s*$|<!--|-{3,}\s*$)|(>)|(\s*(?:[-*+]|\d+[.)]))\s")
    _INSIDE = re.compile(r"(!\[[^\[\]]*\](?:\([^()]*\)|\[[^\[\]]*\]))|(\*\*[^*]+\*\*)|(`[^`]+`|\$\$[^$]+\$\$|\$(?=\S)[^$]+(?<=\S)\$(?!\d))")

    def __init__(self, document) -> None:
        super().__init__(document)
        self._ink = {}
        for name, colour in (("gold", art.GOLD), ("dim", art.DISABLED_TEXT), ("quote", art.MUTED_TEXT), ("strong", art.STRONG_TEXT),
                             ("picture", art.GREEN), ("code", BLUE)):
            self._ink[name] = QTextCharFormat()
            self._ink[name].setForeground(QColor(colour))

    def highlightBlock(self, text: str) -> None:
        ink, inside = self._ink, self.previousBlockState() == 1
        fence = text.lstrip().startswith("```")
        self.setCurrentBlockState(1 if inside != fence else 0)
        if fence or len(text) > self.MOST or text.startswith("[hybrid-media-"):
            self.setFormat(0, len(text), ink["dim"])
            return
        if inside:
            self.setFormat(0, len(text), ink["code"])
            return
        start = 0
        if line := self._LINE.match(text):
            if line[4]:
                self.setFormat(0, start := line.end(4), ink["gold"])
            else:
                self.setFormat(0, len(text), ink["gold" if line[1] else "dim" if line[2] else "quote"])
                return
        for found in self._INSIDE.finditer(text, start):
            self.setFormat(found.start(), found.end() - found.start(), ink["picture" if found[1] else "strong" if found[2] else "code"])


class Text(QPlainTextEdit):
    """Text to read, select and copy, in whole lines."""

    def __init__(self, name: str, margins: tuple[int, int, int, int] = (10, 8, 4, 8)) -> None:
        super().__init__()
        self.setReadOnly(True)
        self.setAccessibleName(name)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setFont(art.pixel_font())
        self.setStyleSheet(PANE)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)  # every line wraps
        self.document().setDocumentMargin(0)
        self._margins = margins
        self.setViewportMargins(*margins)
        self.setWordWrapMode(QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere)  # only on the screen
        self.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse | Qt.TextInteractionFlag.TextSelectableByKeyboard)
        self.setTabChangesFocus(True)

    def minimumSizeHint(self) -> QSize:
        return QSize(60, 40)

    def set_margins(self, *margins: int) -> None:
        self._margins = margins
        self._fit()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._fit()

    def _fit(self) -> None:
        left, top, right, bottom = self._margins
        rest = max(0, self.height() - top - bottom) % 25  # no line is cut in half
        margins = QMargins(left, top, right, bottom + rest)
        if self.viewportMargins() != margins:
            self.setViewportMargins(margins)


class Facts(QTextEdit):
    """Names on the left, values on the right; both can be copied."""

    def __init__(self) -> None:
        super().__init__()
        self.setReadOnly(True)
        self.setAccessibleName("Details of this file")
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setFont(art.pixel_font())
        self.setStyleSheet(PANE)
        self.document().setDocumentMargin(0)
        self.setTabStopDistance(RULE)
        self.setWordWrapMode(QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere)
        self.setTabChangesFocus(True)
        self._edge = 10
        self._rows: list[tuple[str, str]] = []

    def set_edge(self, edge: int) -> None:
        self._edge = edge
        self._fit()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._fit()

    def _fit(self) -> None:
        margins = QMargins(self._edge, self._edge - 2, 4, max(0, self.height() - self._edge + 2) % 25)  # whole lines
        if self.viewportMargins() != margins:
            self.setViewportMargins(margins)

    def show_rows(self, rows: list[tuple[str, str]]) -> None:
        if rows == self._rows:
            return
        self._rows = rows
        self.clear()
        shape, ink, cursor = QTextBlockFormat(), QTextCharFormat(), self.textCursor()
        shape.setLeftMargin(RULE)
        shape.setTextIndent(-RULE)
        for number, (name, value) in enumerate(rows):
            if number:
                cursor.insertBlock()
            cursor.setBlockFormat(shape)
            ink.setForeground(QColor(art.MUTED_TEXT))
            cursor.insertText(f"{name}\t", ink)
            ink.setForeground(QColor(art.TEXT))
            cursor.insertText(one_line(value), ink)
        self.moveCursor(QTextCursor.MoveOperation.Start)


class Art(QWidget):
    """One picture, one art pixel on 2 x 2 pixels of the window."""

    def __init__(self, *images: tuple[QImage, int, int], top: int = 0) -> None:
        super().__init__()
        self._images, self._top = images, top
        self.setFixedSize(2 * max(x + image.width() for image, x, _ in images),
                          2 * max(y + image.height() for image, _, y in images) + top)

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        for image, x, y in self._images:
            art.draw_picture(painter, 2 * x, 2 * y + self._top, image)


def words(text: str, colour: str = art.TEXT, accessible: str = "") -> QLabel:
    """A paragraph that wraps. A document's text is never read as HTML."""
    label = QLabel(with_break_points(text))
    label.setTextFormat(Qt.TextFormat.PlainText)
    label.setWordWrap(True)
    label.setFont(art.pixel_font())
    label.setStyleSheet(f"color: {colour}; {LETTERS}")
    label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
    label.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop)
    label.setAccessibleName(accessible or text)
    label.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
    return label


class Page(QScrollArea):
    """Everything in the reading pane that is not plain text: a column of words, pictures and keys."""

    edge = 10  # room around it, 8 in a small window

    def __init__(self) -> None:
        super().__init__()
        self.setWidgetResizable(True)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setStyleSheet(f"QScrollArea, QWidget#page {{ background: {art.INSET_BACKGROUND}; border: 0; }}")
        self.start()

    def start(self) -> None:
        """An empty page."""
        body = QWidget(objectName="page")
        self.column = QVBoxLayout(body)
        self.column.setContentsMargins(self.edge, self.edge - 2, self.edge, self.edge - 2)
        self.column.setSpacing(0)
        self._said: list[str] = []
        if (before := self.takeWidget()) is not None:  # setWidget() would delete it while one of its keys is still pressed
            before.hide()
            before.deleteLater()
        self.setWidget(body)

    def say(self, text: str, colour: str = art.TEXT, above: int = 0, before: str | QWidget = "") -> QLabel:
        """A paragraph, with a number or a picture before it if there is one."""
        label = words(text, colour)
        self._said.append(text)
        if above:
            self.column.addSpacing(above)
        if before:
            row = QHBoxLayout()
            row.setSpacing(10)
            mark = before
            if isinstance(before, str):
                mark = words(before, art.GOLD)
                mark.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Preferred)
                mark.setFixedWidth(10 * len(before))
            row.addWidget(mark, 0, Qt.AlignmentFlag.AlignTop)
            row.addWidget(label, 1)
            self.column.addLayout(row)
        else:
            self.column.addWidget(label)
        self.setAccessibleName(" ".join(self._said))
        return label

    def stage(self, picture: Art, *lines: tuple[str, str]) -> None:
        """A picture with a few words beside it."""
        row, column = QHBoxLayout(), QVBoxLayout()
        row.setSpacing(18)
        column.setSpacing(0)
        column.addStretch(1)
        for text, colour in lines:
            column.addWidget(words(text, colour))
            self._said.append(text)
        column.addStretch(1)
        row.addWidget(picture, 0, Qt.AlignmentFlag.AlignVCenter)
        row.addLayout(column, 1)
        self.column.addLayout(row)
        self.setAccessibleName(" ".join(self._said))

    def keys(self, *keys: PixelButton, above: int = 10) -> None:
        self.column.addSpacing(above)
        row = QHBoxLayout()
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(8)
        for key in keys:
            row.addWidget(key)
        row.addStretch(1)
        self.column.addLayout(row)


class Pane(InsetFrame):
    """The reading pane. Its frame is light while the keyboard scrolls the page in it."""

    lit = False

    def watch(self, page: QWidget) -> None:
        page.installEventFilter(self)

    def eventFilter(self, watched, event) -> bool:
        if event.type() in (QEvent.Type.FocusIn, QEvent.Type.FocusOut):
            by_keyboard = (Qt.FocusReason.TabFocusReason, Qt.FocusReason.BacktabFocusReason)
            self.lit = event.type() == QEvent.Type.FocusIn and event.reason() in by_keyboard
            self.update()
        return False

    def paintEvent(self, event) -> None:
        super().paintEvent(event)
        if self.lit:
            painter = QPainter(self)
            painter.setPen(QPen(QColor(art.STRONG_TEXT), 2))
            painter.drawRect(self.rect().adjusted(1, 1, -1, -3))


class Name(QWidget):
    """The picture of the kind and the file name in one line, or a title."""

    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent)
        self._name, self._title, self._icon = "", "", None

    def show_file(self, path: Path) -> None:
        self._name, self._title = path.name, ""
        self._icon = art.load_picture(file_kind_picture(path.name))
        self.setToolTip(tooltip_html(one_line(str(path))))
        self.setAccessibleName(f"File: {one_line(path.name)}")
        self.update()

    def show_title(self, title: str) -> None:
        self._name, self._title, self._icon = "", title, None
        self.setToolTip("")
        self.setAccessibleName(title)
        self.update()

    def shown(self) -> str:
        return self._title or shorten_middle(self._name, max(4, (self.width() - 36) // 10))

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        if self._title:
            art.draw_text(painter, 0, 12, self._title, art.GOLD, True)
            return
        art.draw_picture(painter, 0, 6, self._icon)
        art.draw_text(painter, 36, 8, self.shown(), art.STRONG_TEXT)


class ResultPanel(FramedPanel):
    """Shows one file of the list. ``state`` is the state from file_list.py: waiting, writing, converted, check, failed,
    not_saved or saved; without a path "" means that the list is empty, "waiting" that nothing is converted yet, "none" that
    nothing is selected."""

    show_file = Signal(str)  # another file with something to check
    retry = Signal(str)  # convert this file once more
    remove = Signal(str)  # take this file out of the list
    said = Signal(str)  # news for a screen reader, or that the clipboard did not work

    def __init__(self, read: Callable[[FileConversionOutcome], str | None], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setAccessibleName("Result")
        self._read = read
        self._path: Path | None = None
        self._outcome: FileConversionOutcome | None = None
        self._state, self._facts, self._own_facts = "empty", [], []
        self._to_check: dict[Path, int] = {}
        self._progress = (0, 0)
        self._busy = self._compact = False
        self._problem = ""  # why a converted file has no text here
        self._turn = 0
        self._keep = ""  # the tab the next file opens with

        self.name = Name(self)
        self.copy_key, self.text_key = PixelButton("Copy", "copy", parent=self), PixelButton("Text only", parent=self)
        self.copy_key.setAccessibleName("Copy the Markdown")
        self.text_key.setAccessibleName("Copy the text without pictures")
        self.copy_key.join(right=True)
        self.text_key.join(left=True)
        self.tabs = PixelTabs(self)
        self.well = Pane(self)
        self.foot = QLabel(self)
        self.foot.setTextFormat(Qt.TextFormat.PlainText)
        self.foot.setFont(art.pixel_font())
        self.foot.setStyleSheet(f"color: {art.MUTED_TEXT}; {LETTERS}")
        self.foot.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)

        self.stack = QStackedWidget(self.well)
        self.text = Text("Markdown")
        self._ink = Highlighter(self.text.document())
        self.page = Page()
        self.details = QWidget(objectName="details")
        self.details.setStyleSheet(f"QWidget#details {{ background: {art.INSET_BACKGROUND}; }}")
        column = QVBoxLayout(self.details)
        column.setContentsMargins(0, 0, 0, 6)
        column.setSpacing(4)
        self.details_text = Facts()
        self.again_key = PixelButton("Convert again", "retry")
        self.again_key.setToolTip("For when the document has changed since")
        self.again_key.clicked.connect(lambda: self.retry.emit(str(self._path)))
        column.addWidget(self.details_text, 1)
        row = QHBoxLayout()
        row.setContentsMargins(6, 0, 6, 0)
        row.addWidget(self.again_key)
        row.addStretch(1)
        column.addLayout(row)
        for page in (self.text, self.page, self.details):
            self.stack.addWidget(page)
        for page in (self.text, self.page, self.details_text):
            self.well.watch(page)

        self._reset = QTimer(self, interval=1500, singleShot=True)
        self._reset.timeout.connect(self._keys_say)
        self.copy_key.clicked.connect(lambda: self._copy(False))
        self.text_key.clicked.connect(lambda: self._copy(True))
        self.tabs.changed.connect(lambda _: self._show_tab())
        for before, after in ((self.copy_key, self.text_key), (self.text_key, self.tabs), (self.tabs, self.stack)):
            QWidget.setTabOrder(before, after)
        self.show_result(None, None, "empty")

    # ---- what the window tells

    def show_result(self, path: Path | None, outcome: FileConversionOutcome | None, state: str,
                    facts: Iterable[tuple[str, str]] = ()) -> None:
        """facts: rows of Details, for example Source, Size, Status, Output, and Error when it was not saved."""
        self._turn += 1
        turn, same = self._turn, path == self._path
        fresh = not same or outcome is not self._outcome or bool(self._problem)
        self._path, self._outcome, self._state, self._facts = path, outcome, state, list(facts)
        if not same:
            self._progress = (0, 0)
        if fresh:
            self._load()
            if turn != self._turn:  # reading told the window that the result is gone, and it called again
                return
        if not same and self._reset.isActive():
            self._reset.stop()
            self._keys_say()
        tab, self._keep = self._keep if not same else self.tabs.current, ""
        self._arrange(tab)

    def set_to_check(self, paths: Iterable[Path] | Mapping[Path, int]) -> None:
        """All files with notes, in the order of the list, starting after the shown one; a mapping also says how many."""
        files = dict(paths) if isinstance(paths, Mapping) else dict.fromkeys(paths, 0)
        if list(files.items()) != list(self._to_check.items()):
            self._to_check = files
            if self.tabs.current == "check":
                self._show_tab()

    def set_progress(self, done: int, total: int) -> None:
        """How far the shown file is while it converts."""
        if (done, total) != self._progress:
            self._progress = (done, total)
            if self._state == "writing" and self.tabs.current == "markdown":
                self._show_tab()

    def set_busy(self, busy: bool) -> None:
        """While files convert, nothing can be tried again or removed."""
        if busy != self._busy:
            self._busy = busy
            self._show_tab()

    def open_tab(self, key: str) -> None:
        """markdown, check, details or happened; a tab this file does not have opens its first one."""
        if self._failed and key == "markdown":
            key = "happened"
        elif not self._failed and key == "happened":
            key = "markdown"
        self._arrange(key)

    def set_compact(self, compact: bool) -> None:
        if compact != self._compact:
            self._compact = compact
            self.set_pad(8 if compact else 14)
            self.tabs.set_room(10 if compact else 14)
            self.page.edge = edge = 8 if compact else 10
            self.text.set_margins(edge, edge - 2, 4, edge - 2)
            self.details_text.set_edge(edge)
            self._keys_say()
            self._show_tab()

    # ---- the text

    @property
    def _good(self) -> bool:
        return (self._outcome is not None and self._outcome.succeeded and self._problem != RESULT_GONE
                and self._state not in ("waiting", "writing"))  # a file that converts again waits like a new one

    @property
    def _failed(self) -> bool:
        return self._path is not None and not self._good and (self._state == "failed" or self._problem == RESULT_GONE)

    def _load(self) -> None:
        """Take the result apart once: a large one comes from the disk."""
        self._problem, self._own_facts, self._pictures = "", [], 0
        self.text.clear()
        self.foot.setText("")
        if self._outcome is None or not self._outcome.succeeded:
            return
        try:
            markdown = self._read(self._outcome)
            if markdown is None:
                self._problem = "memory"
                return
            whole, self._pictures = compact_embedded_media(markdown)
            plain = len(without_pictures(markdown)) if self._pictures else len(markdown)
            shown = whole[:SHOWN_CHARACTERS]
            if shown.count("\n") > SHOWN_LINES:
                shown = "\n".join(shown.split("\n", SHOWN_LINES)[:SHOWN_LINES])
            cut = len(shown) < len(whole)
            # Qt needs seconds to wrap a word of 200,000 letters. Scripts without spaces wrap anywhere and stay.
            for long in (_ENDLESS, _UNSPACED):
                shown = long.sub(lambda match: f"{match[1]}… ({len(match[2]):,} more letters, saved in full)", shown)
            if cut:
                shown = f"{shown}\n\n{SHORTENED}"
            self.text.setPlainText(shown.rstrip("\n") if markdown.strip() else "")
        except MemoryError:
            self.text.clear()
            self._problem = "memory"
            return
        except OSError:
            self._problem = RESULT_GONE
            return
        lines, letters = markdown.count("\n") + (not markdown.endswith("\n")), len(markdown)
        self._empty = not markdown.strip()
        self._numbers = (lines, plain, letters)
        self._own_facts = [
            ("Lines", f"{lines:,}"),
            ("Characters", f"{plain:,}" + (f", with the pictures {letters:,}" if self._pictures else "")),
            ("Pictures", f"{self._pictures:,}, inside the Markdown" if self._pictures else "none"),
        ]
        self.copy_key.setToolTip(f"Copy everything, with the pictures: {count_text(letters, 'character')}" if self._pictures
                                 else "Copy the whole Markdown of this file")
        self.text_key.setToolTip(f"Copy text only, for a chat or a note: {count_text(plain, 'character')}. "
                                 "A picture becomes [Picture: its name].")

    _empty, _pictures, _numbers, _filled = False, 0, (0, 0, 0), None

    def _copy(self, plain: bool) -> None:
        if not self._good:
            return
        try:
            text = self._read(self._outcome)
            if text and plain:
                text = without_pictures(text)
        except (OSError, MemoryError):
            text = None
        key = self.text_key if plain else self.copy_key
        clipboard = QApplication.clipboard()
        if text is not None:
            clipboard.setText(text)
            if clipboard.ownsClipboard() or clipboard.text() == text:
                key.show_as("Done" if plain and self._compact else "Copied")
                self.said.emit("Copied.")
                self._reset.start()
                return
            self.said.emit("Another program is using the clipboard, so nothing was copied. Try again in a moment.")
        else:
            self.said.emit("There was not enough memory to copy this text, or it is gone. Save the file instead.")
        key.show_as("Failed")
        self._reset.start()

    def _keys_say(self) -> None:
        self.copy_key.show_as("Copy", "copy")
        self.text_key.setText("Text" if self._compact else "Text only")
        self._place()

    # ---- the parts

    def _arrange(self, tab: str = "") -> None:
        """Head, tabs and foot for this file, then the page of the tab."""
        path, good, failed = self._path, self._good, self._failed
        for part in (self.copy_key, self.tabs):
            part.setVisible(path is not None)
        self.text_key.setVisible(good and bool(self._pictures) and not self._problem)
        self.foot.setVisible(good and not self._problem)
        if path is None:
            self.name.show_title("What you get" if self._state in ("", "empty") else "Result")
        else:
            self.name.show_file(path)
            notes = len(self._outcome.result.warnings) if good else 0
            tabs = [("happened", "What happened") if failed else ("markdown", "Markdown")]
            if good:
                tabs.append(("check", f"To check {notes:,}" if notes else "To check"))
            tabs.append(("details", "Details"))
            keys = [key for key, _ in tabs]
            self.tabs.set_tabs(tabs, tab if tab in keys else keys[0])
        self.copy_key.set_off("" if good and not self._problem else
                              "There is no text to copy: this file could not be read." if failed else
                              "There is not enough free memory to copy this text now." if self._problem else
                              "There is no text to copy before this file is converted.")
        self._place()
        self._show_tab()

    def _place(self) -> None:
        """Positions as in the approved design; layouts cannot stand keys 2 px apart with their rings around them."""
        pad, between, low = (14, 6, 32) if self._compact else (20, 10, 34)
        left, top, right, bottom = pad, pad, self.width() - 4 - pad, self.height() - 4 - pad
        edge = right - 2
        for key in (self.text_key, self.copy_key):
            if key.isHidden():
                continue
            key.join(left=key is self.text_key, right=key is self.copy_key and not self.text_key.isHidden())
            size = key.sizeHint()
            if key.text() in ("Copied", "Done", "Failed"):  # the key keeps its size, so nothing moves under the mouse
                size.setWidth(key.width())
            box_right = FOCUS_RING_WIDTH if not key._right == 1 else 1
            key.setGeometry(edge - size.width() + box_right, top + 2 - FOCUS_RING_WIDTH, size.width(), size.height())
            edge -= size.width() - key._left - key._right + 2
        self.name.setGeometry(left, top, max(40, edge - left - (8 if self._path is not None else 0)), 40)
        y = top + 40 + between
        if not self.tabs.isHidden():
            self.tabs.setGeometry(left, y - 2, right - left, 38)
            y += 36
        end = bottom
        if not self.foot.isHidden():
            self.foot.setGeometry(left, bottom - low, right - left, low)
            end = bottom - low - between
            self._say_numbers()
        self.well.setGeometry(left, y, right - left, max(20, end - y + 2))
        self.stack.setGeometry(2, 2, self.well.width() - 4, self.well.height() - 6)

    def _say_numbers(self) -> None:
        lines, plain, letters = self._numbers
        if not self._pictures:
            text = f"{count_text(lines, 'line')}, {count_text(plain, 'character')}"
        else:
            text = f"{count_text(plain, 'character')}, {letters:,} "
            text += "in all" if len(text) + 13 > self.foot.width() // 10 else "with pictures"
        self.foot.setText(text)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._place()

    def sizeHint(self) -> QSize:
        return QSize(532, 604)

    def minimumSizeHint(self) -> QSize:
        return QSize(380, 240)

    def _key(self, text: str, icon: str, hint: str, does: Callable[[], None]) -> PixelButton:
        key = PixelButton(text, icon)
        key.setToolTip(hint)
        if self._busy:
            key.set_off(LATER)
        key.clicked.connect(does)
        return key

    def _show_tab(self) -> None:
        tab, page = self.tabs.current, self.page
        focus = self.stack.isAncestorOf(QApplication.focusWidget()) if QApplication.focusWidget() else False
        if self._path is not None and tab == "details":
            self._show_details()
            self.stack.setCurrentWidget(self.details)
        elif self._good and tab == "markdown" and not self._problem and not self._empty:
            self.stack.setCurrentWidget(self.text)
        else:
            stamp = (self._path, id(self._outcome), self._state, tab, self._problem, self._busy, self._compact,
                     self._progress if self._state == "writing" else None, tuple(self._to_check.items()) if tab == "check" else None)
            if stamp != self._filled:  # the same page keeps its place and its focus
                self._filled = stamp
                page.start()
                self._fill(page, tab)
                page.column.addStretch(1)
            self.stack.setCurrentWidget(page)
        if focus and not self.stack.isAncestorOf(QApplication.focusWidget() or self):  # the key that had it is gone
            self.tabs.setFocus(Qt.FocusReason.OtherFocusReason)

    def _show_details(self) -> None:
        rows = list(self._facts)
        if self._path is not None and "Source" not in dict(rows):
            rows.insert(0, ("Source", str(self._path)))
        rows += self._own_facts
        error = self._problem if self._problem == RESULT_GONE else self._outcome.error if self._outcome else ""
        if error and "Error" not in dict(rows):
            rows.append(("Error", error))
        self.details_text.show_rows(rows)
        self.again_key.setVisible(self._good)
        self.again_key.set_off(LATER if self._busy else "")

    def _fill(self, page: Page, tab: str) -> None:
        if self._path is None:
            self._fill_empty(page)
        elif self._failed:
            self._fill_failed(page)
        elif self._good and tab == "check":
            self._fill_check(page)
        elif self._problem:
            page.stage(Art((art.page_progress_picture(1), 0, 0)), ("This text is too large to show now.", art.STRONG_TEXT),
                       ("There is not enough free memory. Close other programs, then select the file again.", art.TEXT))
        elif self._good:
            page.stage(Art((art.page_progress_picture(1), 0, 0)), (NO_TEXT, art.TEXT))
        elif self._state == "writing":
            done, total = self._progress
            page.stage(Art((art.page_progress_picture(done / total if total else 0.5), 0, 0)), (progress_text(self._path.name, done, total), art.STRONG_TEXT),
                       ("The Markdown shows here when the file is done.", art.TEXT))
        elif self._busy:
            page.stage(Art((art.page_progress_picture(0), 0, 0)), ("This file is waiting.", art.STRONG_TEXT),
                       ("It starts when one of the others is done.", art.TEXT))
        else:
            page.stage(Art((art.page_progress_picture(0), 0, 0)), ("Not converted yet.", art.STRONG_TEXT),
                       ("Press Convert to read it here as Markdown.", art.TEXT))

    def _fill_empty(self, page: Page) -> None:
        if self._state not in ("", "empty"):
            title, text = (("No file is selected.", "Select a file in the list. Its Markdown shows here when the file is done.")
                           if self._busy else ("Nothing is converted yet.", "Press Convert. Then select a file in the list to read its Markdown here.")
                           if self._state == "waiting" else
                           ("No file is selected.", "Select a file in the list to read its Markdown here."))
            page.stage(Art((art.page_progress_picture(0), 0, 0)), (title, art.STRONG_TEXT), (text, art.TEXT))
            return
        arrow = art.paint_rectangles(14, 12, [(0, 4, 8, 4, art.DARK_TEXT), (0, 5, 9, 2, art.GOLD), (7, 1, 2, 10, art.GOLD),
                                   (9, 3, 2, 6, art.GOLD), (11, 5, 1, 2, art.GOLD)])
        page.stage(Art((art.load_picture("page"), 0, 0), (arrow, 44, 17), (art.load_picture("page_markdown"), 64, 0)), (
            "One text file per document, pictures inside." if self._compact else
            "One text file for each document. Headings, lists, tables and pictures stay.", art.TEXT))
        page.say("It looks like this:", art.MUTED_TEXT, above=6 if self._compact else 16)
        example = Text("Example of Markdown", (0, 0, 0, 0))
        Highlighter(example.document()).setParent(example.document())
        lines = EXAMPLE.split("\n")[:4 if self._compact else None]
        example.setPlainText("\n".join(lines))
        example.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        example.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        example.setFixedHeight(25 * len(lines))
        page.column.addSpacing(8)
        page.column.addWidget(example)

    def _fill_failed(self, page: Page) -> None:
        name = one_line(self._path.name)
        reason = explain_failure(self._problem or (self._outcome.error if self._outcome else ""), name)
        if self._compact:
            page.say(reason.title, art.RED)
        else:
            page.stage(Art((art.load_picture("page_torn"), 0, 0)), (reason.title, art.RED),
                       ("Its text is not here any more. The document itself was not changed." if self._problem else
                        "It could not be read. Nothing in it was changed.", art.TEXT))
        page.say("What to do", art.STRONG_TEXT, above=4 if self._compact else 15)
        for number, text in enumerate(reason.steps, 1):
            page.say(text, above=6 if number == 1 else 4, before=str(number))
        path = str(self._path)
        again = (("Enter password", "next", "Go to the field in the list")
                 if not self._problem and self._outcome and can_take_password(self._outcome.error) else
                 ("Try again", "retry", "Convert this file once more"))
        page.keys(
            self._key(*again, lambda: self.retry.emit(path)),
            self._key("Remove", "trash", "Remove this file from the list; the document stays where it is",
                      lambda: self.remove.emit(path)))

    def _fill_check(self, page: Page) -> None:
        notes = self._outcome.result.warnings
        if notes:
            page.say("The file is converted. These places are worth a look.")
            for note in notes[:SHOWN_NOTES]:
                page.say(note, above=10, before=Art((art.load_picture("seal_note"), 0, 0), top=1))
            if len(notes) > SHOWN_NOTES:
                page.say(f"… and {len(notes) - SHOWN_NOTES:,} more.", art.MUTED_TEXT, above=10)
            return
        page.say("Nothing to check in this file.")
        others = [path for path in self._to_check if path != self._path]
        if not others:
            return
        first = others[0]
        if len(others) > 1:
            text = f"{len(others):,} other files have places worth a look."
        elif self._to_check[first]:
            text = places_to_check_text(self._to_check[first], first.name)
        else:
            text = f"{one_line(first.name)} has places worth a look."
        page.say(text, above=10)

        def show() -> None:
            self._keep = "check"
            self.show_file.emit(str(first))
            self._keep = ""
            self.tabs.setFocus(Qt.FocusReason.OtherFocusReason)

        key = PixelButton("Show the next one" if len(others) > 1 else "Show it", "next")
        key.clicked.connect(show)
        page.keys(key)
