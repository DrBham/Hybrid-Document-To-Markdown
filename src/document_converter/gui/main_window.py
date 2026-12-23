"""Main PySide6 window for the document conversion workflow."""

from __future__ import annotations

import os
import re
from collections import Counter
from collections.abc import Iterable
from itertools import chain
from pathlib import Path
from time import monotonic

from PySide6.QtCore import (
    QEvent,
    QRect,
    QSize,
    QTimer,
    QMimeData,
    QObject,
    QSignalBlocker,
    QStandardPaths,
    Qt,
    QThread,
    QUrl,
    Signal,
    Slot,
)
from PySide6.QtGui import (
    QAccessible,
    QAccessibleAnnouncementEvent,
    QCloseEvent,
    QCursor,
    QDesktopServices,
    QDragEnterEvent,
    QDragMoveEvent,
    QDropEvent,
    QFontDatabase,
    QIcon,
    QKeySequence,
    QPainter,
    QColor,
    QShortcut,
)
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QComboBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QButtonGroup,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QSplitter,
    QTabWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

from .. import __version__
from ..core.models import BatchConversionResult, FileConversionOutcome
from ..core.options import ConversionOptions
from ..services.batch_converter import BatchConverter
from ..services.markdown_exporter import MarkdownExporter
from .intake import LISTED, MISSING, documents_in, summary
from .pixel_widgets import (
    MarkdownHighlighter,
    PixelBackground,
    PixelCard,
    ProgressDelegate,
    QueueTree,
    Toast,
    file_type_icon,
    pixel_icon,
    add_press_shadow,
    set_status,
)
from .theme import APP_LOGO_PATH, APP_STYLESHEET, COLORS, load_theme_fonts
from .wording import breakable, count, plain_error, tip, was_cancelled

# Base64 payloads are kept intact on Copy/Save but shortened on screen: one
# image is a single line tens of thousands of characters wide.
_DATA_URI = re.compile(r"(data:[\w.+-]+/[\w.+-]+;base64,)([A-Za-z0-9+/=]{120,})")


def compact_embedded_media(markdown: str) -> tuple[str, int]:
    """The Markdown as it is shown, and its number of embedded pictures."""
    def shorten(match: re.Match) -> str:
        size_kib = len(match.group(2)) * 3 / 4 / 1024
        return f"{match.group(1)}{match.group(2)[:24]}… [embedded image, {size_kib:.1f} KB — saved in full]"

    return _DATA_URI.subn(shorten, markdown)


FORMATS = (
    ("Text document (.txt)", (".txt",)),
    ("Word document (.docx)", (".docx", ".docm", ".dotx", ".dotm", ".doc", ".dot")),
    ("PDF document (.pdf)", (".pdf",)),
    ("PowerPoint (.pptx)", (".pptx", ".pptm", ".ppsx", ".ppsm", ".potx", ".potm", ".ppt", ".pps", ".pot")),
    ("Excel workbook (.xlsx)", (".xlsx", ".xlsm", ".xltx", ".xltm", ".xlsb", ".xls", ".xlt")),
    ("CSV data (.csv)", (".csv", ".tsv")),
    ("HTML document (.html)", (".html", ".htm", ".xhtml", ".mht", ".mhtml")),
    ("JSON data (.json)", (".json",)),
    ("XML document (.xml)", (".xml",)),
    ("OpenDocument text (.odt)", (".odt",)),
    ("OpenDocument sheet (.ods)", (".ods",)),
    ("OpenDocument slides (.odp)", (".odp",)),
    ("EPUB book (.epub)", (".epub", ".fb2")),
    ("Rich text (.rtf)", (".rtf",)),
    ("Email message (.eml)", (".eml", ".msg")),
    ("Notebook (.ipynb)", (".ipynb",)),
)
TITLE = f"Hybrid Document to Markdown {__version__}"
FORMAT_OPTIONS = (("All supported documents", tuple(extension for _, group in FORMATS for extension in group)), *FORMATS)
PREFERRED_SIZE = QSize(1280, 820)
SIDEBAR_SIZE = QSize(1190, 688)  # smallest window with the format list; 1366 x 768 screens have it
PREVIEW_CHARACTERS, PREVIEW_LINES = 200_000, 5_000  # more would freeze the window of an old computer
NO_MEMORY = "There is not enough free memory for this large result. Close other programs, then select the file again."
MOST_FILES = 10_000  # in one list; whoever drops a whole disk did not mean it


class DropZone(PixelCard):
    """Strip that takes files and folders, dropped or chosen."""

    paths_dropped = Signal(list)
    browse_requested = Signal()
    folder_requested = Signal()

    def __init__(self, parent: QWidget | None = None):
        super().__init__(parent)
        self.setObjectName("dropZone")
        self.setContentsMargins(0, 0, 0, 0)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover)
        self.setAcceptDrops(True)
        self.setAccessibleName("Document drop zone")
        self.setMinimumHeight(62)

        layout = QHBoxLayout(self)
        layout.setContentsMargins(18, 8, 12, 8)
        layout.setSpacing(12)

        # The format sidebar drives this selector, the single source of truth for the
        # browse filter and the batch type. It shows only where the sidebar does not fit.
        self.format_selector = QComboBox()
        self.format_selector.setAccessibleName("Document file type")
        self.format_selector.setToolTip(
            "Limits what the file picker shows; dropped files are detected automatically"
        )
        for label, extensions in FORMAT_OPTIONS:
            self.format_selector.addItem(label, extensions)
        self.format_selector.hide()

        self.browse_button = QPushButton("Choose files")
        self.browse_button.setIcon(pixel_icon("drop", COLORS["foreground"]))
        self.browse_button.setAccessibleName("Choose document files")
        self.browse_button.setToolTip("Choose one or more documents (Ctrl+O)")
        self.browse_button.clicked.connect(self.browse_requested)
        self.folder_button = QPushButton("Folder")
        self.folder_button.setIcon(pixel_icon("folder", COLORS["foreground"]))
        self.folder_button.setAccessibleName("Choose a folder with documents")
        self.folder_button.setToolTip("Add every document in a folder and its subfolders (Ctrl+Shift+O)")
        self.folder_button.clicked.connect(self.folder_requested)

        self.drop_hint = QLabel("Drop files or folders here, or")
        self.drop_hint.setObjectName("dropHint")
        self.setAccessibleDescription("Drop documents or folders here, or use the buttons to choose them.")

        layout.addStretch()
        layout.addWidget(self.drop_hint)
        layout.addWidget(self.format_selector)
        layout.addWidget(self.browse_button)
        layout.addWidget(self.folder_button)
        layout.addStretch()

        # Native Explorer events are delivered to the child below the cursor
        # (label, selector, or button), not necessarily to this QFrame.  Make
        # every surface inside the drop strip forward those events here while
        # keeping the rest of the application outside the drop target.
        for widget in self.findChildren(QWidget):
            widget.setAcceptDrops(True)
            widget.installEventFilter(self)

    def eventFilter(self, watched: QObject, event: QEvent) -> bool:
        event_type = event.type()
        if event_type == QEvent.Type.DragEnter:
            self.dragEnterEvent(event)
            return True
        if event_type == QEvent.Type.DragMove:
            self.dragMoveEvent(event)
            return True
        if event_type == QEvent.Type.DragLeave:
            self.dragLeaveEvent(event)
            return True
        if event_type == QEvent.Type.Drop:
            self.dropEvent(event)
            return True
        return super().eventFilter(watched, event)

    def selected_extensions(self) -> tuple[str, ...]:
        data = self.format_selector.currentData()
        return tuple(data) if data else ()

    def file_dialog_filters(self) -> list[str]:
        """One entry for each format, for the list in the file picker."""
        return [f"{label.rsplit(' (', 1)[0]} ({' '.join(f'*{extension}' for extension in extensions)})"
                for label, extensions in FORMAT_OPTIONS]

    def reset_format(self) -> None:
        self.format_selector.setCurrentIndex(0)

    def surface_color(self) -> str:
        if self.property("dragActive"):
            return COLORS["drop_active"]
        return COLORS["drop_hover"] if self.underMouse() else COLORS["drop_idle"]

    def paintEvent(self, event) -> None:  # noqa: N802 - Qt override
        """Dashed 3 px pixel border: a drop target, not another card."""
        painter = QPainter(self)
        body = self.rect()
        painter.fillRect(body, QColor(self.surface_color()))
        color = QColor(COLORS["primary" if self.property("dragActive") or self.underMouse() else "primary_dark"])
        for x in range(body.left(), body.right() + 1, 10):
            painter.fillRect(QRect(x, body.top(), 6, 3), color)
            painter.fillRect(QRect(x, body.bottom() - 2, 6, 3), color)
        for y in range(body.top(), body.bottom() + 1, 10):
            painter.fillRect(QRect(body.left(), y, 3, 6), color)
            painter.fillRect(QRect(body.right() - 2, y, 3, 6), color)
        painter.end()

    def event(self, event: QEvent) -> bool:
        if event.type() in (QEvent.Type.HoverEnter, QEvent.Type.HoverLeave):
            self.update()
        return super().event(event)

    def _set_drag_active(self, active: bool) -> None:
        self.setProperty("dragActive", active)
        self.update()

    @staticmethod
    def _local_paths(mime_data: QMimeData) -> list[str]:
        """Return decoded local files from Explorer-style URL payloads."""
        if not mime_data.hasUrls():
            return []
        return [
            url.toLocalFile()
            for url in mime_data.urls()
            if url.isLocalFile() and url.toLocalFile()
        ]

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        paths = map(Path, self._local_paths(event.mimeData()))
        if any(path.is_dir() or next(documents_in([path], Counter()), None) for path in paths):
            event.acceptProposedAction()
            self._set_drag_active(True)
        else:
            event.ignore()

    def dragMoveEvent(self, event: QDragMoveEvent) -> None:
        # Comes with every movement of the mouse, so it does not look at the files again.
        if self.property("dragActive"):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragLeaveEvent(self, event) -> None:
        self._set_drag_active(False)
        super().dragLeaveEvent(event)

    def dropEvent(self, event: QDropEvent) -> None:
        self._set_drag_active(False)
        paths = self._local_paths(event.mimeData())
        if paths:
            self.paths_dropped.emit(paths)
            event.acceptProposedAction()
        else:
            event.ignore()


class ConversionWorker(QObject):
    """Run a batch conversion outside the GUI thread."""

    finished = Signal(object)
    failed = Signal(str)
    file_started = Signal(object)
    file_done = Signal(object)
    file_progress = Signal(object, int, int)

    def __init__(self, service: BatchConverter, paths: tuple[Path, ...]):
        super().__init__()
        self._service = service
        self._paths = paths

    @Slot()
    def run(self) -> None:
        try:
            result = self._service.convert(
                self._paths, on_outcome=self.file_done.emit, on_progress=self.file_progress.emit,
                on_start=self.file_started.emit)
        except Exception as exc:
            self.failed.emit(f"{type(exc).__name__}: {exc}")
        else:
            self.finished.emit(result)


class MainWindow(QMainWindow):
    """Coordinate file selection, conversion, preview, and export."""

    def __init__(
        self,
        batch_converter: BatchConverter | None = None,
        exporter: MarkdownExporter | None = None,
    ):
        super().__init__()
        self._batch_converter = (
            batch_converter
            if batch_converter is not None
            else BatchConverter(
                options=ConversionOptions(
                    pdf_mode="images",
                    metadata_mode="omit",
                    encoding="auto",
                    text_mode="readable",
                )
            )
        )
        self._exporter = exporter if exporter is not None else MarkdownExporter()
        self._files: list[Path] = []
        self._items: dict[str, QTreeWidgetItem] = {}
        self._outcomes: dict[str, FileConversionOutcome] = {}
        self._saved: dict[str, Path] = {}
        self._icons: dict[str, QIcon] = {}  # one picture for each type, not one for each row
        self._converting: set[str] = set()
        self._batch: tuple[Path, ...] = ()
        self._incoming = None  # files that a running look through folders still brings
        self._left_out: Counter = Counter()
        self._added = self._finished = 0
        self._started = 0.0
        self._prepared = False  # a parser process waits for the first file
        self._saving = self._stopping = self._closing = False
        self._source_folder = QStandardPaths.writableLocation(QStandardPaths.StandardLocation.DocumentsLocation)
        self._thread: QThread | None = None
        self._worker: ConversionWorker | None = None

        self.setWindowTitle(TITLE)
        if APP_LOGO_PATH.exists():
            self.setWindowIcon(QIcon(str(APP_LOGO_PATH)))
        room = self.screen().availableSize() - QSize(16, 40)
        # A 1024 x 600 screen without title and task bar; with large scaling even less, and then it scrolls.
        self.setMinimumSize(QSize(1000, 530).boundedTo(room))
        self.resize(PREFERRED_SIZE.boundedTo(room))
        load_theme_fonts()
        self.setStyleSheet(APP_STYLESHEET)
        self._build_ui()
        self._configure_interaction_cursors()
        self._connect_signals()
        self._update_actions()
        self.drop_zone.browse_button.setFocus()

    def _build_ui(self) -> None:
        root = PixelBackground()
        root.setObjectName("appRoot")
        scroll = QScrollArea()
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setWidgetResizable(True)
        scroll.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        scroll.setWidget(root)
        self.setCentralWidget(scroll)

        page = QVBoxLayout(root)
        page.setContentsMargins(20, 10, 20, 8)
        page.setSpacing(14)
        self.header = self._build_header()
        page.addWidget(self.header)

        self.error_bar = QFrame()
        self.error_bar.setObjectName("errorBar")
        bar = QHBoxLayout(self.error_bar)
        bar.setContentsMargins(14, 4, 10, 6)
        bar.setSpacing(12)
        self.error_banner = QLabel()
        self.error_banner.setObjectName("errorBanner")
        self.error_banner.setTextFormat(Qt.TextFormat.PlainText)
        self.error_banner.setWordWrap(True)
        self.error_banner.setAccessibleName("Problem")
        self.failed_button = QPushButton("Show failed")
        self.failed_button.setToolTip("Go to the next file that failed and read why")
        self.failed_button.clicked.connect(self._show_next_failure)
        self.dismiss_button = QPushButton("Close")
        self.dismiss_button.setAccessibleName("Close this message")
        self.dismiss_button.setToolTip("Close this message (Esc)")
        self.dismiss_button.clicked.connect(self._hide_error)
        bar.addWidget(self.error_banner, stretch=1)
        bar.addWidget(self.failed_button)
        bar.addWidget(self.dismiss_button)
        self.error_bar.hide()
        page.addWidget(self.error_bar)

        body = QHBoxLayout()
        body.setSpacing(16)
        self.format_sidebar = self._build_format_sidebar()
        body.addWidget(self.format_sidebar)
        splitter = QSplitter(Qt.Orientation.Horizontal)
        splitter.setChildrenCollapsible(False)
        splitter.addWidget(self._build_queue_card())
        splitter.addWidget(self._build_preview_panel())
        splitter.setStretchFactor(0, 5)
        splitter.setStretchFactor(1, 4)
        splitter.setSizes([640, 400])
        body.addWidget(splitter, stretch=1)
        page.addLayout(body, stretch=1)

        self.statusBar().showMessage("Ready. Files are converted on this computer; nothing is uploaded.")
        # Over the queue, where it never hides the output folder or Save.
        self.toast = Toast(self.file_tree)

        self._pulse = QTimer(self)
        self._pulse.setInterval(90)
        self._pulse.timeout.connect(self._advance_pulse)

        self._intake = QTimer(self)
        self._intake.setSingleShot(True)
        self._intake.timeout.connect(self._take_incoming)

        # A child timer dies with the window; a pending static singleShot
        # holding a Python callback crashed the process on exit.
        self._copy_reset = QTimer(self)
        self._copy_reset.setSingleShot(True)
        self._copy_reset.setInterval(1500)
        self._copy_reset.timeout.connect(self._restore_copy_button)

    def _build_header(self) -> QWidget:
        header = PixelCard()
        header.setObjectName("headerCard")
        layout = QHBoxLayout(header)
        layout.setContentsMargins(22, 10, 18, 12)
        layout.setSpacing(0)

        title_stack = QVBoxLayout()
        title_stack.setSpacing(4)
        title = QLabel("Hybrid Document to Markdown")
        title.setObjectName("appTitle")
        self.subtitle = QLabel(
            "Convert local documents, review the Markdown, then save it."
        )
        self.subtitle.setObjectName("mutedText")
        title_stack.addWidget(title)
        title_stack.addWidget(self.subtitle)
        layout.addLayout(title_stack)
        layout.addStretch()

        self.stat_labels: dict[str, QLabel] = {}
        for key, caption, color in (
            ("files", "files", COLORS["foreground"]),
            ("converted", "converted", COLORS["success_text"]),
            ("warnings", "warnings", COLORS["warning_chip"]),
            ("saved", "saved", COLORS["success"]),
        ):
            block = QWidget()
            block.setObjectName("statBlock")
            stack = QVBoxLayout(block)
            stack.setContentsMargins(16, 0, 16, 0)
            stack.setSpacing(2)
            number = QLabel("0")
            number.setObjectName("statNumber")
            number.setStyleSheet(f"color: {color};")
            number.setAlignment(Qt.AlignmentFlag.AlignRight)
            label = QLabel(caption)
            label.setObjectName("mutedText")
            label.setAlignment(Qt.AlignmentFlag.AlignRight)
            stack.addWidget(number)
            stack.addWidget(label)
            block.setAccessibleName(f"{caption}: 0")
            self.stat_labels[key] = number
            layout.addWidget(block)
        return header

    def _build_format_sidebar(self) -> QWidget:
        card = PixelCard()
        card.setFixedWidth(172)
        layout = QVBoxLayout(card)
        layout.setContentsMargins(12, 14, 12, 14)
        layout.setSpacing(0)
        title = QLabel("Formats")
        title.setObjectName("sectionTitle")
        layout.addWidget(title)
        layout.addSpacing(6)

        self.format_buttons = QButtonGroup(self)
        self.format_buttons.setExclusive(True)
        for index, (label, extensions) in enumerate(FORMAT_OPTIONS):
            button = QPushButton()
            button.setObjectName("formatButton")
            button.setCheckable(True)
            button.setIcon(file_type_icon(extensions[0]) if index else pixel_icon("copy", COLORS["primary"]))
            button.setIconSize(QSize(28, 28))
            # An error banner takes its height from these rows on a small screen.
            button.setSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Preferred)
            button.setToolTip(f"Show only these in the file picker: {', '.join(extensions)}" if index
                              else "Show every supported document in the file picker")
            button.setAccessibleName(label)
            self.format_buttons.addButton(button, index)
            layout.addWidget(button)
        self.format_buttons.button(0).setChecked(True)
        layout.addStretch()
        return card

    def _build_queue_card(self) -> QWidget:
        card = PixelCard()
        layout = QVBoxLayout(card)
        layout.setContentsMargins(18, 14, 18, 16)
        layout.setSpacing(10)

        title_row = QHBoxLayout()
        title = QLabel("Quest log")
        title.setObjectName("sectionTitle")
        self.summary_label = QLabel("0 files selected")
        self.summary_label.setObjectName("summaryLabel")
        title_row.addWidget(title)
        title_row.addSpacing(10)
        title_row.addWidget(self.summary_label)
        title_row.addStretch()
        layout.addLayout(title_row)

        self.drop_zone = DropZone()
        layout.addWidget(self.drop_zone)

        self.file_tree = QueueTree()
        self.file_tree.setAccessibleName("Selected document list")
        self.file_tree.setHeaderLabels(["File", "Type", "Size", "Status", "Progress"])
        self.file_tree.setRootIsDecorated(False)
        self.file_tree.setUniformRowHeights(True)
        self.file_tree.setIconSize(QSize(28, 28))
        self.file_tree.setSelectionMode(
            QAbstractItemView.SelectionMode.ExtendedSelection
        )
        self.file_tree.setMinimumHeight(180)
        self.file_tree.setHorizontalScrollMode(
            QAbstractItemView.ScrollMode.ScrollPerPixel
        )
        self.file_tree.setVerticalScrollMode(
            QAbstractItemView.ScrollMode.ScrollPerPixel
        )
        self.file_tree.setHorizontalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAsNeeded
        )
        self.file_tree.setVerticalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAsNeeded
        )
        self._progress_delegate = ProgressDelegate(self.file_tree)
        self.file_tree.setItemDelegateForColumn(4, self._progress_delegate)
        header = self.file_tree.header()
        # The name column absorbs spare width so the status tag stays readable;
        # the full path remains in the name tooltip.
        header.setStretchLastSection(False)
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        # Fixed widths for "1,023.9 KB" and "Converted with warnings", the widest texts there are:
        # measuring every row again at each change froze a list of 2,000 files.
        for column, width in ((2, 100), (3, 206), (4, 96)):
            header.setSectionResizeMode(column, QHeaderView.ResizeMode.Fixed)
            header.resizeSection(column, width)
        header.setMinimumSectionSize(72)
        # The row icon already shows the type; the column stays for the data model.
        self.file_tree.setColumnHidden(1, True)
        layout.addWidget(self.file_tree, stretch=1)

        action_row = QHBoxLayout()
        action_row.setSpacing(10)
        self.remove_button = QPushButton("Remove")
        self.remove_button.setIcon(pixel_icon("trash", COLORS["foreground"]))
        self.remove_button.setToolTip("Remove the selected files from the list (Delete); the documents stay where they are")
        self.clear_button = QPushButton("Clear all")
        self.clear_button.setIcon(pixel_icon("clear", COLORS["foreground"]))
        self.clear_button.setToolTip("Empty the list; the documents stay where they are")
        self.cancel_button = QPushButton("Cancel")
        self.cancel_button.setToolTip("Stop now; finished files are kept, and Convert goes on with the rest")
        self.cancel_button.clicked.connect(self._cancel_pressed)
        self.cancel_button.hide()
        self.convert_button = QPushButton("Convert files")
        self.convert_button.setObjectName("primaryButton")
        self.convert_button.setIcon(pixel_icon("convert", COLORS["ink"]))
        self.convert_button.setToolTip("Convert the files in the list on this computer (Ctrl+Enter)")
        action_row.addWidget(self.remove_button)
        action_row.addWidget(self.clear_button)
        action_row.addStretch()
        action_row.addWidget(self.cancel_button)
        action_row.addWidget(self.convert_button)
        layout.addLayout(action_row)
        return card

    def _build_preview_panel(self) -> QWidget:
        card = PixelCard()
        card.setMinimumWidth(400)
        layout = QVBoxLayout(card)
        layout.setContentsMargins(18, 14, 18, 16)
        layout.setSpacing(10)

        self.preview_file = QLabel("Result")
        self.preview_file.setObjectName("previewFile")
        self.preview_file.setWordWrap(True)
        self.preview_file.setMinimumWidth(0)
        self.preview_file.setSizePolicy(
            QSizePolicy.Policy.Ignored,
            QSizePolicy.Policy.Preferred,
        )
        self.preview_file.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse
        )

        self.copy_button = QPushButton("Copy")
        self.copy_button.setIcon(pixel_icon("copy", COLORS["foreground"]))
        self.copy_button.setAccessibleName("Copy Markdown preview")
        self.copy_button.setToolTip("Copy the whole Markdown of this file")

        self.preview = QPlainTextEdit()
        self.preview.setReadOnly(True)
        self.preview.setPlaceholderText(
            "The Markdown appears here.\n\n"
            "1. Add documents or a folder.\n2. Press Convert files.\n"
            "3. Select a file in the list to read its result, then save."
        )
        self.preview.setAccessibleName("Markdown preview")
        # Wrapping is visual only; the saved Markdown keeps its own line breaks.
        self.preview.setLineWrapMode(QPlainTextEdit.LineWrapMode.WidgetWidth)
        self.preview.setHorizontalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAsNeeded
        )
        self.preview.setVerticalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAsNeeded
        )
        self.preview.setFont(
            QFontDatabase.systemFont(QFontDatabase.SystemFont.FixedFont)
        )
        self._highlighter = MarkdownHighlighter(self.preview.document())

        self.warnings_view = QPlainTextEdit()
        self.warnings_view.setReadOnly(True)
        self.warnings_view.setAccessibleName("Conversion warnings")
        self.details_view = QPlainTextEdit()
        self.details_view.setReadOnly(True)
        self.details_view.setAccessibleName("Conversion details")

        for view in (self.preview, self.warnings_view, self.details_view):
            view.setMinimumHeight(48)
            view.setTextInteractionFlags(
                Qt.TextInteractionFlag.TextSelectableByMouse | Qt.TextInteractionFlag.TextSelectableByKeyboard)
        self.preview_tabs = QTabWidget()
        self.preview_tabs.setDocumentMode(True)
        self.preview_tabs.addTab(self.preview, "Markdown")
        self.preview_tabs.addTab(self.warnings_view, "Warnings")
        self.preview_tabs.addTab(self.details_view, "Details")

        self.preview_summary = QLabel("Nothing converted yet")
        self.preview_summary.setObjectName("summaryLabel")
        self.preview_summary.setWordWrap(True)
        self.warnings_button = QPushButton()
        self.warnings_button.setObjectName("warningChip")
        self.warnings_button.setAccessibleName("Show conversion warnings")
        self.warnings_button.setToolTip(
            "The file converted; these notes point to parts worth a quick check"
        )
        self.warnings_button.clicked.connect(self._show_warnings)
        self.warnings_button.hide()
        self._preview_warnings: tuple[str, ...] = ()
        # Beside the texts, not in a row of their own: a small screen needs that height for the Markdown.
        name_row = QHBoxLayout()
        name_row.addWidget(self.preview_file, stretch=1)
        name_row.addWidget(self.copy_button, alignment=Qt.AlignmentFlag.AlignTop)
        facts_row = QHBoxLayout()
        facts_row.addWidget(self.preview_summary, stretch=1)
        facts_row.addWidget(self.warnings_button)

        self.media_helper = QLabel(
            "Pictures are stored automatically inside the Markdown file (as Base64). Everything stays on this computer; nothing is uploaded."
        )
        self.media_helper.setObjectName("mediaHelper")
        self.media_helper.setAccessibleName(
            "Automatic single-file image embedding information"
        )
        self.media_helper.setWordWrap(True)
        output_row = QHBoxLayout()
        self.output_path = QLineEdit(self._default_output_directory())
        self.output_path.setReadOnly(True)
        self.output_path.setAccessibleName("Markdown output directory")
        self.choose_output_button = QPushButton("Change")
        self.choose_output_button.setIcon(pixel_icon("folder", COLORS["foreground"]))
        self.choose_output_button.setToolTip("Choose where Markdown files are saved")
        self.choose_output_button.setAccessibleName("Change the output folder")
        output_row.addWidget(self.output_path, stretch=1)
        output_row.addWidget(self.choose_output_button)

        self.export_button = QPushButton("Save Markdown")
        self.export_button.setObjectName("accentButton")
        self.export_button.setIcon(pixel_icon("save", COLORS["ink"]))
        self.export_button.setAccessibleName("Save converted Markdown files")
        self.export_button.setToolTip(
            "Save every converted file as Markdown in the folder above (Ctrl+S)"
        )
        self.open_folder_button = QPushButton("Open folder")
        self.open_folder_button.setIcon(pixel_icon("folder", COLORS["foreground"]))
        self.open_folder_button.setToolTip("Show the saved files in Windows Explorer")
        self.open_folder_button.hide()
        save_row = QHBoxLayout()
        save_row.addWidget(self.export_button, stretch=1)
        save_row.addWidget(self.open_folder_button)

        layout.addLayout(name_row)
        layout.addLayout(facts_row)
        layout.addWidget(self.preview_tabs, stretch=1)
        layout.addWidget(self.media_helper)
        layout.addLayout(output_row)
        layout.addLayout(save_row)
        self._show_output_folder(self._default_output_directory())
        return card

    def _connect_signals(self) -> None:
        self.drop_zone.browse_requested.connect(self._choose_files)
        self.drop_zone.folder_requested.connect(self._choose_folder)
        self.drop_zone.paths_dropped.connect(self.add_files)
        self.remove_button.clicked.connect(self._remove_selected)
        self.clear_button.clicked.connect(self._clear_files)
        self.choose_output_button.clicked.connect(self._choose_output_directory)
        self.convert_button.clicked.connect(self._start_conversion)
        self.export_button.clicked.connect(self._export_successful)
        self.copy_button.clicked.connect(self._copy_preview)
        self.file_tree.itemSelectionChanged.connect(self._show_selected_preview)
        self.file_tree.itemActivated.connect(self._read_result)
        self.open_folder_button.clicked.connect(self._open_output_folder)
        for keys, action in (("Ctrl+O", self._choose_files), ("Ctrl+Shift+O", self._choose_folder),
                             ("Ctrl+Return", self._start_conversion), ("Ctrl+Enter", self._start_conversion),
                             ("Ctrl+S", self._export_successful), ("Esc", self._hide_error)):
            QShortcut(QKeySequence(keys), self, activated=action)
        QShortcut(QKeySequence("Delete"), self.file_tree, activated=self._remove_selected,
                  context=Qt.ShortcutContext.WidgetShortcut)
        self.format_buttons.idClicked.connect(self.drop_zone.format_selector.setCurrentIndex)
        self.drop_zone.format_selector.currentIndexChanged.connect(self._sync_format_buttons)

    @Slot(int)
    def _sync_format_buttons(self, index: int) -> None:
        # The combo box emits -1 while it is being destroyed with the window.
        if index < 0:
            return
        self.format_buttons.button(index).setChecked(True)
        self._update_actions()

    def _configure_interaction_cursors(self) -> None:
        pointer = QCursor(Qt.CursorShape.PointingHandCursor)
        for button in self.findChildren(QPushButton):
            button.setCursor(pointer)
            button.setAutoDefault(True)  # Enter presses the focused button, not only Space
            if button.objectName() != "formatButton":
                add_press_shadow(button, 2 if button is self.warnings_button else 4)
        for combo_box in self.findChildren(QComboBox):
            combo_box.setCursor(pointer)
        self.file_tree.viewport().setCursor(pointer)

    def _path_key(self, path: Path) -> str:
        """One key for each file as Windows tells files apart; ``casefold`` would take ß for ss."""
        key = os.path.normcase(path)
        return key if key in self._items else os.path.normcase(path.resolve())

    def _say(self, message: str) -> None:
        """Show a message until the next one, and let a screen reader speak it."""
        self.statusBar().showMessage(message)
        if QAccessible.isActive():
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, message))

    def _ask(self, title: str, text: str, *answers: str, enter: int = 0) -> int:
        """The number of the answer; Enter means the one at ``enter``, Esc the last one."""
        box = QMessageBox(QMessageBox.Icon.Question, title, breakable(text), parent=self)
        box.setTextFormat(Qt.TextFormat.PlainText)
        buttons = [box.addButton(answer, QMessageBox.ButtonRole.ActionRole) for answer in answers]
        box.setDefaultButton(buttons[enter])
        box.setEscapeButton(buttons[-1])
        box.exec()
        return buttons.index(box.clickedButton()) if box.clickedButton() in buttons else len(buttons) - 1

    @staticmethod
    def _format_size(size: int) -> str:
        if size < 1024:
            return f"{size} B"
        if size < 1024 * 1024:
            return f"{size / 1024:,.1f} KB"
        return f"{size / (1024 * 1024):,.1f} MB"

    @staticmethod
    def _default_output_directory() -> str:
        documents = QStandardPaths.writableLocation(
            QStandardPaths.StandardLocation.DocumentsLocation
        )
        base = Path(documents) if documents else Path.home()
        return str(base / "Markdown Output")

    @Slot()
    def _choose_files(self) -> None:
        filters = self.drop_zone.file_dialog_filters()
        paths, _ = QFileDialog.getOpenFileNames(
            self,
            "Choose documents",
            self._source_folder,
            ";;".join(filters),
            filters[self.drop_zone.format_selector.currentIndex()],
            QFileDialog.Option.HideNameFilterDetails,
        )
        if paths:
            self._source_folder = str(Path(paths[0]).parent)
            self.add_files(paths)

    @Slot()
    def _choose_folder(self) -> None:
        folder = QFileDialog.getExistingDirectory(self, "Choose a folder with documents", self._source_folder)
        if folder:
            self._source_folder = folder
            self.add_files([folder])

    @Slot(list)
    def add_files(self, raw_paths: Iterable[str | Path]) -> None:
        """Add documents and those inside folders; the rest of a large folder follows bit by bit."""
        found = documents_in([Path(path) for path in raw_paths], self._left_out)
        if self._incoming is not None:
            self._incoming = chain(self._incoming, found)
            return
        self._left_out.clear()
        self._added = 0
        self._incoming = found
        self._take_incoming()

    @Slot()
    def _take_incoming(self) -> None:
        if self._incoming is None:  # the list was cleared in the meantime
            return
        found, until = [], monotonic() + 0.05
        for path in self._incoming:
            if path is not None:
                found.append(path)
            if len(self._files) + len(found) >= MOST_FILES or monotonic() > until:
                break
        else:
            self._incoming = None
        self._append_rows(found)
        full = self._incoming is not None and len(self._files) >= MOST_FILES
        if self._incoming is not None and not full:
            self.statusBar().showMessage(f"Looking for documents… {count(self._added, 'file')} so far. Clear all stops it.")
            self._intake.start()
            return
        self._incoming = None
        self._report_added(full)

    def _append_rows(self, paths: Iterable[Path]) -> None:
        items = []
        for path in paths:
            try:
                resolved = path.resolve()
                size = resolved.stat().st_size
            except OSError:
                self._left_out[MISSING] += 1
                continue
            key, suffix = os.path.normcase(resolved), resolved.suffix.lower()
            if key in self._items:
                self._left_out[LISTED] += 1
                continue
            if suffix not in self._icons:
                self._icons[suffix] = file_type_icon(suffix)
            item = QTreeWidgetItem([resolved.name, suffix[1:].upper(), self._format_size(size), "Pending"])
            set_status(item, "Pending")
            item.setIcon(0, self._icons[suffix])
            item.setData(0, Qt.ItemDataRole.UserRole, str(resolved))
            item.setToolTip(0, tip(str(resolved)))
            items.append(item)
            self._files.append(resolved)
            self._items[key] = item
        if not items:
            return
        self.file_tree.addTopLevelItems(items)
        self._added += len(items)
        if not self._prepared and self._thread is None:
            self._prepared = True
            self._batch_converter.prepare(self._files[-len(items)].suffix)
        self._update_actions()

    def _report_added(self, full: bool) -> None:
        left_out = summary(self._left_out)
        if self._added:
            self._hide_error()
            message = f"Added {count(self._added, 'file')}." + (f" {left_out}." if left_out else "")
            if full:
                message += f" The list is full: it takes {MOST_FILES:,} files."
            self._say(message)
        elif full:
            self._show_error(f"The list is full: it takes {MOST_FILES:,} files. Convert and save these, then clear the list.")
        elif set(+self._left_out) == {LISTED}:
            self._say("Those files are already in the list.")
        else:
            self._show_error(
                f"No document was added. {left_out + '. ' if left_out else ''}The app reads Word, Excel, PowerPoint, PDF, "
                "OpenDocument, web, e-mail, e-book, text and picture files."
            )

    @Slot()
    def _read_result(self) -> None:
        """Enter on a row goes on to its text."""
        self.preview_tabs.currentWidget().setFocus()

    def _shown_item(self) -> QTreeWidgetItem | None:
        """The selected row whose result is on the right."""
        current = self.file_tree.currentItem()
        if current is not None and current.isSelected():
            return current
        return next(iter(self.file_tree.selectedItems()), None)

    @staticmethod
    def _item_path(item: QTreeWidgetItem) -> Path:
        return Path(item.data(0, Qt.ItemDataRole.UserRole))

    @Slot()
    def _remove_selected(self) -> None:
        selected = self.file_tree.selectedItems()
        if not selected or self._busy():
            return
        keys = {self._path_key(self._item_path(item)) for item in selected}
        row = min(self.file_tree.indexOfTopLevelItem(item) for item in selected)
        with QSignalBlocker(self.file_tree):  # or each removed row would show the result of the next one
            for key in keys:
                del self._items[key]
                self._outcomes.pop(key, None)
                self._saved.pop(key, None)
            # All out and the others in again: taking thousands of rows one by one froze the window.
            self.file_tree.invisibleRootItem().takeChildren()
            self.file_tree.addTopLevelItems(list(self._items.values()))
            self._files = [path for path in self._files if os.path.normcase(path) not in keys]
            self.file_tree.clearSelection()
            if self._files:
                self.file_tree.setCurrentItem(self.file_tree.topLevelItem(min(row, len(self._files) - 1)))
        if self._files:
            self._show_selected_preview()
        else:
            self._reset_preview()
        if not self._failed_rows() and not self.failed_button.isHidden():
            self._hide_error()  # it was about files that are gone
        self._say(f"Removed {count(len(keys), 'file')} from the list.")
        self._update_actions()

    @Slot()
    def _clear_files(self) -> None:
        if self._busy():
            return
        unsaved = self._unsaved()
        if unsaved and self._ask(
            "Clear the list?",
            f"{count(unsaved, 'converted file')} not saved yet. The results are lost when you clear the list; "
            "the documents stay where they are.",
            "Clear the list", "Go back", enter=1,
        ):
            return
        self._incoming = None
        with QSignalBlocker(self.file_tree):
            self.file_tree.clear()
        self._files.clear()
        self._items.clear()
        self._outcomes.clear()
        self._saved.clear()
        self._prepared = False
        self.drop_zone.reset_format()
        self._hide_error()
        self._reset_preview()
        self._say("The list is empty.")
        self._update_actions()

    def _unsaved(self) -> int:
        return sum(outcome.succeeded and key not in self._saved for key, outcome in self._outcomes.items())

    @Slot()
    def _choose_output_directory(self) -> None:
        directory = QFileDialog.getExistingDirectory(
            self,
            "Choose Markdown output folder",
            self.output_path.text(),
        )
        if directory:
            self._show_output_folder(str(Path(directory)))

    def _show_output_folder(self, folder: str) -> None:
        self.output_path.setText(folder)
        self.output_path.setCursorPosition(0)
        self.output_path.setToolTip(tip(folder))

    @Slot()
    def _open_output_folder(self) -> None:
        """The folder of the selected file, or of the last one; another folder may be chosen by now."""
        shown = self._shown_item()
        key = self._path_key(self._item_path(shown)) if shown is not None else None
        folder = self._saved.get(key, next(reversed(self._saved.values()))).parent
        if not folder.is_dir() or not QDesktopServices.openUrl(QUrl.fromLocalFile(str(folder))):
            self._show_error(f"The folder {folder} could not be opened. Choose another one with Change, then save again.")

    def _busy(self) -> bool:
        return self._saving or self._thread is not None

    def _unfinished(self) -> list[Path]:
        """The files without a result: new ones, failed ones and those that were stopped."""
        without = {key for key in self._items if not (key in self._outcomes and self._outcomes[key].succeeded)}
        return [path for path in self._files if self._path_key(path) in without]

    @Slot()
    def _start_conversion(self) -> None:
        if not self._files or self._busy():
            return

        self._hide_error()
        self._batch = tuple(self._unfinished() or self._files)
        self._finished = 0
        self._stopping = False
        for path in self._batch:
            key = self._path_key(path)
            self._outcomes.pop(key, None)
            self._saved.pop(key, None)
            item = self._items[key]
            set_status(item, "Pending")
            item.setToolTip(3, "")
            item.setData(4, Qt.ItemDataRole.UserRole, None)
            item.setData(4, Qt.ItemDataRole.AccessibleTextRole, None)
        self._say(f"Converting {count(len(self._batch), 'file')} on this computer…")

        self._thread = QThread(self)
        self._batch_converter.reset_cancellation()
        self._worker = ConversionWorker(self._batch_converter, self._batch)
        self._worker.moveToThread(self._thread)
        self._thread.started.connect(self._worker.run)
        self._worker.finished.connect(self._conversion_finished)
        self._worker.failed.connect(self._conversion_failed)
        self._worker.file_started.connect(self._file_started)
        self._worker.file_done.connect(self._file_converted)
        self._worker.file_progress.connect(self._show_progress)
        self._worker.finished.connect(self._thread.quit)
        self._worker.failed.connect(self._thread.quit)
        self._worker.finished.connect(self._worker.deleteLater)
        self._worker.failed.connect(self._worker.deleteLater)
        self._thread.finished.connect(self._thread_finished)
        self._pulse.start()
        self._started = monotonic()
        # The button goes grey: a second press of the same key must not reach Cancel.
        self.file_tree.setFocus()
        self._show_selected_preview()
        self._update_actions()
        self._fit_window()
        self._thread.start()

    @Slot()
    def _cancel_pressed(self) -> None:
        # Cancel can appear under the mouse in the middle of a double click on Convert.
        if self._saving or monotonic() - self._started > QApplication.doubleClickInterval() / 1000:
            self._cancel()

    def _cancel(self) -> None:
        self._stopping = True
        if self._thread is not None:
            self._batch_converter.cancel()
        self._update_actions()

    @Slot(object)
    def _conversion_finished(self, batch: BatchConversionResult) -> None:
        for outcome in batch.outcomes:
            key = self._path_key(outcome.source_path)
            if key in self._items and self._outcomes.get(key) is not outcome:
                self._outcomes[key] = outcome
                self._show_outcome_status(outcome)

        succeeded = len(batch.successful)
        stopped = sum(was_cancelled(outcome.error) for outcome in batch.outcomes)
        failures = [outcome for outcome in batch.failed if not was_cancelled(outcome.error)]
        if len(failures) == 1:
            self._show_error(
                f"{failures[0].source_path.name} could not be converted. {plain_error(failures[0].error)}", failed=True)
        elif failures:
            self._show_error(
                f"{len(failures):,} of {count(len(batch.outcomes), 'file')} could not be converted. "
                "Press Show failed to see which and why.", failed=True)

        shown = self._shown_item()
        if shown is None or self._path_key(self._item_path(shown)) not in self._outcomes:
            first = next(iter(batch.successful or failures), None)
            if first is not None:
                self.file_tree.setCurrentItem(self._items[self._path_key(first.source_path)])
        self._show_selected_preview()

        parts = [f"{number:,} {word}" for number, word in
                 ((succeeded, "converted"), (len(failures), "failed"), (stopped, "stopped")) if number]
        self._say(("Stopped: " if stopped else "Finished: ") + ", ".join(parts) + ".")
        if succeeded:
            self.toast.show_message(f"Converted {count(succeeded, 'file')} — ready to save")
        QApplication.alert(self)  # blinks in the task bar when another window is in front
        self._update_actions()

    def _show_outcome_status(self, outcome: FileConversionOutcome) -> None:
        item = self._items[self._path_key(outcome.source_path)]
        if outcome.succeeded:
            set_status(item, "Converted with warnings" if outcome.result.warnings else "Converted")
            item.setToolTip(3, tip(
                "Converted. Notes worth a quick check (not errors):\n"
                + "\n".join(outcome.result.warnings)
            ) if outcome.result.warnings else "")
        else:
            set_status(item, "Cancelled" if was_cancelled(outcome.error) else "Failed")
            item.setToolTip(3, tip(plain_error(outcome.error)))

    @Slot(object)
    def _file_converted(self, outcome: FileConversionOutcome) -> None:
        """Show each file's result while the rest of the batch runs."""
        key = self._path_key(outcome.source_path)
        if key not in self._items:
            return
        self._converting.discard(key)
        self._outcomes[key] = outcome
        self._show_outcome_status(outcome)
        self._finished += 1
        if len(self._batch) > 1:
            self.setWindowTitle(f"{self._finished:,} of {len(self._batch):,} · {TITLE}")
        if self._items[key] is self._shown_item():
            self._show_selected_preview()
        self._update_actions()

    @Slot(object)
    def _file_started(self, path: Path) -> None:
        key = self._path_key(path)
        if key in self._items:
            self._converting.add(key)
            set_status(self._items[key], "Converting")
            self._show_step(path)

    @Slot(object, int, int)
    def _show_progress(self, path: Path, done: int, total: int) -> None:
        """Follow the pages, slides or sheets inside the file being converted."""
        item = self._items.get(self._path_key(path))
        if item is None or not total:
            return
        item.setData(4, Qt.ItemDataRole.UserRole, min(done / total, 1.0))
        item.setData(4, Qt.ItemDataRole.AccessibleTextRole, f"{done} of {total}")
        self._show_step(path, f" — part {done} of {total}")

    def _show_step(self, path: Path, part: str = "") -> None:
        batch = f"{self._finished:,} of {len(self._batch):,} done · " if len(self._batch) > 1 else ""
        self.statusBar().showMessage(f"{batch}Converting {path.name}{part}")

    @Slot()
    def _advance_pulse(self) -> None:
        self._progress_delegate.phase += 1
        for key in self._converting:  # only the cells that move
            self.file_tree.viewport().update(self.file_tree.visualRect(self.file_tree.indexFromItem(self._items[key], 4)))

    @Slot(str)
    def _conversion_failed(self, message: str) -> None:
        for path in self._batch or self._files:
            key = self._path_key(path)
            if key not in self._outcomes:  # what file_done reported stays
                self._outcomes[key] = FileConversionOutcome(path, error=message)
                self._show_outcome_status(self._outcomes[key])
        self._show_error(
            f"The conversion stopped: {plain_error(message)} Finished files are kept; try the others again.", failed=True)
        self._say("The conversion stopped because of an error.")

    @Slot()
    def _thread_finished(self) -> None:
        if self._thread is not None:
            self._thread.deleteLater()
        self._thread = None
        self._worker = None
        self._pulse.stop()
        self._converting.clear()
        self._prepared = False  # the batch ended its parser processes
        self.setWindowTitle(TITLE)
        self._update_actions()
        self._fit_window()
        if self._closing:
            self.close()

    def _failed_rows(self) -> list[int]:
        return [row for row in range(len(self._files))
                if self.file_tree.topLevelItem(row).text(3) in ("Failed", "Save failed")]

    @Slot()
    def _show_next_failure(self) -> None:
        """Select the next failed row, starting again at the top after the last one."""
        failed = self._failed_rows()
        if not failed:
            return
        shown = self._shown_item()
        now = self.file_tree.indexOfTopLevelItem(shown) if shown is not None else -1
        item = self.file_tree.topLevelItem(next((row for row in failed if row > now), failed[0]))
        self.file_tree.setCurrentItem(item)
        self.file_tree.scrollToItem(item)
        self.preview_tabs.setCurrentWidget(self.preview)

    @Slot()
    def _show_selected_preview(self) -> None:
        item = self._shown_item()
        if item is None:
            return
        path = self._item_path(item)
        outcome = self._outcomes.get(self._path_key(path))
        if outcome is not None:
            self._display_outcome(outcome)
        else:
            self._set_preview_filename(path)
            self.preview.clear()
            self.preview_summary.setText("Converting…" if item.text(3) == "Converting" else "Not converted yet")
            self._set_preview_warnings(())
            self._set_preview_details(path)
        self.copy_button.setEnabled(bool(self.preview.toPlainText()))

    def _markdown(self, outcome: FileConversionOutcome) -> str | None:
        """The result; None when Windows or a cleaner has emptied the temporary folder."""
        try:
            return outcome.result.markdown
        except OSError:
            key = self._path_key(outcome.source_path)
            self._outcomes[key] = FileConversionOutcome(
                outcome.source_path, error="The result is gone from the temporary folder. Convert this file again.")
            self._show_outcome_status(self._outcomes[key])
            self._update_actions()
            return None
        except MemoryError:  # the result itself is still there
            self._show_error(NO_MEMORY)
            return None

    def _display_outcome(self, outcome: FileConversionOutcome) -> None:
        self._set_preview_filename(outcome.source_path)
        markdown = self._markdown(outcome) if outcome.succeeded else None  # read once: a large one comes from the disk
        if markdown is not None:
            whole, pictures = compact_embedded_media(markdown)
            shown = whole[:PREVIEW_CHARACTERS]
            if shown.count("\n") > PREVIEW_LINES:
                shown = "\n".join(shown.split("\n", PREVIEW_LINES)[:PREVIEW_LINES])
            self.preview.setPlainText(shown)
            lines, characters = markdown.count("\n") + 1, len(markdown)
            facts = [
                ("Lines", f"{lines:,}"),
                ("Characters", f"{characters:,}"),
                ("Pictures", f"{pictures:,} inside the Markdown"),
                ("Warnings", str(len(outcome.result.warnings))),
            ]
            self.preview_summary.setText(
                f"{count(lines, 'line')} · {count(characters, 'character')}" if markdown.strip()
                else "Converted, but the document holds no text")
            if len(shown) < len(whole):
                self.preview_summary.setText("Preview shortened: this is the beginning. Copy and Save take everything.")
            item = self._items.get(self._path_key(outcome.source_path))
            if item is not None and item.text(3) == "Save failed":
                self.preview_summary.setText(breakable(f"Not saved. {item.data(3, Qt.ItemDataRole.UserRole)}"))
            self._set_preview_warnings(outcome.result.warnings)
        else:
            error = self._outcomes.get(self._path_key(outcome.source_path), outcome).error or NO_MEMORY
            self.preview.setPlainText(plain_error(error))
            self.preview_summary.setText("Not finished" if was_cancelled(error) else "Not shown" if error is NO_MEMORY else "Not converted")
            self._set_preview_warnings(())
            facts = [("Error", error or "")]
        self._set_preview_details(outcome.source_path, facts)

    def _set_preview_details(self, path: Path, facts=()) -> None:
        key = self._path_key(path)
        item = self._items.get(key)
        rows = [
            ("Source", str(path)),
            ("Size", item.text(2) if item else ""),
            ("Status", item.text(3) if item else ""),
            ("Output", str(self._saved.get(key, "not saved yet"))),
        ]
        rows += facts
        self.details_view.setPlainText("\n".join(f"{name:<11} {value}" for name, value in rows))

    def _set_preview_warnings(self, warnings: tuple[str, ...]) -> None:
        self._preview_warnings = tuple(warnings)
        count = len(self._preview_warnings)
        self.warnings_button.setText(f"{count} warning{'s' if count != 1 else ''}")
        self.warnings_button.setVisible(bool(count))
        self.preview_tabs.setTabText(1, f"Warnings · {count}" if count else "Warnings")
        self.warnings_view.setPlainText(
            "The file was converted and can be saved. These notes point to parts "
            "worth a quick check; they are not errors.\n\n"
            + "\n".join(f"• {warning}" for warning in self._preview_warnings)
            if count else "No warnings for this file."
        )

    @Slot()
    def _show_warnings(self) -> None:
        self.preview_tabs.setCurrentWidget(self.warnings_view)

    def _set_preview_filename(self, path: Path) -> None:
        """Show a long unspaced filename without clipping the preview header."""
        self.preview_file.setText(breakable(path.name))
        self.preview_file.setToolTip(tip(str(path)))
        self.preview_file.setAccessibleName(f"Preview file: {path.name}")

    @Slot()
    def _copy_preview(self) -> None:
        text, item = self.preview.toPlainText(), self._shown_item()
        outcome = self._outcomes.get(self._path_key(self._item_path(item))) if item else None
        if outcome and outcome.succeeded:
            text = self._markdown(outcome)
        if not text:
            return
        clipboard = QApplication.clipboard()
        clipboard.setText(text)
        if not clipboard.ownsClipboard() and clipboard.text() != text:
            self._show_error("Another program is using the clipboard, so nothing was copied. Try again in a moment.")
            return
        self._say("Copied.")
        self._flash_copy_button()

    def _flash_copy_button(self) -> None:
        """Briefly confirm the copy on the button itself."""
        self._style_copy_button("Copied!", "copiedButton")
        self._copy_reset.start()

    @Slot()
    def _restore_copy_button(self) -> None:
        self._style_copy_button("Copy", "")

    def _style_copy_button(self, text: str, object_name: str) -> None:
        self.copy_button.setText(text)
        self.copy_button.setObjectName(object_name)
        self.copy_button.style().unpolish(self.copy_button)
        self.copy_button.style().polish(self.copy_button)

    @Slot()
    def _export_successful(self) -> None:
        if self._busy():
            return
        converted = [outcome for outcome in map(self._outcomes.get, map(self._path_key, self._files))
                     if outcome is not None and outcome.succeeded]
        if not converted:
            return

        output_directory = Path(self.output_path.text())
        try:
            output_directory.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            self._show_error(
                f"The folder {output_directory} cannot be used: {exc.strerror or exc}. Choose another one with Change, "
                "then save again."
            )
            return

        targets = self._build_export_targets(converted, output_directory)
        waiting = [outcome for outcome in converted  # what is new, and what was deleted since
                   if self._saved.get(key := self._path_key(outcome.source_path)) != targets[key] or not targets[key].exists()]
        if not waiting:  # a second click on Save must not end in a question about replacing files
            self._say(f"Already saved in {output_directory}.")
            self.toast.show_message("Already saved — Open folder shows the files")
            return
        existing = {key for key in (self._path_key(outcome.source_path) for outcome in waiting) if targets[key].exists()}
        overwrite = False
        if existing:
            names = [targets[key].name for key in targets if key in existing]
            answer = self._ask(
                "Files with these names exist",
                f"{count(len(existing), 'file')} in {output_directory} would be replaced: "
                f"{', '.join(names[:3])}{' and others' if len(names) > 3 else ''}.",
                "Replace", "Save only new names", "Cancel", enter=1,
            )
            if answer == 2:
                return
            overwrite = answer == 0

        self._saving, self._stopping = True, False
        self._update_actions()
        try:
            saved, failures = self._save(waiting, targets, existing, overwrite)
        finally:
            self._saving = False
        if failures:
            self._show_error(
                f"{count(len(failures), 'file')} could not be saved in {output_directory}. {failures[0]}",
                failed=True,
            )
        else:
            self._hide_error()
        rest = len(waiting) - saved - len(failures)
        self._say(f"Saved {count(saved, 'file')} in {output_directory}."
                  + (f" {rest:,} not saved." if rest else "") + (f" {len(failures):,} failed." if failures else ""))
        if saved:
            self.toast.show_message(f"Saved {count(saved, 'file')} — Open folder shows them")
        self._show_selected_preview()
        self._update_actions()
        if self._closing:
            self.close()

    def _save(self, waiting, targets: dict[str, Path], existing: set[str], overwrite: bool) -> tuple[int, list[str]]:
        """Write the results; the window stays alive in between, for a slow disk takes its time."""
        saved, failures, shown = 0, [], monotonic()
        for outcome in waiting:
            if self._stopping:
                break
            key = self._path_key(outcome.source_path)
            markdown = self._markdown(outcome) if overwrite or key not in existing else None
            if markdown is None:
                continue
            item = self._items[key]
            try:
                self._exporter.export(markdown, targets[key], overwrite=key in existing)
            except OSError as exc:
                failures.append(f"{exc.strerror}. Check that the folder has room and that you may write there, or choose "
                                "another one with Change." if exc.strerror else str(exc))
                set_status(item, "Save failed")
                item.setData(3, Qt.ItemDataRole.UserRole, failures[-1])
                item.setToolTip(3, tip(f"{targets[key]}: {failures[-1]}"))
            else:
                saved += 1
                self._saved[key] = targets[key]
                set_status(item, "Saved")
                item.setToolTip(3, tip(str(targets[key])))
            if monotonic() - shown > 0.1:
                self.statusBar().showMessage(f"Saving… {saved:,} of {len(waiting):,}")
                QApplication.processEvents()
                shown = monotonic()
        return saved, failures

    def _build_export_targets(
        self,
        outcomes: Iterable[FileConversionOutcome],
        output_directory: Path,
    ) -> dict[str, Path]:
        """One name for each file: "report.md", "report (pdf).md" beside another type, else "report (2).md"."""
        outcomes = list(outcomes)
        types: dict[str, set[str]] = {}
        targets: dict[str, Path] = {}
        for outcome in outcomes:
            source, key = outcome.source_path, self._path_key(outcome.source_path)
            types.setdefault(source.stem.lower(), set()).add(source.suffix.lower())
            if key in self._saved and self._saved[key].parent == output_directory:
                targets[key] = self._saved[key]  # its name is taken, by itself
        reserved = {target.name.lower() for target in targets.values()}

        for outcome in outcomes:
            source, key = outcome.source_path, self._path_key(outcome.source_path)
            if key in targets:
                continue
            name, number = source.stem, 1
            if name.lower() + ".md" in reserved and len(types[source.stem.lower()]) > 1:
                name = f"{source.stem} ({source.suffix.lower()[1:]})"
            stem = name
            while name.lower() + ".md" in reserved:
                number += 1
                name = f"{stem} ({number})"
            reserved.add(name.lower() + ".md")
            targets[key] = output_directory / f"{name}.md"

        return targets

    def _update_actions(self) -> None:
        busy, converting = self._busy(), self._thread is not None
        types = Counter(path.suffix.lower() for path in self._files)
        label = count(len(self._files), "file") if self._files else "No files yet"
        if len(types) == 1:
            label += f" · {next(iter(types))[1:].upper()}"
        elif types:
            label += " · " + ", ".join(f"{suffix[1:].upper()} {number:,}" for suffix, number in types.most_common(3))
            label += ", …" if len(types) > 3 else ""
        self.summary_label.setText(label)

        converted = [outcome for outcome in self._outcomes.values() if outcome.succeeded]
        failed = sum(not outcome.succeeded and not was_cancelled(outcome.error) for outcome in self._outcomes.values())
        rest = len(self._files) - len(converted)
        if not converted and not failed:
            action = "Convert files"
        elif not rest:
            action = "Convert again"
        else:
            action = f"Try {rest:,} again" if rest == failed else f"Convert {rest:,} more"
        self.convert_button.setText("Converting…" if converting else action)
        self.convert_button.setEnabled(bool(self._files) and not busy)
        self.cancel_button.setVisible(busy)
        self.cancel_button.setEnabled(not self._stopping)
        self.cancel_button.setText("Stopping…" if busy and self._stopping else "Cancel")
        self.export_button.setVisible(bool(converted) and not busy)
        self.export_button.setEnabled(bool(converted) and not busy)
        self.open_folder_button.setVisible(bool(self._saved))
        for button in (self.remove_button, self.clear_button):
            button.setVisible(not busy)  # Cancel takes their place
            button.setEnabled(bool(self._files))
        self.choose_output_button.setEnabled(not self._saving)
        self.copy_button.setEnabled(bool(self.preview.toPlainText()))
        self._update_stats(types, converted)

    def _update_stats(self, types: Counter, converted: list[FileConversionOutcome]) -> None:
        values = {
            "files": len(self._files),
            "converted": len(converted),
            "warnings": sum(len(outcome.result.warnings) for outcome in converted),
            "saved": len(self._saved),
        }
        for key, value in values.items():
            label = self.stat_labels[key]
            label.setText(f"{value:,}")
            label.parentWidget().setAccessibleName(f"{key}: {value}")
        for index, (label, extensions) in enumerate(FORMAT_OPTIONS):
            name = extensions[0].lstrip(".").upper() if index else "ALL"
            number = sum(types[extension] for extension in extensions)
            button = self.format_buttons.button(index)
            button.setText(f"{name}  {number:,}" if number else name)
            button.setAccessibleName(f"{label}, {number} in the list" if number else label)

    def resizeEvent(self, event) -> None:  # noqa: N802 - Qt override
        super().resizeEvent(event)
        if hasattr(self, "toast"):
            self._fit_window()
            if self.toast.isVisible():
                self.toast.reposition()

    def _fit_window(self) -> None:
        """In a small window a selector replaces the format list, and an error the title."""
        roomy = self.width() >= SIDEBAR_SIZE.width() and self.height() >= SIDEBAR_SIZE.height()
        self.header.setVisible(self.error_bar.isHidden() or roomy and self.height() >= 760)
        self.format_sidebar.setVisible(roomy)
        self.drop_zone.drop_hint.setVisible(roomy)
        # The file picker has the same list, so a very narrow window does without.
        self.drop_zone.format_selector.setVisible(not roomy and self.width() >= 1024)
        self.media_helper.setVisible(roomy)
        self.subtitle.setVisible(roomy)
        self.drop_zone.browse_button.setText("Choose files" if roomy else "Files")
        self.file_tree.setColumnHidden(2, not roomy)  # the names need the room
        self.file_tree.setColumnHidden(4, not roomy and self._thread is None)

    def _reset_preview(self) -> None:
        self.preview.clear()
        self.preview_file.setText("Result")
        self.preview_file.setToolTip("")
        self.preview_summary.setText("Nothing converted yet")
        self._set_preview_warnings(())
        self.details_view.clear()

    def _show_error(self, message: str, failed: bool = False) -> None:
        """Show a problem until it is closed or solved; ``failed`` offers the way to the failed rows."""
        self.error_banner.setText(breakable(message))
        self.failed_button.setVisible(failed)
        self.error_bar.show()
        self._fit_window()
        self._say(message)

    @Slot()
    def _hide_error(self) -> None:
        self.error_banner.clear()
        self.error_bar.hide()
        self._fit_window()

    def closeEvent(self, event: QCloseEvent) -> None:
        event.ignore()
        if self._busy():
            if self._closing:  # it closes by itself as soon as the work has stopped
                return
            if self._thread is not None and self._ask(
                "Files are still converting",
                f"{self._finished:,} of {count(len(self._batch), 'file')} done. Stop the rest and close?",
                "Stop and close", "Keep converting",
            ):
                return
            if self._busy():  # it may have finished while the question was open
                self._closing = True
                self._cancel()
                return
        self._closing = False
        unsaved = self._unsaved()
        if unsaved:
            answer = self._ask(
                "Save before closing?",
                f"{count(unsaved, 'converted file')} not saved yet. Save in {self.output_path.text()}?",
                "Save and close", "Close without saving", "Go back",
            )
            if answer == 0:
                self._export_successful()
            if answer == 2 or answer == 0 and self._unsaved():
                return
        self._incoming = None
        self._batch_converter.close()
        event.accept()
