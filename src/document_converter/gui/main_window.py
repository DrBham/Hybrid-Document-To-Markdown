"""The main window: takes files in, converts them, shows the results on the right and saves them.

The status strip stands at the top, the list of files and the result side by side below it, the footer at the bottom.
"""

from __future__ import annotations

import os
from collections import Counter
from collections.abc import Iterable, Iterator, Sequence
from itertools import chain
from pathlib import Path
from time import monotonic

from PySide6.QtCore import (
    QItemSelectionModel, QMimeData, QSettings, QSignalBlocker, QSize, QStandardPaths, Qt, QThread, QTimer, QUrl, Slot,
)
from PySide6.QtGui import (
    QAccessible, QAccessibleAnnouncementEvent, QCloseEvent, QDesktopServices, QIcon, QKeySequence, QShortcut,
)
from PySide6.QtWidgets import (
    QApplication, QFileDialog, QFrame, QHBoxLayout, QMainWindow, QScrollArea, QTreeWidgetItem, QVBoxLayout, QWidget,
)

from .. import __version__
from ..core.models import BatchConversionResult, FileConversionOutcome
from ..core.options import ConversionOptions
from ..services.picture_export import export_with_pictures, pictures_folder_for
from ..services.batch_converter import BatchConverter
from ..services.machine import long_path
from ..services.markdown_exporter import MarkdownExporter
from . import artwork as art
from . import questions, messages
from .batch import ConversionWorker, choose_output_paths
from .footer import Footer
from .file_intake import ALREADY_LISTED, NOT_FOUND, find_documents, file_filters, left_out_summary
from .file_list_panel import FileListPanel
from .result_panel import ResultPanel
from .file_list import DONE_ROLE, REASON_ROLE, STATE_ROLE, TOTAL_ROLE, STATUS_WORD_ROLE
from .status_strip import StatusStrip
from .theme import APP_LOGO_PATH, APP_STYLESHEET, load_theme_fonts
from .update_button import UpdateController
from .messages import count_text, tooltip_html, is_cancelled

WINDOW_TITLE = f"Hybrid Document to Markdown {__version__}"
PREFERRED_SIZE = QSize(1280, 820)
MIN_SIZE = QSize(1000, 530)  # a screen of 1024 x 600 without title and task bar
COMPACT_BELOW = QSize(1180, 620)  # a smaller window gets less space around things; letters and buttons keep their size
MAX_FILES = 10_000  # in the list; whoever drops a whole disk did not mean it
# What a row of the list remembers: the path of its file, and the size of it in bytes.
PATH_ROLE, SIZE_ROLE = Qt.ItemDataRole.UserRole, Qt.ItemDataRole.UserRole + 1
BUSY_HINT = "Not while files convert. Press Cancel, or wait until they are done."
UNSAVED_STATES = ("converted", "check", "not_saved")  # rows with a result that is not on the disk
NO_MEMORY_TEXT = ("There is not enough free memory for this large result. "
                  "Close other programs, then select the file again.")
RESULT_GONE_TEXT = "The result is gone from the temporary folder. Convert this file again."


def size_text(size: int) -> str:
    """ "512 B", "1.5 KB" or "20.0 MB"."""
    if size < 1024:
        return f"{size} B"
    if size < 1024 * 1024:
        return f"{size / 1024:,.1f} KB"
    return f"{size / (1024 * 1024):,.1f} MB"


def local_paths(mime_data: QMimeData) -> list[str]:
    """The files and folders in what the user drags over the window."""
    return [url.toLocalFile() for url in mime_data.urls() if url.isLocalFile() and url.toLocalFile()]


def may_hold_documents(path: Path) -> bool:
    """Whether the window takes this when it is dropped.

    An address on a server is not looked at before the drop: Windows would sign in there.
    """
    is_on_server = str(path).startswith("\\\\")
    return is_on_server or path.is_dir() or next(find_documents([path], Counter()), None) is not None


class MainWindow(QMainWindow):
    """Coordinates the list of files, the conversion, the result on the right and saving.

    A file is known by its key, see ``_path_key``. The row of a file has one of these states: waiting, writing (it is
    being converted), converted, check (converted, with warnings), failed, saved, not_saved (saving it failed).
    """

    def __init__(self, batch_converter: BatchConverter | None = None, exporter: MarkdownExporter | None = None):
        super().__init__()
        self._batch_converter = batch_converter if batch_converter is not None else BatchConverter(
            options=ConversionOptions(pdf_mode="images", metadata_mode="omit", encoding="auto", text_mode="readable"))
        self._exporter = exporter if exporter is not None else MarkdownExporter()

        self._files: list[Path] = []  # in the order of the rows, like _items
        self._state_counts: Counter = Counter()  # rows in each state; counting them again takes too long
        self._total_bytes = 0
        # By the key of the file:
        self._items: dict[str, QTreeWidgetItem] = {}
        self._outcomes: dict[str, FileConversionOutcome] = {}
        self._saved_paths: dict[str, Path] = {}
        self._saved_pictures: dict[str, tuple[bool, int]] = {}  # in a folder beside the saved file or not, and how many
        self._files_to_check: dict[str, tuple[Path, int]] = {}  # files with places worth a look, and how many places
        self._locked_files: dict[str, bool] = {}  # files that wait for their password; True after a wrong one
        self._running_files: dict[str, tuple[str, int, int]] = {}  # name, parts done, all parts
        # All that belongs to the result of a file, and goes when the file is converted again.
        self._result_stores = (self._outcomes, self._saved_paths, self._saved_pictures, self._files_to_check)
        # Good results of files that are converted again: each store of a result with the value it had.
        self._previous_results: dict[str, list[tuple[dict, object]]] = {}

        self._document_search: Iterator[Path | None] | None = None  # goes through folders, a little at a time
        self._left_out: Counter = Counter()  # what the search did not take, by reason
        self._added_count = 0
        self._added_folder_name = ""  # when exactly one folder was added

        self._batch: tuple[Path, ...] = ()
        self._finished_count = 0  # files of the batch
        self._batch_start_time = 0.0
        self._message_after_batch = ""  # news that came while files converted
        self._is_converter_prepared = False  # a converter process waits for the first file
        self._thread: QThread | None = None
        self._worker: ConversionWorker | None = None

        self._is_saving = self._is_stopping = self._is_closing = False
        self._is_dialog_open = False
        self._main_action = self._second_action = ""  # what the golden button does, and the one beside it
        self._source_folder = QStandardPaths.writableLocation(QStandardPaths.StandardLocation.DocumentsLocation)
        self._output_folder = Path(self._source_folder or Path.home()) / "Markdown Output"
        self._pictures_beside = QSettings().value("window/pictures") == "beside"
        self.updater = UpdateController(self, lambda *question: self._ask(*question))
        self._updater_headline = ""
        self.shown_message = ("", "")  # headline and sentence of the strip

        available_size = self.screen().availableSize() - QSize(16, 40)  # without the frame and the title of the window
        self._set_up_window(available_size)
        self._build_widgets()
        self._connect_signals()
        self.footer.set_pictures_beside(self._pictures_beside)
        self._set_output_folder(self._output_folder)
        self._show_selected_result()
        self._refresh_controls()
        self._show_current_message()
        self.resize(PREFERRED_SIZE.boundedTo(available_size))
        self.list_panel.invitation.files_button.setFocus(Qt.FocusReason.MouseFocusReason)

    # ---- building the window

    def _set_up_window(self, available_size: QSize) -> None:
        self.setWindowTitle(WINDOW_TITLE)
        if APP_LOGO_PATH.exists():
            self.setWindowIcon(QIcon(str(APP_LOGO_PATH)))
        self.setMinimumSize(MIN_SIZE.boundedTo(available_size))  # a screen with large scaling can have less room
        load_theme_fonts()
        self.setFont(art.pixel_font())
        self.setStyleSheet(APP_STYLESHEET)
        self.setAcceptDrops(True)

    def _build_widgets(self) -> None:
        root = QWidget()
        root.setObjectName("appRoot")
        root.setMinimumSize(MIN_SIZE)  # in a smaller window it scrolls
        scroll = QScrollArea()
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setWidgetResizable(True)
        scroll.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        scroll.setWidget(root)
        self.setCentralWidget(scroll)
        self.strip = StatusStrip()
        self.list_panel = FileListPanel()
        self.list = self.list_panel.list
        self.result = ResultPanel(self._read_markdown)
        self.footer = Footer()
        self._columns_layout = QHBoxLayout()
        self._columns_layout.addWidget(self.list_panel)
        self._columns_layout.addWidget(self.result)
        self._page_layout = QVBoxLayout(root)
        self._page_layout.setSpacing(0)
        self._strip_layout = QHBoxLayout()
        self._strip_layout.addWidget(self.strip)
        self._page_layout.addLayout(self._strip_layout)
        self._page_layout.addLayout(self._columns_layout, stretch=1)
        self._page_layout.addWidget(self.footer)
        self.compact: bool | None = None  # not known before the first _fit_layout()
        self._fit_layout()

        self._search_timer = QTimer(self, singleShot=True)  # goes on with the search after the events of the window
        self._search_timer.timeout.connect(self._add_found_files)

    def _connect_signals(self) -> None:
        list_panel, footer = self.list_panel, self.footer
        for button in (list_panel.files_button, list_panel.invitation.files_button):
            button.clicked.connect(lambda: self._choose_files())
        for button in (list_panel.folder_button, list_panel.invitation.folder_button):
            button.clicked.connect(self._choose_folder)
        for part in (list_panel, list_panel.invitation):
            part.kind_chosen.connect(self._choose_files)
        list_panel.remove_button.clicked.connect(self._remove_selected)
        list_panel.clear_button.clicked.connect(self._clear_files)
        list_panel.show_failed_button.clicked.connect(self._select_next_failure)
        self.list.itemSelectionChanged.connect(self._selection_changed)
        self.list.itemActivated.connect(self._focus_result)
        self.list.password_given.connect(self._convert_with_password)
        self.list.status_clicked.connect(self._open_clicked_status)
        self.strip.failed_clicked.connect(self._select_next_failure)
        self.strip.to_check_clicked.connect(self._select_next_to_check)
        self.result.file_requested.connect(self._select_file)
        self.result.retry_requested.connect(self._retry_file)
        self.result.remove_requested.connect(self._remove_file)
        self.result.copy_message.connect(self._show_copy_message)
        footer.update_button.clicked.connect(self.updater.check)
        self.updater.message_changed.connect(self._show_updater_message)
        self.updater.busy_changed.connect(
            lambda is_busy: footer.update_button.set_disabled_reason("The update is on its way" if is_busy else ""))
        self.updater.ready.connect(self._close_for_update)
        footer.change_button.clicked.connect(self._choose_output_directory)
        footer.pictures_beside_changed.connect(self._choose_picture_place)
        footer.next_button.clicked.connect(lambda: self._run_action(self._main_action))
        footer.second_button.clicked.connect(lambda: self._run_action(self._second_action))
        for shortcut, action in (("Ctrl+O", self._choose_files), ("Ctrl+Shift+O", self._choose_folder),
                                 ("Ctrl+Return", self._run_main_action), ("Ctrl+Enter", self._run_main_action),
                                 ("Ctrl+S", self._save_all), ("F5", self._retry_failed)):
            QShortcut(QKeySequence(shortcut), self, activated=action)
        QShortcut(QKeySequence("Delete"), self.list, activated=self._remove_selected,
                  context=Qt.ShortcutContext.WidgetShortcut)

    def resizeEvent(self, event) -> None:  # noqa: N802 - Qt override
        super().resizeEvent(event)
        self._fit_layout()

    def _fit_layout(self) -> None:
        """Use the compact layout in a small window, and share the width between the list and the result."""
        is_compact = self.width() < COMPACT_BELOW.width() or self.height() < COMPACT_BELOW.height()
        shared_width = max(self.width(), 900) - (24 if is_compact else 44)  # without margins and gap
        list_share = 0.55 if is_compact else 0.57
        list_width = round(shared_width * list_share / 2) * 2  # even, for the pictures have pixels of 2 x 2
        self._columns_layout.setStretch(0, list_width)
        self._columns_layout.setStretch(1, shared_width - list_width)
        if is_compact == self.compact:
            return
        self.compact = is_compact
        margin, gap = (8, 8) if is_compact else (16, 12)
        bottom_margin = 6 if is_compact else 10
        # 2 pixels less on the left, and back again in the two upper rows: the buttons below have room for a focus ring.
        self._page_layout.setContentsMargins(margin - 2, margin, margin, bottom_margin)
        self._strip_layout.setContentsMargins(2, 0, 0, 0)
        self._columns_layout.setContentsMargins(2, gap, 0, bottom_margin)
        self._columns_layout.setSpacing(gap)
        for part in (self.strip, self.list_panel, self.list, self.result, self.footer):
            part.set_compact(is_compact)
        if self.shown_message[0]:  # else the window is still being built
            self._refresh_controls()
            self._show_current_message()

    # ---- messages in the status strip

    def show_message(self, message: tuple[str, str], is_bad: bool = False, has_ribbon: bool = False) -> None:
        """Show a headline and a sentence in the strip; a screen reader speaks them."""
        self.shown_message = message
        self.strip.show_message(*message, has_ribbon=has_ribbon, is_bad=is_bad)
        if QAccessible.isActive() and not self._running_files:  # not every page of a long file
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, ". ".join(message)))

    def _show_problem(self, sentence: str) -> None:
        """A problem that belongs to no row, under the headline that fits the list."""
        self.show_message((self._current_headline(), sentence), is_bad=True)

    @Slot(str)
    def _show_copy_message(self, sentence: str) -> None:
        """Copying a result worked, which only a screen reader has to hear, or it did not."""
        if sentence != "Copied.":
            self._show_problem(sentence)
        elif QAccessible.isActive():
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, sentence))

    def _show_current_message(self) -> None:
        message, is_bad, has_ribbon = self._current_message()
        self.show_message(message, is_bad, has_ribbon)

    def _current_message(self) -> tuple[tuple[str, str], bool, bool]:
        """The message that fits the state of the list, whether it is bad news, and whether it gets the ribbon."""
        counts = self._state_counts
        letters = 35 if self.compact else 49 if self.width() >= 1360 else 47  # that fit in a line of the strip
        if self._thread is not None:
            if self._is_stopping:
                return messages.stopping_message(), False, False
            running = list(self._running_files.values())
            return messages.converting_message(running, len(self._batch), letters), False, False
        if not self._files:
            return messages.empty_list_message(), False, False
        if counts["waiting"]:
            return messages.ready_message(self._paths_in_state("waiting")), False, False
        failed = [(path.name, self._outcomes[self._path_key(path)].error or "")
                  for path in self._paths_in_state("failed")]
        unsaved = self._unsaved_count()
        if failed or unsaved:
            message = messages.finished_message(
                unsaved + counts["saved"], counts["check"], failed, letters, on_disk=not unsaved)
            return message, bool(failed), False
        folder = next(reversed(self._saved_paths.values())).parent if self._saved_paths else self._output_folder
        pictures_beside = sum(count for is_beside, count in self._saved_pictures.values() if is_beside)
        return messages.saved_message(counts["saved"], folder, pictures_beside, letters), False, True

    def _current_headline(self) -> str:
        message, _is_bad, _has_ribbon = self._current_message()
        return message[0]

    # ---- questions, dialogs and the updater

    def _ask(self, title: str, text: str, *answers: str, default_answer: int = 0) -> int:
        """Ask the user; returns the index of the answer. Enter gives ``default_answer``, Esc the last one."""
        return questions.ask_question(self, title, text, *answers, default_answer=default_answer)

    @Slot(str, str, bool)
    def _show_updater_message(self, headline: str, sentence: str, is_bad: bool) -> None:
        """Show what the updater does.

        The progress of the download comes twice a second. It may only replace itself: another message may have taken
        its place and tell of files that were not saved.
        """
        is_new_step = headline != self._updater_headline
        is_still_shown = self.shown_message[0] == headline
        if is_bad or not self._is_busy() and (is_new_step or is_still_shown):
            self.show_message((headline, sentence), is_bad)
        self._updater_headline = headline

    @Slot()
    def _close_for_update(self) -> None:
        """Close, unless a dialog is open; then the update is installed when the user closes the window."""
        if not self._is_dialog_open and QApplication.activeModalWidget() is None:
            self.close()

    def _open_file_dialog(self, dialog, *arguments):
        """What the user chooses in a dialog of Windows. An update does not close the window meanwhile."""
        self._is_dialog_open = True
        try:
            return dialog(self, *arguments)
        finally:
            self._is_dialog_open = False

    # ---- adding files

    @Slot()
    @Slot(int)
    def _choose_files(self, filter_index: int = 0) -> None:
        """Let the user pick files. ``filter_index`` is a place in ``file_filters``: 0 for all, else one kind."""
        filters = file_filters()
        paths, _ = self._open_file_dialog(
            QFileDialog.getOpenFileNames, "Add files", self._source_folder, ";;".join(filters), filters[filter_index],
            QFileDialog.Option.HideNameFilterDetails)
        if paths:
            self._source_folder = str(Path(paths[0]).parent)
            self.add_files(paths)

    @Slot()
    def _choose_folder(self) -> None:
        folder = self._open_file_dialog(
            QFileDialog.getExistingDirectory, "Add a folder with documents", self._source_folder)
        if folder:
            self._source_folder = folder
            self.add_files([folder])

    def dragEnterEvent(self, event) -> None:  # noqa: N802 - Qt override
        if any(may_hold_documents(Path(path)) for path in local_paths(event.mimeData())):
            event.acceptProposedAction()
            self.list_panel.set_dragging(True)
        else:
            event.ignore()

    def dragMoveEvent(self, event) -> None:  # noqa: N802 - Qt override
        event.acceptProposedAction()

    def dragLeaveEvent(self, event) -> None:  # noqa: N802 - Qt override
        self.list_panel.set_dragging(False)

    def dropEvent(self, event) -> None:  # noqa: N802 - Qt override
        self.list_panel.set_dragging(False)
        paths = local_paths(event.mimeData())
        if paths:
            event.acceptProposedAction()
            self.add_files(paths)
        else:
            event.ignore()

    def add_files(self, raw_paths: Iterable[str | Path]) -> None:
        """Add documents and those inside folders; the rest of a large folder follows bit by bit."""
        paths = [Path(path) for path in raw_paths]
        found = find_documents(paths, self._left_out)
        if self._document_search is not None:  # an earlier search still runs, and this one follows it
            self._document_search = chain(self._document_search, found)
            self._added_folder_name = ""
            return
        self._left_out.clear()
        self._added_count = 0
        is_one_folder = len(paths) == 1 and paths[0].is_dir()
        self._added_folder_name = paths[0].name if is_one_folder else ""
        self._document_search = found
        self._add_found_files()

    @Slot()
    def _add_found_files(self) -> None:
        """Add what the search finds in 0.05 seconds; a timer calls this again until the search is over."""
        if self._document_search is None:  # the list was cleared in the meantime
            return
        found, deadline = [], monotonic() + 0.05
        for path in self._document_search:
            if path is not None:
                found.append(path)
            if len(self._files) + len(found) >= MAX_FILES or monotonic() > deadline:
                break
        else:
            self._document_search = None
        self._append_rows(found)
        is_full = self._document_search is not None and len(self._files) >= MAX_FILES
        if self._document_search is not None and not is_full:
            if self._thread is None:
                self.show_message(messages.searching_message(self._added_count))
                if not self._files:
                    self._refresh_controls()  # shows the button Stop
            self._search_timer.start()
            return
        self._document_search = None
        if not self._files:
            self._refresh_controls()
        self._report_added(is_full)

    def _append_rows(self, paths: Iterable[Path]) -> None:
        """Add a row for each file that is there and not in the list yet."""
        items = []
        for path in paths:
            try:
                resolved = path.resolve()
                size = long_path(resolved).stat().st_size
            except OSError:
                self._left_out[NOT_FOUND] += 1
                continue
            key = os.path.normcase(resolved)
            if key in self._items:
                self._left_out[ALREADY_LISTED] += 1
                continue
            item = QTreeWidgetItem([resolved.name])
            item.setData(0, PATH_ROLE, str(resolved))
            item.setData(0, SIZE_ROLE, size)
            self._set_item_state(item, "waiting", "Waiting")
            items.append(item)
            self._files.append(resolved)
            self._items[key] = item
            self._total_bytes += size
        if not items:
            return
        was_empty = not self.list.topLevelItemCount()
        self.list.addTopLevelItems(items)
        self.list.mark_new(items)
        if was_empty:
            self._show_selected_result()
        self.strip.show_added_files()
        self._added_count += len(items)
        if not self._is_converter_prepared and self._thread is None:
            self._is_converter_prepared = True
            first_added = self._files[-len(items)]
            self._batch_converter.prepare(first_added.suffix)
        self._refresh_controls()

    def _report_added(self, is_full: bool) -> None:
        """Say what was added and what was left out."""
        left_out = left_out_summary(self._left_out)
        reasons = set(+self._left_out)  # "+" drops those that were counted 0 times
        if self._thread is not None:
            # The strip goes on with the files at work; the new ones wait for the next Convert.
            self._message_after_batch = left_out or self._message_after_batch
        elif is_full:
            self.show_message(messages.list_full_message(len(self._files)))
        elif self._added_count and (left_out or self._added_folder_name):
            added = f"Added {count_text(self._added_count, 'file')}"
            if self._added_folder_name:
                added += f" from {messages.shorten_middle(self._added_folder_name, 24)}"
            self.show_message(messages.ready_message(self._paths_in_state("waiting"), added, left_out))
        elif self._added_count:
            self._show_current_message()
        elif reasons == {ALREADY_LISTED}:
            self.show_message((self._current_headline(), "Those files are already in the list."))
        else:
            self.show_message(messages.nothing_added_message(left_out), is_bad=True)

    # ---- the rows of the list

    def _path_key(self, path: Path) -> str:
        """One key for each file as Windows tells files apart; ``casefold`` would take ß for ss."""
        key = os.path.normcase(path)
        return key if key in self._items else os.path.normcase(path.resolve())

    @staticmethod
    def _item_path(item: QTreeWidgetItem) -> Path:
        return Path(item.data(0, PATH_ROLE))

    def _paths_in_state(self, *states: str) -> list[Path]:
        return [path for path, item in zip(self._files, self._items.values()) if item.data(0, STATE_ROLE) in states]

    def _set_item_state(
            self, item: QTreeWidgetItem, state: str, status_word: str, reason: str = "", hint: str = "") -> None:
        """Give a row its state, the word for it, the reason below the name, and the tool tip."""
        previous_state = item.data(0, STATE_ROLE)
        if previous_state:
            self._state_counts[previous_state] -= 1
        self._state_counts[state] += 1
        for role, value in ((STATUS_WORD_ROLE, status_word), (REASON_ROLE, reason), (DONE_ROLE, 0), (TOTAL_ROLE, 0),
                            (STATE_ROLE, state)):
            if item.data(0, role) != value:  # every change paints the row again
                item.setData(0, role, value)
        spoken_text = ", ".join(filter(None, (item.text(0), status_word, reason)))
        item.setData(0, Qt.ItemDataRole.AccessibleTextRole, spoken_text)
        item.setToolTip(0, tooltip_html("\n".join(filter(None, (item.data(0, PATH_ROLE), hint or reason)))))

    def _refresh_row(self, key: str) -> None:
        """Show in the row what is known about its file: waiting, failed, converted or saved."""
        item, outcome = self._items[key], self._outcomes.get(key)
        if key not in self._locked_files:
            self.list.hide_password_field(item)
        if outcome is None:
            self._set_item_state(item, "waiting", "Waiting")
        elif outcome.succeeded:
            self._show_success_in_row(key, outcome.result.warnings)
        else:
            self._show_failure_in_row(key, outcome.error)

    def _show_success_in_row(self, key: str, warnings: Sequence[str]) -> None:
        item = self._items[key]
        to_check = f"{len(warnings):,} to check" if warnings else ""
        hint = "\n".join(("Worth a look, these are not errors:", *warnings)) if warnings else ""
        if key in self._saved_paths:
            status_word = f"Saved, {to_check}" if to_check else "Saved"
            self._set_item_state(item, "saved", status_word, hint=f"{self._saved_paths[key]}\n{hint}".strip())
        elif warnings:
            self._set_item_state(item, "check", to_check, hint=hint)
        else:
            self._set_item_state(item, "converted", "Converted")

    def _show_failure_in_row(self, key: str, error: str | None) -> None:
        item = self._items[key]
        name = item.text(0)
        hint = messages.plain_error_text(error, name)
        if key not in self._locked_files:
            self._set_item_state(item, "failed", "Failed", messages.explain_failure(error, name).row, hint)
            return
        # The line with the password field shows the reason in place of the row.
        self._set_item_state(item, "failed", "Failed", hint=hint)
        reason = "Wrong password" if self._locked_files[key] else "Needs a password"
        self.list.show_password_field(item, reason)
        item.setData(0, Qt.ItemDataRole.AccessibleTextRole, f"{name}, Failed, {reason}")

    # ---- selecting and removing rows

    def _shown_item(self) -> QTreeWidgetItem | None:
        """The selected row whose result is on the right."""
        current = self.list.currentItem()
        if current is not None and current.isSelected():
            return current
        return next(iter(self.list.selectedItems()), None)

    def _shown_row(self) -> int:
        """The number of that row, or -1 when none is selected."""
        item = self._shown_item()
        return self.list.indexOfTopLevelItem(item) if item is not None else -1

    @Slot()
    def _selection_changed(self) -> None:
        self._show_selected_result()
        self._refresh_list_footer()

    @Slot()
    def _focus_result(self) -> None:
        """Enter on a row moves the keyboard to its result."""
        self.result.tabs.setFocus()

    @Slot(object)
    def _open_clicked_status(self, item: QTreeWidgetItem) -> None:
        """The status word of a row was clicked: show what to check, or what happened."""
        self._select_and_open_tab(item, "check" if item.data(0, STATE_ROLE) in ("check", "saved") else "happened")

    @Slot(str)
    def _select_file(self, path: str) -> None:
        """The panel on the right offers another file with something to check."""
        item = self._items.get(self._path_key(Path(path)))
        if item is not None:
            self._select_and_open_tab(item, "check")

    def _select_only(self, item: QTreeWidgetItem) -> None:
        """Select this row and no other, also while Ctrl or Shift is held down for a shortcut."""
        flags = QItemSelectionModel.SelectionFlag
        self.list.setCurrentItem(item, 0, flags.ClearAndSelect | flags.Rows)

    def _select_and_open_tab(self, item: QTreeWidgetItem, tab: str) -> None:
        self._select_only(item)
        self.list.scrollToItem(item)
        self.result.open_tab(tab)

    def _select_next(self, tab: str, *states: str) -> None:
        """Select the next row in one of the states, starting again at the top after the last one."""
        rows = [row for row, item in enumerate(self._items.values()) if item.data(0, STATE_ROLE) in states]
        if rows:
            shown_row = self._shown_row()
            next_row = next((row for row in rows if row > shown_row), rows[0])
            self._select_and_open_tab(self.list.topLevelItem(next_row), tab)

    @Slot()
    def _select_next_failure(self) -> None:
        self._select_next("happened", "failed", "not_saved")

    @Slot()
    def _select_next_to_check(self) -> None:
        self._select_next("check", "check")

    @Slot(str)
    def _remove_file(self, path: str) -> None:
        """The button in the panel on the right: remove this one file, whatever else is selected."""
        item = self._items.get(self._path_key(Path(path)))
        if item is not None and not self._is_busy():
            self._select_only(item)
            self._remove_selected()

    @Slot()
    def _remove_selected(self) -> None:
        """Take the selected rows out of the list; asks first when more than one result would be lost."""
        selected = self.list.selectedItems()
        if not selected or self._is_busy():
            return
        unsaved = sum(item.data(0, STATE_ROLE) in UNSAVED_STATES for item in selected)
        if unsaved > 1:
            answer = self._ask(
                "Remove these files?",
                f"{messages.unsaved_text(unsaved)} The results are lost when you remove them; "
                "the documents stay where they are.",
                "Remove them", "Go back", default_answer=1,
            )
            if answer != 0:
                return
        first_row = min(self.list.indexOfTopLevelItem(item) for item in selected)
        with QSignalBlocker(self.list):  # else each removed row would show the result of the next one
            self._remove_rows(selected)
            self.list.clearSelection()
            if self._files:
                self._select_only(self.list.topLevelItem(min(first_row, len(self._files) - 1)))
        self._show_selected_result()
        self._refresh_controls()
        self._show_current_message()

    def _remove_rows(self, items: Iterable[QTreeWidgetItem]) -> None:
        for item in items:
            key = self._path_key(self._item_path(item))
            self._state_counts[item.data(0, STATE_ROLE)] -= 1
            self._total_bytes -= item.data(0, SIZE_ROLE) or 0
            for values_by_key in (self._items, *self._result_stores, self._locked_files):
                values_by_key.pop(key, None)
        # All rows out and the others in again: taking thousands of rows one by one froze the window.
        self.list.invisibleRootItem().takeChildren()
        self.list.addTopLevelItems(list(self._items.values()))
        for key in self._locked_files:  # the password field of a row went with it
            self._refresh_row(key)
        self._files = [path for path in self._files if os.path.normcase(path) in self._items]

    @Slot()
    def _clear_files(self) -> None:
        """Empty the list, which also ends a search through folders; asks first when results would be lost."""
        if self._is_busy():
            return
        unsaved = self._unsaved_count()
        if unsaved:
            answer = self._ask(
                "Clear the list?",
                f"{messages.unsaved_text(unsaved)} The results are lost when you clear the list; "
                "the documents stay where they are.",
                "Clear the list", "Go back", default_answer=1,
            )
            if answer != 0:
                return
        self._document_search = None
        with QSignalBlocker(self.list):
            self.list.clear()
        for values in (self._files, self._items, *self._result_stores, self._locked_files, self._state_counts):
            values.clear()
        self._total_bytes = 0
        self._is_converter_prepared = False
        self._show_selected_result()
        self._refresh_controls()
        self._show_current_message()

    def _unsaved_count(self) -> int:
        """How many files have a result that is not on the disk."""
        return sum(self._state_counts[state] for state in UNSAVED_STATES)

    # ---- the result on the right

    @Slot()
    def _show_selected_result(self) -> None:
        item = self._shown_item()
        self._offer_files_to_check()
        if item is None:
            state = "empty" if not self._files else "none" if self._outcomes else "waiting"
            self.result.show_result(None, None, state)
            return
        path = self._item_path(item)
        key = self._path_key(path)
        outcome = self._outcomes.get(key)
        self.result.show_result(path, outcome, item.data(0, STATE_ROLE), self._file_details(path, item))
        if item.data(0, TOTAL_ROLE):  # its next page may take a while
            self.result.set_progress(item.data(0, DONE_ROLE), item.data(0, TOTAL_ROLE))
        if outcome is not None and self._outcomes.get(key) is not outcome:
            # Its text is gone from the disk: _read_markdown has made a failure of it while the panel loaded the text.
            self.result.show_result(
                path, self._outcomes[key], item.data(0, STATE_ROLE), self._file_details(path, item))

    def _offer_files_to_check(self) -> None:
        """Give the panel all files with places to check: those below the shown one, then those above it."""
        shown_row = self._shown_row()
        below, above = {}, {}
        for row, key in enumerate(self._items):
            if key in self._files_to_check:
                path, place_count = self._files_to_check[key]
                if row > shown_row:
                    below[path] = place_count
                else:
                    above[path] = place_count
        self.result.set_files_to_check(below | above)

    def _file_details(self, path: Path, item: QTreeWidgetItem) -> list[tuple[str, str]]:
        """The lines of the tab Details: label and text."""
        key = self._path_key(path)
        saved_path = self._saved_paths.get(key)
        is_beside, picture_count = self._saved_pictures.get(key, (False, 0))
        details = [
            ("Source", str(path)),
            ("Size", size_text(item.data(0, SIZE_ROLE) or 0)),
            ("Status", item.data(0, STATUS_WORD_ROLE) or "Converting"),
            ("Output", str(saved_path or "not saved yet")),
        ]
        if saved_path and is_beside and picture_count:
            folder_name = pictures_folder_for(saved_path).name
            details.append(("Beside it", f"{folder_name} with {count_text(picture_count, 'picture')}"))
        if item.data(0, STATE_ROLE) == "not_saved":
            details.append(("Not saved", item.data(0, REASON_ROLE)))
        return details

    def _read_markdown(self, outcome: FileConversionOutcome) -> str | None:
        """The Markdown of a result, which lies in the temporary folder.

        None when it cannot be read: Windows or a cleaning program has emptied the folder, or the memory is full.
        """
        try:
            return outcome.result.markdown
        except OSError:
            key = self._path_key(outcome.source_path)
            self._outcomes[key] = FileConversionOutcome(outcome.source_path, error=RESULT_GONE_TEXT)
            self._saved_paths.pop(key, None)
            self._files_to_check.pop(key, None)
            self._refresh_row(key)
            self._refresh_controls()
            self._show_current_message()
            return None
        except MemoryError:  # the result itself is still there
            self._show_problem(NO_MEMORY_TEXT)
            return None

    # ---- converting

    def _is_busy(self) -> bool:
        """Whether files are being converted or saved."""
        return self._is_saving or self._thread is not None

    @Slot()
    def _retry_failed(self) -> None:
        """Convert again all that failed, but not what would only ask for its password again."""
        self._convert([path for path in self._paths_in_state("failed")
                       if self._path_key(path) not in self._locked_files])

    @Slot(str)
    def _retry_file(self, path: str) -> None:
        """The button in the panel on the right; a locked file needs its password first."""
        if self._path_key(Path(path)) in self._locked_files:
            self._go_to_password_field()
        else:
            self._convert([Path(path)])

    @Slot(object, str)
    def _convert_with_password(self, item: QTreeWidgetItem, password: str) -> None:
        """Convert this file with its password, which the window does not keep."""
        if not self._is_busy():
            path = self._item_path(item)
            self._batch_converter.unlock(path, password)
            self._convert([path])

    @Slot()
    def _go_to_password_field(self) -> None:
        """Go to the password field of the selected locked file, or of the first one."""
        shown = self._shown_item()
        shown_key = self._path_key(self._item_path(shown)) if shown is not None else ""
        key = shown_key if shown_key in self._locked_files else next(iter(self._locked_files))
        item = self._items[key]
        self._select_and_open_tab(item, "happened")
        self.list.focus_password_field(item)

    @Slot()
    def _start_conversion(self) -> None:
        self._convert(self._paths_in_state("waiting"))

    def _convert(self, paths: Iterable[Path]) -> None:
        """Convert these files in a thread; signals of its worker bring the results."""
        if self._is_busy():
            return
        self._batch = tuple(path for path in paths if self._path_key(path) in self._items)
        if not self._batch:
            return
        self._finished_count, self._is_stopping = 0, False
        self._running_files.clear()
        for path in self._batch:
            self._forget_result(self._path_key(path))

        self._create_thread()
        self._batch_start_time = monotonic()
        # The button Convert goes away, and the keyboard to the list: the same key pressed again must not reach Cancel.
        self.list.setFocus()
        self.strip.set_busy(True)
        self._show_selected_result()
        self._refresh_controls()
        self._show_current_message()
        self._thread.start()

    def _forget_result(self, key: str) -> None:
        """Put a file back to waiting. A good result is kept aside until the new one is there."""
        if key in self._outcomes and self._outcomes[key].succeeded:
            self._previous_results[key] = [(store, store[key]) for store in self._result_stores if key in store]
        for values_by_key in (*self._result_stores, self._locked_files):
            values_by_key.pop(key, None)
        self._refresh_row(key)

    def _create_thread(self) -> None:
        self._thread = QThread(self)
        self._batch_converter.reset_cancellation()
        self._worker = ConversionWorker(self._batch_converter, self._batch)
        self._worker.moveToThread(self._thread)
        self._thread.started.connect(self._worker.run)
        self._worker.finished.connect(self._conversion_finished)
        self._worker.failed.connect(self._conversion_failed)
        self._worker.file_started.connect(self._file_started)
        self._worker.file_done.connect(self._file_converted)
        self._worker.file_progress.connect(self._show_file_progress)
        self._worker.finished.connect(self._thread.quit)
        self._worker.failed.connect(self._thread.quit)
        self._worker.finished.connect(self._worker.deleteLater)
        self._worker.failed.connect(self._worker.deleteLater)
        self._thread.finished.connect(self._thread_finished)

    @Slot(object)
    def _file_started(self, path: Path) -> None:
        key = self._path_key(path)
        if key in self._items:
            self._running_files[key] = (path.name, 0, 0)
            self._set_item_state(self._items[key], "writing", "")
            self.strip.show_started_file()
            if self._items[key] is self._shown_item():
                self._show_selected_result()
            self._refresh_controls()
            self._show_current_message()

    @Slot(object, int, int)
    def _show_file_progress(self, path: Path, done: int, total: int) -> None:
        """Follow the pages, slides or sheets inside the file being converted."""
        key = self._path_key(path)
        item = self._items.get(key)
        if item is None or not total or item.data(0, STATE_ROLE) != "writing":
            return
        self._running_files[key] = (path.name, done, total)
        item.setData(0, TOTAL_ROLE, total)
        item.setData(0, DONE_ROLE, min(done, total))
        if item is self._shown_item():
            self.result.set_progress(done, total)
        self._show_batch_progress()
        if not self._is_stopping:
            self._show_current_message()

    @Slot(object)
    def _file_converted(self, outcome: FileConversionOutcome) -> None:
        """Show the result of each file while the rest of the batch runs."""
        key = self._path_key(outcome.source_path)
        if key not in self._items:
            return
        self._running_files.pop(key, None)
        self._store_outcome(key, outcome)
        self._finished_count += 1
        if key in self._outcomes:
            self.strip.show_finished_file(outcome.succeeded)
            self.list.animate_status(self._items[key])
        if len(self._batch) > 1:
            self.setWindowTitle(f"{self._finished_count:,} of {len(self._batch):,} · {WINDOW_TITLE}")
        if self._items[key] is self._shown_item():
            self._show_selected_result()
        self._refresh_controls()
        if self._thread is not None:
            self._show_current_message()

    def _store_outcome(self, key: str, outcome: FileConversionOutcome) -> None:
        """Keep the result of a file and show it in its row."""
        if key in self._previous_results and not outcome.succeeded:
            # The result from before comes back: it may be the only copy by now.
            for store, value in self._previous_results[key]:
                store[key] = value
            if not is_cancelled(outcome.error):
                self._message_after_batch = (
                    f"{outcome.source_path.name} could not be converted again. The result from before is still here")
        elif is_cancelled(outcome.error):  # it waits again: the next Convert goes on with it
            self._outcomes.pop(key, None)
        else:
            self._outcomes[key] = outcome
            if messages.can_take_password(outcome.error):
                self._locked_files[key] = "password was not right" in outcome.error
            if outcome.succeeded and outcome.result.warnings:
                self._files_to_check[key] = outcome.source_path, len(outcome.result.warnings)
        self._refresh_row(key)

    @Slot(object)
    def _conversion_finished(self, batch: BatchConversionResult) -> None:
        """The batch is through; keeps the results that no ``file_done`` has brought before."""
        for outcome in batch.outcomes:
            key = self._path_key(outcome.source_path)
            if key in self._items and self._outcomes.get(key) is not outcome:
                self._store_outcome(key, outcome)
        self._finish_batch()

    @Slot(str)
    def _conversion_failed(self, error: str) -> None:
        """The batch broke off: all files without a result get this error."""
        for path in self._batch or self._files:
            key = self._path_key(path)
            if key in self._items and key not in self._outcomes:
                self._store_outcome(key, FileConversionOutcome(path, error=error))
        self._finish_batch()

    def _finish_batch(self) -> None:
        """All results are there; the thread ends a moment later, see ``_thread_finished``."""
        self._previous_results.clear()
        shown = self._shown_item()
        if shown is None or self._path_key(self._item_path(shown)) not in self._outcomes:
            self._select_first_result()
        self._show_selected_result()
        self._refresh_controls()
        if self._thread is None:
            self._show_current_message()
        QApplication.alert(self)  # blinks in the task bar when another window is in front

    def _select_first_result(self) -> None:
        """Select a converted file of the batch, if possible one with places to check, else a failed one."""
        to_check_first = sorted(self._batch, key=lambda path: self._path_key(path) not in self._files_to_check)
        keys = [self._path_key(path) for path in to_check_first or self._files]
        finished = [key for key in keys if key in self._outcomes]
        converted = [key for key in finished if self._outcomes[key].succeeded]
        if finished:
            self._select_only(self._items[(converted or finished)[0]])

    @Slot()
    def _thread_finished(self) -> None:
        """The batch is over, and the window can do something else again."""
        if self._thread is not None:
            self._thread.wait()  # it is still deleting its worker; letting go of that here meanwhile crashed the app
            self._thread.deleteLater()
        self._thread = self._worker = None
        self._running_files.clear()
        self._is_converter_prepared = False  # the batch ended its converter processes
        self.setWindowTitle(WINDOW_TITLE)
        self.strip.set_busy(False)
        self._refresh_controls()
        waiting = self._state_counts["waiting"]
        if self._is_stopping and waiting:
            done = self._unsaved_count() + self._state_counts["saved"]
            self.show_message(messages.stopped_message(done, waiting))
        elif self._message_after_batch:
            self.show_message((self._current_headline(), f"{self._message_after_batch}."))
        else:
            self._show_current_message()
        self._is_stopping, self._message_after_batch = False, ""
        if len(self._batch) == 1:
            key = self._path_key(self._batch[0])
            if self._locked_files.get(key):  # the password was wrong: the user can type it again
                self.list.focus_password_field(self._items[key])
        if self._is_closing:
            self.close()

    @Slot()
    def _cancel_pressed(self) -> None:
        # Cancel can appear under the mouse in the middle of a double click on Convert.
        double_click_seconds = QApplication.doubleClickInterval() / 1000
        if self._is_saving or monotonic() - self._batch_start_time > double_click_seconds:
            self._cancel()

    def _cancel(self) -> None:
        self._is_stopping = True
        if self.footer.second_button.hasFocus():  # the button goes off now, and the keyboard would go to any other one
            self.list.setFocus()
        if self._thread is not None:
            self._batch_converter.cancel()
            self._show_current_message()
        self._refresh_controls()

    # ---- saving

    @Slot()
    def _choose_output_directory(self) -> None:
        folder = self._open_file_dialog(
            QFileDialog.getExistingDirectory, "Choose the folder for the Markdown files", str(self._output_folder))
        if folder and not self._is_saving:
            self._set_output_folder(Path(folder))
            self._refresh_controls()
            self._show_current_message()

    @Slot(bool)
    def _choose_picture_place(self, beside: bool) -> None:
        """Pictures go inside the Markdown file, or in a folder beside it; the next start remembers that."""
        if not self._is_saving:
            self._pictures_beside = beside
            QSettings().setValue("window/pictures", "beside" if beside else "inside")
            self.footer.set_pictures_beside(beside)
            self._refresh_controls()
            self._show_current_message()

    def _is_saved_elsewhere(self, key: str) -> bool:
        """Whether a saved file is in another folder, or has its pictures in another place, than chosen now."""
        is_beside, picture_count = self._saved_pictures.get(key, (False, 0))
        is_in_other_folder = self._saved_paths[key].parent != self._output_folder
        return is_in_other_folder or bool(picture_count) and is_beside is not self._pictures_beside

    def _is_name_taken(self, target: Path) -> bool:
        """Whether saving would replace a file, or the folder for its pictures."""
        return long_path(target).exists() or self._would_replace_pictures(target)

    def _would_replace_pictures(self, target: Path) -> bool:
        return self._pictures_beside and long_path(pictures_folder_for(target)).exists()

    def _set_output_folder(self, folder: Path) -> None:
        """Save there from now on; the footer shows the folder without the part that leads to the user's own folder."""
        self._output_folder = Path(folder)
        home = Path.home()
        is_inside_home = self._output_folder.is_relative_to(home) and self._output_folder != home
        shown_path = self._output_folder.relative_to(home) if is_inside_home else self._output_folder
        self.footer.folder_label.setText(str(shown_path))
        self.footer.folder_label.setToolTip(tooltip_html(str(self._output_folder)))

    @Slot()
    def _open_output_folder(self) -> None:
        """Open the folder of the selected file, or of the last saved one; another folder may be chosen by now."""
        if not self._saved_paths:
            return
        shown = self._shown_item()
        key = self._path_key(self._item_path(shown)) if shown is not None else None
        last_saved_path = next(reversed(self._saved_paths.values()))
        folder = self._saved_paths.get(key, last_saved_path).parent
        # The "/" at the end keeps Windows from starting a program "Report.bat" beside the folder "Report".
        if not folder.is_dir() or not QDesktopServices.openUrl(QUrl.fromLocalFile(f"{folder}/")):
            self._show_problem(
                f"The folder {folder.name or folder} could not be opened. Choose another one, then save again.")

    @Slot()
    def _save_all(self) -> None:
        """Write all converted files that are not in the chosen folder yet; asks before it replaces other files."""
        if self._is_busy():
            return
        outcomes = [self._outcomes.get(self._path_key(path)) for path in self._files]
        converted = [outcome for outcome in outcomes if outcome is not None and outcome.succeeded]
        if not converted:
            return
        folder = self._output_folder
        try:
            long_path(folder).mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            _row, reason = messages.save_failure_message(exc, folder)
            self.show_message(messages.not_saved_message(0, len(converted), reason), is_bad=True)
            return

        target_by_key = choose_output_paths((outcome.source_path for outcome in converted), folder, self._saved_paths)
        to_save = []
        for outcome in converted:
            key = self._path_key(outcome.source_path)
            if self._needs_saving(key, target_by_key[key]):
                to_save.append(outcome)
        if not to_save:  # a second click on Save must not end in a question about replacing files
            self.show_message((self._current_headline(), f"Already saved in {folder.name or folder}."))
            return
        keys = [self._path_key(outcome.source_path) for outcome in to_save]
        existing = {key for key in keys if self._is_name_taken(target_by_key[key])}
        overwrite = False
        if existing:
            answer = self._ask_about_existing_files(
                folder, [target for key, target in target_by_key.items() if key in existing])
            if answer == 2:
                return
            overwrite = answer == 0

        saved_count, failures = self._save_with_progress(to_save, target_by_key, existing, overwrite)
        self._report_saved(len(to_save), saved_count, failures, has_kept_files=bool(existing) and not overwrite)
        if self._is_closing:
            self.close()

    def _needs_saving(self, key: str, target: Path) -> bool:
        """Whether a converted file is new, was saved in another place, or was deleted since."""
        return key not in self._saved_paths or self._is_saved_elsewhere(key) or not long_path(target).exists()

    def _ask_about_existing_files(self, folder: Path, existing_targets: list[Path]) -> int:
        """0: replace them, 1: save only the files with new names, 2: cancel."""
        names = []
        for target in existing_targets:
            if long_path(target).exists():
                names.append(target.name)
            if self._would_replace_pictures(target):
                names.append(f"the pictures in {pictures_folder_for(target).name}")
        examples = ", ".join(map(messages.one_line, names[:3])) + (" and others" if len(names) > 3 else "")
        return self._ask(
            "Files with these names exist",
            f"In {messages.one_line(str(folder))} this would replace {examples}.",
            "Replace", "Save only new names", "Cancel", default_answer=1,
        )

    def _save_with_progress(self, to_save: list[FileConversionOutcome], target_by_key: dict[str, Path],
                            existing: set[str], overwrite: bool) -> tuple[int, list[str]]:
        """Write the files while the footer shows the progress; returns what ``_write_files`` returns."""
        self._is_saving, self._is_stopping = True, False
        focused = QApplication.focusWidget()
        self._refresh_controls()
        try:
            saved_count, failures = self._write_files(to_save, target_by_key, existing, overwrite)
        finally:
            self._is_saving = self._is_stopping = False
        if saved_count:
            self.strip.show_saved_files(saved_count)
        self._show_selected_result()
        self._refresh_controls()
        if focused is not None and focused.isVisible() and focused.isEnabled():  # the progress had taken its place
            focused.setFocus(Qt.FocusReason.OtherFocusReason)
        return saved_count, failures

    def _report_saved(self, file_count: int, saved_count: int, failures: list[str], has_kept_files: bool) -> None:
        """Say how saving ended. ``has_kept_files``: the user did not let it replace files with the same names."""
        rest = file_count - saved_count - len(failures)
        if failures:
            self.show_message(messages.not_saved_message(saved_count, len(failures), failures[0]), is_bad=True)
        elif saved_count and rest:
            self.show_message((f"{saved_count:,} saved, {rest:,} not saved",
                               "The others are still here. Press Save to go on with them."))
        elif saved_count or not rest:
            self._show_current_message()
        elif has_kept_files:
            self.show_message((self._current_headline(),
                               "Nothing was saved: files with these names exist. Choose another folder."))

    def _write_files(self, to_save: list[FileConversionOutcome], target_by_key: dict[str, Path],
                     existing: set[str], overwrite: bool) -> tuple[int, list[str]]:
        """Write the results; returns how many were saved, and a sentence for each one that could not be written.

        Without ``overwrite``, files whose names are taken are left out. A slow disk takes its time, so the window
        handles its events in between.
        """
        saved_count, failures, last_shown = 0, [], monotonic()

        def keep_window_alive() -> None:
            nonlocal last_shown
            if monotonic() - last_shown > 0.1:
                progress = f"{saved_count:,} of {len(to_save):,} saved"
                self.footer.show_progress(saved_count, len(to_save), progress)
                QApplication.processEvents()
                last_shown = monotonic()

        for outcome in to_save:
            if self._is_stopping:
                break
            key = self._path_key(outcome.source_path)
            if key in existing and not overwrite:
                continue
            markdown = self._read_markdown(outcome)
            if markdown is None:
                continue
            target = target_by_key[key]
            try:
                if self._pictures_beside:
                    picture_count = export_with_pictures(
                        markdown, target, overwrite=key in existing, after_picture=keep_window_alive)
                else:
                    self._exporter.export(markdown, target, overwrite=key in existing)
                    picture_count = markdown.count("data:image/")
            except (OSError, MemoryError) as exc:
                # Neither the error nor its cause may get another name here. It would keep this call alive with all its
                # results, and their copies on the disk, after the list is cleared.
                failures.append(self._mark_not_saved(key, target, exc))
            else:
                saved_count += 1
                self._saved_paths[key] = target
                self._saved_pictures[key] = (self._pictures_beside, picture_count)
                self._refresh_row(key)
            keep_window_alive()
        return saved_count, failures

    def _mark_not_saved(self, key: str, target: Path, error: OSError | MemoryError) -> str:
        """Show in the row that its file could not be written; returns the sentence for the strip."""
        if isinstance(error, MemoryError):
            reason = sentence = "Not enough free memory. Close other programs, then save again."
        else:
            # The exporter puts plain words into a new error; the one of Windows is the cause of it.
            windows_error = error.__cause__ if isinstance(error.__cause__, OSError) else error
            reason, sentence = messages.save_failure_message(windows_error, target.parent)
        self._saved_paths.pop(key, None)
        self._saved_pictures.pop(key, None)
        hint = f"{target}: {getattr(error, 'strerror', None) or error}"
        self._set_item_state(self._items[key], "not_saved", "Not saved", reason, hint)
        return sentence

    # ---- the buttons of the footer, and the numbers

    @Slot()
    def _run_main_action(self) -> None:
        """Ctrl+Enter does what the golden button does."""
        if not self._is_busy():
            self._run_action(self._main_action)

    def _run_action(self, name: str) -> None:
        actions = {
            "convert": self._start_conversion,
            "save": self._save_all,
            "open": self._open_output_folder,
            "retry": self._retry_failed,
            "clear": self._clear_files,
            "unlock": self._go_to_password_field,
            "cancel": self._cancel_pressed,
        }
        if name in actions:
            actions[name]()

    def _refresh_controls(self) -> None:
        """Bring every number and button in line with the state of the list."""
        counts, is_empty = self._state_counts, not self._files
        self.strip.set_counts(len(self._files), counts["waiting"], self._unsaved_count(), counts["check"],
                              counts["failed"], counts["saved"])  # a file that could not be saved still counts as converted
        is_invitation_shown = not self.list_panel.invitation.isHidden()
        if is_invitation_shown != is_empty:
            self.list_panel.set_empty(is_empty)
            # The button with the keyboard focus may be hidden by now.
            files_button = self.list_panel.invitation.files_button if is_empty else self.list_panel.files_button
            files_button.setFocus(Qt.FocusReason.MouseFocusReason)
        self._refresh_list_footer()
        self.result.set_busy(self._is_busy())
        if self._is_busy():
            self._show_cancel_button()
        else:
            self._show_next_step()

    def _show_cancel_button(self) -> None:
        """While files are converted or saved, the progress takes the place of the golden button."""
        self._main_action, self._second_action = "", "cancel"
        self.footer.show_second_button(
            "Stopping…" if self._is_stopping else "Cancel", "cross",
            "Stop now. Finished files are kept, and the next step goes on with the rest.",
            disabled_reason=("The app is letting go of the files it was reading. This takes a moment."
                             if self._is_stopping else ""))
        if self._is_saving:
            self.footer.show_progress(0, 1, "Saving")
        else:
            self._show_batch_progress()

    def _show_next_step(self) -> None:
        """Choose what the golden button and the one beside it do: first convert, then save, then open the folder."""
        counts = self._state_counts
        unsaved = self._unsaved_count()
        retry_count = counts["failed"] - len(self._locked_files)  # a locked file would only ask for its password again
        retry = None
        if retry_count > 0:
            retry = ("retry", f"Try {retry_count:,} again", "retry", "Convert the failed files once more (F5)")

        if not self._files:
            self._show_main_action("", "Convert", "pen", "", off="Add files first")
            is_searching = self._document_search is not None
            self._show_second_action(("clear", "Stop", "cross", "Stop looking for files") if is_searching else None)
            return
        if counts["waiting"]:
            self._show_main_action("convert", f"Convert {count_text(counts['waiting'], 'file')}", "pen",
                                   "Convert the waiting files on this computer (Ctrl+Enter)")
            save = ("save", f"Save {unsaved:,}", "save", "Save the files that are converted (Ctrl+S)")
            self._show_second_action(save if unsaved else retry)
            return
        to_save = unsaved + sum(map(self._is_saved_elsewhere, self._saved_paths))
        if to_save:
            self._show_main_action("save", f"Save {count_text(to_save, 'file')}", "save",
                                   "Save every converted file as Markdown in the folder on the left (Ctrl+S)")
            self._show_second_action(retry)
        elif counts["saved"]:
            self._show_main_action("open", "Open folder", "open",
                                   "Show the saved files in Windows Explorer (Ctrl+Enter)")
            self._show_second_action(retry or (
                "clear", "New batch", "file", "Empty the list and start again; the documents stay where they are"))
        elif retry:
            self._show_main_action(*retry)
            self._show_second_action(None)
        else:
            self._show_main_action("unlock", "Enter password", "next",
                                   "Go to the password field in the list (Ctrl+Enter)")
            self._show_second_action(None)

    def _show_main_action(self, action: str, text: str, icon: str, hint: str, off: str = "") -> None:
        """Give the golden button an action of ``_run_action``. ``off`` says why it cannot be pressed."""
        self._main_action = action
        self.footer.show_next_step(text, icon, hint, disabled_reason=off)

    def _show_second_action(self, button: tuple[str, str, str, str] | None) -> None:
        """The button beside the golden one: its action, text, icon and hint; None hides it."""
        if button is None:
            self._second_action = ""
            self.footer.show_second_button()
        else:
            self._second_action, text, icon, hint = button
            self.footer.show_second_button(text, icon, hint)

    def _show_batch_progress(self) -> None:
        """Count the files that are done, and the parts that are done of those at work."""
        running_share = sum(done / total if total else 0 for _name, done, total in self._running_files.values())
        self.footer.show_progress(self._finished_count + running_share, len(self._batch),
                                  f"{self._finished_count:,} of {len(self._batch):,} done")

    def _refresh_list_footer(self) -> None:
        """The line below the list: how many files, and the buttons for failed, selected and all files."""
        list_panel = self.list_panel
        busy_hint = BUSY_HINT if self._is_busy() else ""
        selected_count = len(self.list.selectionModel().selectedRows())
        has_failures = bool(self._state_counts["failed"] + self._state_counts["not_saved"])
        if selected_count > 1:
            list_panel.count_label.setText(f"{selected_count:,} of {len(self._files):,} selected")
        else:
            list_panel.count_label.setText(f"{count_text(len(self._files), 'file')}, {size_text(self._total_bytes)}")
        list_panel.show_failed_button.setVisible(has_failures)
        # The compact layout has no room for the button and the number of files; how many are selected matters more.
        list_panel.count_label.setVisible(not (self.compact and has_failures and selected_count < 2))
        no_selection_hint = "" if selected_count else "Select a file in the list first."
        list_panel.remove_button.set_disabled_reason(busy_hint or no_selection_hint)
        list_panel.clear_button.set_disabled_reason(busy_hint)
        self.list.set_password_fields_disabled(busy_hint)

    # ---- closing

    @Slot()
    def _save_and_close(self) -> None:
        self._save_all()
        if not self._unsaved_count() and self.isVisible():
            self.close()

    def closeEvent(self, event: QCloseEvent) -> None:  # noqa: N802 - Qt override
        """Close when nothing is at work and nothing would be lost; else ask first."""
        event.ignore()
        if self._is_busy():
            if self._is_closing:  # it closes by itself as soon as the work has stopped
                return
            if self._thread is not None and not self._agrees_to_stop():
                return
            if self._is_busy():  # it may have finished while the question was open
                self._is_closing = True
                self._cancel()
                return
        self._is_closing = False
        if self._unsaved_count() and not self._agrees_to_lose_results():
            return
        self._document_search = None
        self._batch_converter.close()
        self.updater.window_closed()
        event.accept()

    def _agrees_to_stop(self) -> bool:
        """Ask whether the files at work may be stopped."""
        unsaved = self._unsaved_count()
        unsaved_note = f" {messages.unsaved_text(unsaved)} The app asks about that next." if unsaved else ""
        answer = self._ask(
            "Files are still converting",
            f"{self._finished_count:,} of {count_text(len(self._batch), 'file')} done.{unsaved_note} "
            "Stop the rest and close?",
            "Stop and close", "Keep converting", default_answer=1,
        )
        return answer == 0

    def _agrees_to_lose_results(self) -> bool:
        """Ask what to do with unsaved results. When they shall be saved, the window closes itself after that."""
        answer = self._ask(
            "Save before closing?",
            f"{messages.unsaved_text(self._unsaved_count())} Save in {self.footer.folder_label.text()}?",
            "Save and close", "Close without saving", "Go back",
        )
        if answer == 0:
            # Not in this event: Qt would take a second click on X for the end of it, whatever was saved by then.
            QTimer.singleShot(0, self._save_and_close)
        return answer == 1
