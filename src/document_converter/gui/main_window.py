"""The main window: files come in, get converted, are read on the right and saved."""

from __future__ import annotations

import os
from collections import Counter
from collections.abc import Iterable
from itertools import chain
from pathlib import Path
from time import monotonic

from PySide6.QtCore import QItemSelectionModel, QMimeData, QSettings, QSignalBlocker, QSize, QStandardPaths, Qt, QThread, QTimer, QUrl, Slot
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

TITLE = f"Hybrid Document to Markdown {__version__}"
PREFERRED_SIZE = QSize(1280, 820)
ROOMY = QSize(1180, 620)  # below it the small layout: less space around things, letters and keys keep their size
MOST_FILES = 10_000  # in one list; whoever drops a whole disk did not mean it
SIZE = Qt.ItemDataRole.UserRole + 1
LATER = "Not while files convert. Press Cancel, or wait until they are done."
UNSAVED = ("converted", "check", "not_saved")
NO_MEMORY = "There is not enough free memory for this large result. Close other programs, then select the file again."
GONE = "The result is gone from the temporary folder. Convert this file again."


def size_text(size: int) -> str:
    if size < 1024:
        return f"{size} B"
    if size < 1024 * 1024:
        return f"{size / 1024:,.1f} KB"
    return f"{size / (1024 * 1024):,.1f} MB"


def local_paths(mime: QMimeData) -> list[str]:
    return [url.toLocalFile() for url in mime.urls() if url.isLocalFile() and url.toLocalFile()]


class MainWindow(QMainWindow):
    """Coordinate file selection, conversion, preview, and export."""

    def __init__(self, batch_converter: BatchConverter | None = None, exporter: MarkdownExporter | None = None):
        super().__init__()
        self._batch_converter = batch_converter if batch_converter is not None else BatchConverter(
            options=ConversionOptions(pdf_mode="images", metadata_mode="omit", encoding="auto", text_mode="readable"))
        self._exporter = exporter if exporter is not None else MarkdownExporter()
        self._files: list[Path] = []
        self._items: dict[str, QTreeWidgetItem] = {}
        self._outcomes: dict[str, FileConversionOutcome] = {}
        self._saved: dict[str, Path] = {}
        self._pictures: dict[str, tuple[bool, int]] = {}  # of saved files: in a folder beside it, and how many
        self._beside = QSettings().value("window/pictures") == "beside"
        self._noted: dict[str, tuple[Path, int]] = {}  # the files with places worth a look, and how many
        self._locked: dict[str, bool] = {}  # files that wait for their password
        self._states: Counter = Counter()  # how many rows are in each state; counting them again takes too long
        self._bytes = 0
        self._running: dict[str, tuple[str, int, int]] = {}  # name, parts done, all parts
        self._batch: tuple[Path, ...] = ()
        self._incoming = None  # files that a running look through folders still brings
        self._left_out: Counter = Counter()
        self._unsaid = ""  # what was left out while files converted
        self._from = ""
        self._added = self._finished = 0
        self._started = 0.0
        self._prepared = False  # a parser process waits for the first file
        self._saving = self._stopping = self._closing = self._picking = False
        self._earlier: dict[str, list] = {}  # good results of files that are converted again
        self._update_title = ""
        self._step = self._second = ""  # what the gold key and its neighbour do
        self._source_folder = QStandardPaths.writableLocation(QStandardPaths.StandardLocation.DocumentsLocation)
        self._output = Path(self._source_folder or Path.home()) / "Markdown Output"
        self._thread: QThread | None = None
        self._worker: ConversionWorker | None = None
        self.updater = UpdateController(self, lambda *question: self._ask(*question))
        self.said = ("", "")  # headline and sentence of the strip

        self.setWindowTitle(TITLE)
        if APP_LOGO_PATH.exists():
            self.setWindowIcon(QIcon(str(APP_LOGO_PATH)))
        room = self.screen().availableSize() - QSize(16, 40)
        # A 1024 x 600 screen without title and task bar; with large scaling even less, and then it scrolls.
        self.setMinimumSize(QSize(1000, 530).boundedTo(room))
        load_theme_fonts()
        self.setFont(art.pixel_font())
        self.setStyleSheet(APP_STYLESHEET)
        self.setAcceptDrops(True)
        self._build()
        self._connect()
        self.footer.set_beside(self._beside)
        self._show_output_folder(self._output)
        self._show_selected()
        self._update()
        self._tell()
        self.resize(PREFERRED_SIZE.boundedTo(room))
        self.log.invitation.files_key.setFocus(Qt.FocusReason.MouseFocusReason)

    # ---- the parts

    def _build(self) -> None:
        root = QWidget()
        root.setObjectName("appRoot")
        root.setMinimumSize(1000, 530)  # a smaller screen scrolls
        scroll = QScrollArea()
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setWidgetResizable(True)
        scroll.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        scroll.setWidget(root)
        self.setCentralWidget(scroll)
        self.strip = StatusStrip()
        self.log = FileListPanel()
        self.list = self.log.list
        self.result = ResultPanel(self._markdown)
        self.footer = Footer()
        self._columns = QHBoxLayout()
        self._columns.addWidget(self.log)
        self._columns.addWidget(self.result)
        self._page = QVBoxLayout(root)
        self._page.setSpacing(0)
        self._top = QHBoxLayout()
        self._top.addWidget(self.strip)
        self._page.addLayout(self._top)
        self._page.addLayout(self._columns, stretch=1)
        self._page.addWidget(self.footer)
        self.compact: bool | None = None
        self._fit()

        self._intake = QTimer(self, singleShot=True)
        self._intake.timeout.connect(self._take_incoming)

    def _connect(self) -> None:
        log, footer = self.log, self.footer
        for key in (log.files_key, log.invitation.files_key):
            key.clicked.connect(lambda: self._choose_files())
        for key in (log.folder_key, log.invitation.folder_key):
            key.clicked.connect(self._choose_folder)
        for part in (log, log.invitation):
            part.kind_chosen.connect(self._choose_files)
        log.remove_key.clicked.connect(self._remove_selected)
        log.clear_key.clicked.connect(self._clear_files)
        log.failed_key.clicked.connect(self._show_next_failure)
        self.list.itemSelectionChanged.connect(self._selection_changed)
        self.list.itemActivated.connect(self._read_result)
        self.list.password_given.connect(self._unlock)
        self.list.word_clicked.connect(self._word_clicked)
        self.strip.failed_clicked.connect(self._show_next_failure)
        self.strip.check_clicked.connect(self._show_next_check)
        self.result.show_file.connect(self._show_file)
        self.result.retry.connect(self._retry)
        self.result.remove.connect(self._remove_file)
        self.result.said.connect(self._copy_said)
        footer.update_key.clicked.connect(self.updater.check)
        self.updater.said.connect(self._updater_said)
        self.updater.busy_changed.connect(lambda busy: footer.update_key.set_off("The update is on its way" if busy else ""))
        self.updater.ready.connect(self._close_for_update)
        footer.change.clicked.connect(self._choose_output_directory)
        footer.beside_changed.connect(self._choose_place)
        footer.next.clicked.connect(lambda: self._do(self._step))
        footer.second.clicked.connect(lambda: self._do(self._second))
        for keys, action in (("Ctrl+O", self._choose_files), ("Ctrl+Shift+O", self._choose_folder),
                             ("Ctrl+Return", self._next), ("Ctrl+Enter", self._next),
                             ("Ctrl+S", self._save_all), ("F5", self._retry_failed)):
            QShortcut(QKeySequence(keys), self, activated=action)
        QShortcut(QKeySequence("Delete"), self.list, activated=self._remove_selected,
                  context=Qt.ShortcutContext.WidgetShortcut)

    def resizeEvent(self, event) -> None:  # noqa: N802 - Qt override
        super().resizeEvent(event)
        self._fit()

    def _fit(self) -> None:
        """The small layout in a small window; the list and the pane take all other room."""
        compact = self.width() < ROOMY.width() or self.height() < ROOMY.height()
        room = max(self.width(), 900) - (24 if compact else 44)  # without edges and gap
        left = round(room * (0.55 if compact else 0.57) / 2) * 2  # even, for the pictures have pixels of 2 x 2
        self._columns.setStretch(0, left)
        self._columns.setStretch(1, room - left)
        if compact == self.compact:
            return
        self.compact = compact
        edge, gap = (8, 8) if compact else (16, 12)
        self._page.setContentsMargins(edge - 2, edge, edge, 6 if compact else 10)  # keys bring room for their ring
        self._top.setContentsMargins(2, 0, 0, 0)
        self._columns.setContentsMargins(2, gap, 0, 6 if compact else 10)
        self._columns.setSpacing(gap)
        for part in (self.strip, self.log, self.list, self.result, self.footer):
            part.set_compact(compact)
        if self.said[0]:
            self._update()
            self._tell()

    # ---- words

    def _say(self, words: tuple[str, str], bad: bool = False, ribbon: bool = False) -> None:
        """Headline and sentence of the strip; a screen reader speaks them."""
        self.said = words
        self.strip.say(*words, ribbon=ribbon, bad=bad)
        if QAccessible.isActive() and not self._running:  # not every page of a long file
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, ". ".join(words)))

    def _complain(self, sentence: str) -> None:
        """A problem that belongs to no row, under the headline that was there."""
        self._say((self._story()[0][0], sentence), bad=True)

    @Slot(str)
    def _copy_said(self, words: str) -> None:
        if words != "Copied.":
            self._complain(words)
        elif QAccessible.isActive():
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, words))

    def _tell(self) -> None:
        words, bad, ribbon = self._story()
        self._say(words, bad, ribbon)

    def _story(self) -> tuple[tuple[str, str], bool, bool]:
        """What the state of the list says: headline and sentence, whether it is bad news, and the ribbon."""
        states, letters = self._states, 35 if self.compact else 49 if self.width() >= 1360 else 47
        if self._thread is not None:
            if self._stopping:
                return messages.stopping_message(), False, False
            return messages.converting_message(list(self._running.values()), len(self._batch), letters), False, False
        if not self._files:
            return messages.empty_list_message(), False, False
        if states["waiting"]:
            return messages.ready_message(self._in_state("waiting")), False, False
        failed = [(path.name, self._outcomes[self._path_key(path)].error or "") for path in self._in_state("failed")]
        unsaved = states["converted"] + states["check"] + states["not_saved"]
        if failed or unsaved:
            return messages.finished_message(unsaved + states["saved"], states["check"], failed, letters, on_disk=not unsaved), bool(failed), False
        folder = next(reversed(self._saved.values())).parent if self._saved else self._output
        pictures = sum(number for beside, number in self._pictures.values() if beside)
        return messages.saved_message(states["saved"], folder, pictures, letters), False, True

    def _ask(self, title: str, text: str, *answers: str, enter: int = 0) -> int:
        """The number of the answer; Enter means the one at ``enter``, Esc the last one."""
        return questions.ask_question(self, title, text, *answers, enter=enter)

    @Slot(str, str, bool)
    def _updater_said(self, title: str, words: str, bad: bool) -> None:
        """The counter of the download goes on only where it stands: another message may tell of files not saved."""
        if bad or not self._busy() and (title != self._update_title or self.said[0] == title):
            self._say((title, words), bad)
        self._update_title = title

    @Slot()
    def _close_for_update(self) -> None:
        if not self._picking and QApplication.activeModalWidget() is None:  # else it is installed when the user closes the window
            self.close()

    def _pick(self, dialog, *arguments):
        """What the user chooses in a dialog of Windows, which must not lose its window."""
        self._picking = True
        try:
            return dialog(self, *arguments)
        finally:
            self._picking = False

    # ---- files come in

    @Slot()
    @Slot(int)
    def _choose_files(self, kind: int = 0) -> None:
        filters = file_filters()
        paths, _ = self._pick(
            QFileDialog.getOpenFileNames, "Add files", self._source_folder, ";;".join(filters), filters[kind],
            QFileDialog.Option.HideNameFilterDetails)
        if paths:
            self._source_folder = str(Path(paths[0]).parent)
            self.add_files(paths)

    @Slot()
    def _choose_folder(self) -> None:
        folder = self._pick(QFileDialog.getExistingDirectory, "Add a folder with documents", self._source_folder)
        if folder:
            self._source_folder = folder
            self.add_files([folder])

    def dragEnterEvent(self, event) -> None:  # noqa: N802 - Qt override
        paths = map(Path, local_paths(event.mimeData()))
        # An address on a server is not looked at before the drop: Windows would sign in there.
        if any(str(path).startswith("\\\\") or path.is_dir() or next(find_documents([path], Counter()), None) for path in paths):
            event.acceptProposedAction()
            self.log.set_dragging(True)
        else:
            event.ignore()

    def dragMoveEvent(self, event) -> None:  # noqa: N802 - Qt override
        event.acceptProposedAction()

    def dragLeaveEvent(self, event) -> None:  # noqa: N802 - Qt override
        self.log.set_dragging(False)

    def dropEvent(self, event) -> None:  # noqa: N802 - Qt override
        self.log.set_dragging(False)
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
        if self._incoming is not None:
            self._incoming, self._from = chain(self._incoming, found), ""
            return
        self._left_out.clear()
        self._added = 0
        self._from = paths[0].name if len(paths) == 1 and paths[0].is_dir() else ""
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
            if self._thread is None:
                self._say(messages.searching_message(self._added))
                if not self._files:
                    self._update()  # the key Stop
            self._intake.start()
            return
        self._incoming = None
        if not self._files:
            self._update()
        self._report_added(full)

    def _append_rows(self, paths: Iterable[Path]) -> None:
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
            item.setData(0, Qt.ItemDataRole.UserRole, str(resolved))
            item.setData(0, SIZE, size)
            self._set_state(item, "waiting", "Waiting")
            items.append(item)
            self._files.append(resolved)
            self._items[key] = item
            self._bytes += size
        if not items:
            return
        first = not self.list.topLevelItemCount()
        self.list.addTopLevelItems(items)
        self.list.mark_new(items)
        if first:
            self._show_selected()
        self.strip.added()
        self._added += len(items)
        if not self._prepared and self._thread is None:
            self._prepared = True
            self._batch_converter.prepare(self._files[-len(items)].suffix)
        self._update()

    def _report_added(self, full: bool) -> None:
        left_out = left_out_summary(self._left_out)
        if self._thread is not None:  # they wait for the next Convert; the strip goes on with the files at work
            self._unsaid = left_out or self._unsaid
            return
        if full:
            self._say(messages.list_full_message(len(self._files)))
        elif self._added and (left_out or self._from):
            added = f"Added {count_text(self._added, 'file')}" + (f" from {messages.shorten_middle(self._from, 24)}" if self._from else "")
            self._say(messages.ready_message(self._in_state("waiting"), added, left_out))
        elif self._added:
            self._tell()
        elif set(+self._left_out) == {ALREADY_LISTED}:
            self._say((self._story()[0][0], "Those files are already in the list."))
        else:
            self._say(messages.nothing_added_message(left_out), bad=True)

    # ---- rows

    def _path_key(self, path: Path) -> str:
        """One key for each file as Windows tells files apart; ``casefold`` would take ß for ss."""
        key = os.path.normcase(path)
        return key if key in self._items else os.path.normcase(path.resolve())

    @staticmethod
    def _item_path(item: QTreeWidgetItem) -> Path:
        return Path(item.data(0, Qt.ItemDataRole.UserRole))

    def _in_state(self, *states: str) -> list[Path]:
        return [path for path, item in zip(self._files, self._items.values()) if item.data(0, STATE_ROLE) in states]

    def _set_state(self, item: QTreeWidgetItem, state: str, word: str, reason: str = "", hint: str = "") -> None:
        before = item.data(0, STATE_ROLE)
        if before:
            self._states[before] -= 1
        self._states[state] += 1
        for role, value in ((STATUS_WORD_ROLE, word), (REASON_ROLE, reason), (DONE_ROLE, 0), (TOTAL_ROLE, 0), (STATE_ROLE, state)):
            if item.data(0, role) != value:
                item.setData(0, role, value)
        item.setData(0, Qt.ItemDataRole.AccessibleTextRole, ", ".join(filter(None, (item.text(0), word, reason))))
        item.setToolTip(0, tooltip_html("\n".join(filter(None, (item.data(0, Qt.ItemDataRole.UserRole), hint or reason)))))

    def _show_state(self, key: str) -> None:
        """The row of a file whose outcome is known."""
        item, outcome = self._items[key], self._outcomes.get(key)
        if key not in self._locked:
            self.list.unlock(item)
        if outcome is None:
            self._set_state(item, "waiting", "Waiting")
        elif not outcome.succeeded:
            reason = messages.explain_failure(outcome.error, item.text(0))
            words = "Wrong password" if self._locked.get(key) else "Needs a password"
            self._set_state(item, "failed", "Failed", "" if key in self._locked else reason.row, messages.plain_error_text(outcome.error, item.text(0)))
            if key in self._locked:
                self.list.lock(item, words)  # the line with the field shows the words
                item.setData(0, Qt.ItemDataRole.AccessibleTextRole, f"{item.text(0)}, Failed, {words}")
        else:
            notes = outcome.result.warnings
            places = f"{len(notes):,} to check" if notes else ""
            hint = "\n".join(("Worth a look, these are not errors:", *notes)) if notes else ""
            if key in self._saved:
                self._set_state(item, "saved", f"Saved, {places}" if places else "Saved", hint=f"{self._saved[key]}\n{hint}".strip())
            else:
                self._set_state(item, "check" if notes else "converted", places or "Converted", hint=hint)

    def _shown_item(self) -> QTreeWidgetItem | None:
        """The selected row whose result is on the right."""
        current = self.list.currentItem()
        if current is not None and current.isSelected():
            return current
        return next(iter(self.list.selectedItems()), None)

    @Slot()
    def _selection_changed(self) -> None:
        self._show_selected()
        self._update_foot()

    @Slot()
    def _read_result(self) -> None:
        """Enter on a row goes on to its text."""
        self.result.tabs.setFocus()

    @Slot(object)
    def _word_clicked(self, item: QTreeWidgetItem) -> None:
        self._select(item, "check" if item.data(0, STATE_ROLE) in ("check", "saved") else "happened")

    @Slot(str)
    def _show_file(self, path: str) -> None:
        item = self._items.get(self._path_key(Path(path)))
        if item is not None:
            self._select(item, "check")

    def _make_current(self, item: QTreeWidgetItem) -> None:
        """Select this row only, also while Ctrl or Shift is down for a short cut."""
        self.list.setCurrentItem(item, 0, QItemSelectionModel.SelectionFlag.ClearAndSelect | QItemSelectionModel.SelectionFlag.Rows)

    def _select(self, item: QTreeWidgetItem, tab: str) -> None:
        self._make_current(item)
        self.list.scrollToItem(item)
        self.result.open_tab(tab)

    def _show_next(self, tab: str, *states: str) -> None:
        """Select the next row in one of the states, starting again at the top after the last one."""
        rows = [row for row, item in enumerate(self._items.values()) if item.data(0, STATE_ROLE) in states]
        if rows:
            shown = self._shown_item()
            now = self.list.indexOfTopLevelItem(shown) if shown is not None else -1
            self._select(self.list.topLevelItem(next((row for row in rows if row > now), rows[0])), tab)

    @Slot()
    def _show_next_failure(self) -> None:
        self._show_next("happened", "failed", "not_saved")

    @Slot()
    def _show_next_check(self) -> None:
        self._show_next("check", "check")

    @Slot(str)
    def _remove_file(self, path: str) -> None:
        """The key in the panel: this one file, whatever else is selected."""
        item = self._items.get(self._path_key(Path(path)))
        if item is not None and not self._busy():
            self._make_current(item)
            self._remove_selected()

    @Slot()
    def _remove_selected(self) -> None:
        selected = self.list.selectedItems()
        if not selected or self._busy():
            return
        unsaved = sum(item.data(0, STATE_ROLE) in UNSAVED for item in selected)
        if unsaved > 1 and self._ask(
            "Remove these files?",
            f"{messages.unsaved_text(unsaved)} The results are lost when you remove them; the documents stay where they are.",
            "Remove them", "Go back", enter=1,
        ):
            return
        row = min(self.list.indexOfTopLevelItem(item) for item in selected)
        with QSignalBlocker(self.list):  # or each removed row would show the result of the next one
            for item in selected:
                key = self._path_key(self._item_path(item))
                self._states[item.data(0, STATE_ROLE)] -= 1
                self._bytes -= item.data(0, SIZE) or 0
                for known in (self._items, self._outcomes, self._saved, self._pictures, self._noted, self._locked):
                    known.pop(key, None)
            # All out and the others in again: taking thousands of rows one by one froze the window.
            self.list.invisibleRootItem().takeChildren()
            self.list.addTopLevelItems(list(self._items.values()))
            for key in self._locked:  # its password field went with the row
                self._show_state(key)
            self._files = [path for path in self._files if os.path.normcase(path) in self._items]
            self.list.clearSelection()
            if self._files:
                self._make_current(self.list.topLevelItem(min(row, len(self._files) - 1)))
        self._show_selected()
        self._update()
        self._tell()

    @Slot()
    def _clear_files(self) -> None:
        if self._busy():
            return
        unsaved = self._unsaved()
        if unsaved and self._ask(
            "Clear the list?",
            f"{messages.unsaved_text(unsaved)} The results are lost when you clear the list; "
            "the documents stay where they are.",
            "Clear the list", "Go back", enter=1,
        ):
            return
        self._incoming = None
        with QSignalBlocker(self.list):
            self.list.clear()
        for known in (self._files, self._items, self._outcomes, self._saved, self._pictures, self._noted, self._locked, self._states):
            known.clear()
        self._bytes = 0
        self._prepared = False
        self._show_selected()
        self._update()
        self._tell()

    def _unsaved(self) -> int:
        return sum(self._states[state] for state in UNSAVED)

    # ---- the result on the right

    @Slot()
    def _show_selected(self) -> None:
        item = self._shown_item()
        self._offer_checks()
        if item is None:
            self.result.show_result(None, None, "empty" if not self._files else "none" if self._outcomes else "waiting")
            return
        path = self._item_path(item)
        key = self._path_key(path)
        outcome = self._outcomes.get(key)
        self.result.show_result(path, outcome, item.data(0, STATE_ROLE), self._facts(path, item))
        if item.data(0, TOTAL_ROLE):  # its next page may take a while
            self.result.set_progress(item.data(0, DONE_ROLE), item.data(0, TOTAL_ROLE))
        if outcome is not None and self._outcomes.get(key) is not outcome:  # its text has left the disk
            self.result.show_result(path, self._outcomes[key], item.data(0, STATE_ROLE), self._facts(path, item))

    def _offer_checks(self) -> None:
        """All files with notes, in the order of the list, beginning after the shown one."""
        item = self._shown_item()
        now = self.list.indexOfTopLevelItem(item) if item is not None else -1
        noted = [(row > now, *self._noted[key]) for row, key in enumerate(self._items) if key in self._noted]
        self.result.set_to_check({path: notes for after in (True, False) for late, path, notes in noted if late is after})

    def _facts(self, path: Path, item: QTreeWidgetItem) -> list[tuple[str, str]]:
        key = self._path_key(path)
        output, (beside, pictures) = self._saved.get(key), self._pictures.get(key, (False, 0))
        facts = [("Source", str(path)), ("Size", size_text(item.data(0, SIZE) or 0)), ("Status", item.data(0, STATUS_WORD_ROLE) or "Converting"),
                 ("Output", str(output or "not saved yet"))]
        if output and beside and pictures:
            facts.append(("Beside it", f"{pictures_folder_for(output).name} with {count_text(pictures, 'picture')}"))
        return facts + ([("Not saved", item.data(0, REASON_ROLE))] if item.data(0, STATE_ROLE) == "not_saved" else [])

    def _markdown(self, outcome: FileConversionOutcome) -> str | None:
        """The result; None when Windows or a cleaner has emptied the temporary folder."""
        try:
            return outcome.result.markdown
        except OSError:
            key = self._path_key(outcome.source_path)
            self._outcomes[key] = FileConversionOutcome(outcome.source_path, error=GONE)
            self._saved.pop(key, None)
            self._noted.pop(key, None)
            self._show_state(key)
            self._update()
            self._tell()
            return None
        except MemoryError:  # the result itself is still there
            self._complain(NO_MEMORY)
            return None

    # ---- converting

    def _busy(self) -> bool:
        return self._saving or self._thread is not None

    @Slot()
    def _retry_failed(self) -> None:
        """All that failed, but not what would only ask for its password again."""
        self._convert([path for path in self._in_state("failed") if self._path_key(path) not in self._locked])

    @Slot(str)
    def _retry(self, path: str) -> None:
        """The key in the panel; a locked file needs its password first."""
        if self._path_key(Path(path)) in self._locked:
            self._ask_password()
        else:
            self._convert([Path(path)])

    @Slot(object, str)
    def _unlock(self, item: QTreeWidgetItem, password: str) -> None:
        """Convert this file with its password, which nothing here keeps."""
        if not self._busy():
            path = self._item_path(item)
            self._batch_converter.unlock(path, password)
            self._convert([path])

    @Slot()
    def _ask_password(self) -> None:
        """Go to the field of the selected locked file, or of the first one."""
        shown = self._shown_item()
        key = self._path_key(self._item_path(shown)) if shown is not None else ""
        item = self._items[key if key in self._locked else next(iter(self._locked))]
        self._select(item, "happened")
        self.list.to_field(item)

    @Slot()
    def _start_conversion(self) -> None:
        self._convert(self._in_state("waiting"))

    def _convert(self, paths: Iterable[Path]) -> None:
        if self._busy():
            return
        self._batch = tuple(path for path in paths if self._path_key(path) in self._items)
        if not self._batch:
            return
        self._finished, self._stopping = 0, False
        self._running.clear()
        for path in self._batch:
            key = self._path_key(path)
            if key in self._outcomes and self._outcomes[key].succeeded:
                self._earlier[key] = [(known, known[key]) for known in (self._outcomes, self._saved, self._pictures, self._noted) if key in known]
            for known in (self._outcomes, self._saved, self._pictures, self._noted, self._locked):
                known.pop(key, None)
            self._show_state(key)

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
        self._started = monotonic()
        # The key goes away: a second press of the same key must not reach Cancel.
        self.list.setFocus()
        self.strip.set_busy(True)
        self._show_selected()
        self._update()
        self._tell()
        self._thread.start()

    @Slot(object)
    def _file_started(self, path: Path) -> None:
        key = self._path_key(path)
        if key in self._items:
            self._running[key] = (path.name, 0, 0)
            self._set_state(self._items[key], "writing", "")
            self.strip.started()
            if self._items[key] is self._shown_item():
                self._show_selected()
            self._update()
            self._tell()

    @Slot(object, int, int)
    def _show_progress(self, path: Path, done: int, total: int) -> None:
        """Follow the pages, slides or sheets inside the file being converted."""
        key = self._path_key(path)
        item = self._items.get(key)
        if item is None or not total or item.data(0, STATE_ROLE) != "writing":
            return
        self._running[key] = (path.name, done, total)
        item.setData(0, TOTAL_ROLE, total)
        item.setData(0, DONE_ROLE, min(done, total))
        if item is self._shown_item():
            self.result.set_progress(done, total)
        self._show_batch()
        if not self._stopping:
            self._tell()

    @Slot(object)
    def _file_converted(self, outcome: FileConversionOutcome) -> None:
        """Show each file's result while the rest of the batch runs."""
        key = self._path_key(outcome.source_path)
        if key not in self._items:
            return
        self._running.pop(key, None)
        self._take_outcome(key, outcome)
        self._finished += 1
        if key in self._outcomes:
            self.strip.finished(outcome.succeeded)
            self.list.stamp(self._items[key])
        if len(self._batch) > 1:
            self.setWindowTitle(f"{self._finished:,} of {len(self._batch):,} · {TITLE}")
        if self._items[key] is self._shown_item():
            self._show_selected()
        self._update()
        if self._thread is not None:
            self._tell()

    def _take_outcome(self, key: str, outcome: FileConversionOutcome) -> None:
        if key in self._earlier and not outcome.succeeded:  # it may be the only copy by now
            for known, value in self._earlier[key]:
                known[key] = value
            if not is_cancelled(outcome.error):
                self._unsaid = f"{outcome.source_path.name} could not be converted again. The result from before is still here"
        elif is_cancelled(outcome.error):  # it waits again: Convert goes on with it
            self._outcomes.pop(key, None)
        else:
            self._outcomes[key] = outcome
            if messages.can_take_password(outcome.error):
                self._locked[key] = "password was not right" in outcome.error
            if outcome.succeeded and outcome.result.warnings:
                self._noted[key] = outcome.source_path, len(outcome.result.warnings)
        self._show_state(key)

    @Slot(object)
    def _conversion_finished(self, batch: BatchConversionResult) -> None:
        for outcome in batch.outcomes:
            key = self._path_key(outcome.source_path)
            if key in self._items and self._outcomes.get(key) is not outcome:
                self._take_outcome(key, outcome)
        self._after_batch()

    @Slot(str)
    def _conversion_failed(self, message: str) -> None:
        for path in self._batch or self._files:
            key = self._path_key(path)
            if key in self._items and key not in self._outcomes:  # what file_done reported stays
                self._take_outcome(key, FileConversionOutcome(path, error=message))
        self._after_batch()

    def _after_batch(self) -> None:
        self._earlier.clear()
        shown = self._shown_item()
        if shown is None or self._path_key(self._item_path(shown)) not in self._outcomes:
            order = sorted(self._batch, key=lambda path: self._path_key(path) not in self._noted) or self._files
            finished = [key for key in map(self._path_key, order) if key in self._outcomes]
            first = next((key for key in finished if self._outcomes[key].succeeded), next(iter(finished), None))
            if first is not None:
                self._make_current(self._items[first])
        self._show_selected()
        self._update()
        if self._thread is None:
            self._tell()
        QApplication.alert(self)  # blinks in the task bar when another window is in front

    @Slot()
    def _thread_finished(self) -> None:
        if self._thread is not None:
            self._thread.wait()  # it is still deleting its worker; letting go of that here meanwhile crashed the app
            self._thread.deleteLater()
        self._thread = self._worker = None
        self._running.clear()
        self._prepared = False  # the batch ended its parser processes
        self.setWindowTitle(TITLE)
        self.strip.set_busy(False)
        self._update()
        waiting = self._states["waiting"]
        if self._stopping and waiting:
            self._say(messages.stopped_message(self._unsaved() + self._states["saved"], waiting))
        elif self._unsaid:
            self._say((self._story()[0][0], f"{self._unsaid}."))
        else:
            self._tell()
        self._stopping, self._unsaid = False, ""
        if len(self._batch) == 1 and self._locked.get(key := self._path_key(self._batch[0])):
            self.list.to_field(self._items[key])  # the password was wrong: type it again
        if self._closing:
            self.close()

    @Slot()
    def _cancel_pressed(self) -> None:
        # Cancel can appear under the mouse in the middle of a double click on Convert.
        if self._saving or monotonic() - self._started > QApplication.doubleClickInterval() / 1000:
            self._cancel()

    def _cancel(self) -> None:
        self._stopping = True
        if self.footer.second.hasFocus():  # it goes off now, and the keyboard would land anywhere
            self.list.setFocus()
        if self._thread is not None:
            self._batch_converter.cancel()
            self._tell()
        self._update()

    # ---- saving

    @Slot()
    def _choose_output_directory(self) -> None:
        folder = self._pick(QFileDialog.getExistingDirectory, "Choose the folder for the Markdown files", str(self._output))
        if folder and not self._saving:
            self._show_output_folder(Path(folder))
            self._update()
            self._tell()

    @Slot(bool)
    def _choose_place(self, beside: bool) -> None:
        """Pictures inside the Markdown file, or in a folder beside it."""
        if not self._saving:
            self._beside = beside
            QSettings().setValue("window/pictures", "beside" if beside else "inside")
            self.footer.set_beside(beside)
            self._update()
            self._tell()

    def _elsewhere(self, key: str) -> bool:
        """Whether a saved file is in another folder, or has its pictures in another place, than chosen now."""
        beside, number = self._pictures.get(key, (False, 0))
        return self._saved[key].parent != self._output or bool(number) and beside is not self._beside

    def _taken(self, target: Path) -> bool:
        return long_path(target).exists() or self._beside and long_path(pictures_folder_for(target)).exists()

    def _show_output_folder(self, folder: Path) -> None:
        self._output = Path(folder)
        home = Path.home()
        inside = self._output.is_relative_to(home) and self._output != home
        self.footer.path.setText(str(self._output.relative_to(home) if inside else self._output))
        self.footer.path.setToolTip(tooltip_html(str(self._output)))

    @Slot()
    def _open_output_folder(self) -> None:
        """The folder of the selected file, or of the last one; another folder may be chosen by now."""
        if not self._saved:
            return
        shown = self._shown_item()
        key = self._path_key(self._item_path(shown)) if shown is not None else None
        folder = self._saved.get(key, next(reversed(self._saved.values()))).parent
        # The "/" at the end keeps Windows from starting a program "Report.bat" beside the folder "Report".
        if not folder.is_dir() or not QDesktopServices.openUrl(QUrl.fromLocalFile(f"{folder}/")):
            self._complain(f"The folder {folder.name or folder} could not be opened. Choose another one, then save again.")

    @Slot()
    def _save_all(self) -> None:
        if self._busy():
            return
        converted = [outcome for outcome in map(self._outcomes.get, map(self._path_key, self._files))
                     if outcome is not None and outcome.succeeded]
        if not converted:
            return
        folder = self._output
        try:
            long_path(folder).mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            self._say(messages.not_saved_message(0, len(converted), messages.save_failure_message(exc, folder)[1]), bad=True)
            return

        targets = choose_output_paths((outcome.source_path for outcome in converted), folder, self._saved)
        waiting = [outcome for outcome in converted  # what is new, and what was deleted since
                   if (key := self._path_key(outcome.source_path)) not in self._saved or self._elsewhere(key)
                   or not long_path(targets[key]).exists()]
        if not waiting:  # a second click on Save must not end in a question about replacing files
            self._say((self._story()[0][0], f"Already saved in {folder.name or folder}."))
            return
        existing = {key for key in (self._path_key(outcome.source_path) for outcome in waiting) if self._taken(targets[key])}
        overwrite = False
        if existing:
            names = [words for target in (targets[key] for key in targets if key in existing) for words, there in (
                         (target.name, long_path(target).exists()),
                         (f"the pictures in {pictures_folder_for(target).name}", self._beside and long_path(pictures_folder_for(target)).exists())) if there]
            answer = self._ask(
                "Files with these names exist",
                f"In {messages.one_line(str(folder))} this would replace "
                f"{', '.join(map(messages.one_line, names[:3]))}{' and others' if len(names) > 3 else ''}.",
                "Replace", "Save only new names", "Cancel", enter=1,
            )
            if answer == 2:
                return
            overwrite = answer == 0

        self._saving, self._stopping = True, False
        pressed = QApplication.focusWidget()
        self._update()
        try:
            saved, failures = self._save(waiting, targets, existing, overwrite)
        finally:
            self._saving = self._stopping = False
        if saved:
            self.strip.saved(saved)
        self._show_selected()
        self._update()
        if pressed is not None and pressed.isVisible() and pressed.isEnabled():  # the bar had taken its place
            pressed.setFocus(Qt.FocusReason.OtherFocusReason)
        rest = len(waiting) - saved - len(failures)
        if failures:
            self._say(messages.not_saved_message(saved, len(failures), failures[0]), bad=True)
        elif saved and rest:
            self._say((f"{saved:,} saved, {rest:,} not saved", "The others are still here. Press Save to go on with them."))
        elif saved or not rest:
            self._tell()
        elif existing and not overwrite:
            self._say((self._story()[0][0], "Nothing was saved: files with these names exist. Choose another folder."))
        if self._closing:
            self.close()

    def _save(self, waiting, targets: dict[str, Path], existing: set[str], overwrite: bool) -> tuple[int, list[str]]:
        """Write the results; the window stays alive in between, for a slow disk takes its time."""
        saved, failures, shown = 0, [], monotonic()

        def breathe():
            nonlocal shown
            if monotonic() - shown > 0.1:
                self.footer.show_progress(saved, len(waiting), f"{saved:,} of {len(waiting):,} saved")
                QApplication.processEvents()
                shown = monotonic()

        for outcome in waiting:
            if self._stopping:
                break
            key = self._path_key(outcome.source_path)
            markdown = self._markdown(outcome) if overwrite or key not in existing else None
            if markdown is None:
                continue
            try:
                if self._beside:
                    pictures = export_with_pictures(markdown, targets[key], overwrite=key in existing, after_picture=breathe)
                else:
                    self._exporter.export(markdown, targets[key], overwrite=key in existing)
                    pictures = markdown.count("data:image/")
            except (OSError, MemoryError) as exc:
                # The exporter puts plain words into a new error; the reason itself is behind it. No name for it here:
                # it would hold this call with all its results, and their copies on the disk, after the list is cleared.
                row, sentence = ("Not enough free memory. Close other programs, then save again.",) * 2 if isinstance(exc, MemoryError) else messages.save_failure_message(
                    exc.__cause__ if isinstance(exc.__cause__, OSError) else exc, targets[key].parent)
                failures.append(sentence)
                self._saved.pop(key, None)
                self._pictures.pop(key, None)
                self._set_state(self._items[key], "not_saved", "Not saved", row, f"{targets[key]}: {getattr(exc, 'strerror', None) or exc}")
            else:
                saved += 1
                self._saved[key], self._pictures[key] = targets[key], (self._beside, pictures)
                self._show_state(key)
            breathe()
        return saved, failures

    # ---- what can be done now

    @Slot()
    def _next(self) -> None:
        """Ctrl+Enter presses the gold key."""
        if not self._busy():
            self._do(self._step)

    def _do(self, step: str) -> None:
        action = {"convert": self._start_conversion, "save": self._save_all, "open": self._open_output_folder,
                  "retry": self._retry_failed, "clear": self._clear_files, "unlock": self._ask_password, "cancel": self._cancel_pressed}.get(step)
        if action:
            action()

    def _update(self) -> None:
        """Bring every number and key in line with the state of the list."""
        states, files = self._states, len(self._files)
        waiting, unsaved, failed, saved = states["waiting"], self._unsaved(), states["failed"], states["saved"]
        self.strip.count(files, waiting, unsaved, states["check"], failed, saved)  # what is not saved is still converted
        if self.log.invitation.isHidden() == (not files):
            self.log.set_empty(not files)  # what had the keyboard is gone with it
            (self.log.files_key if files else self.log.invitation.files_key).setFocus(Qt.FocusReason.MouseFocusReason)
        self._update_foot()
        self.result.set_busy(self._busy())

        footer = self.footer
        locked = len(self._locked)
        again = (f"Try {failed - locked:,} again", "retry", "Convert the failed files once more (F5)") if failed > locked else None
        if self._busy():
            self._step, self._second = "", "cancel"
            footer.show_second(
                "Stopping…" if self._stopping else "Cancel", "cross",
                "Stop now. Finished files are kept, and the next step goes on with the rest.",
                off="The app is letting go of the files it was reading. This takes a moment." if self._stopping else "")
            if self._saving:
                footer.show_progress(0, 1, "Saving")
            else:
                self._show_batch()
        elif not files:
            self._step = ""
            footer.show_step("Convert", "pen", "", off="Add files first")
            self._show_other(("clear", "Stop", "cross", "Stop looking for files") if self._incoming is not None else None)
        elif waiting:
            self._step = "convert"
            footer.show_step(f"Convert {count_text(waiting, 'file')}", "pen", "Convert the waiting files on this computer (Ctrl+Enter)")
            self._show_other(("save", f"Save {unsaved:,}", "save", "Save the files that are converted (Ctrl+S)") if unsaved
                             else again and ("retry", *again))
        elif unsaved := unsaved + sum(map(self._elsewhere, self._saved)):
            self._step = "save"
            footer.show_step(f"Save {count_text(unsaved, 'file')}", "save",
                             "Save every converted file as Markdown in the folder on the left (Ctrl+S)")
            self._show_other(again and ("retry", *again))
        elif saved:
            self._step = "open"
            footer.show_step("Open folder", "open", "Show the saved files in Windows Explorer (Ctrl+Enter)")
            self._show_other(("retry", *again) if again else (
                "clear", "New batch", "file", "Empty the list and start again; the documents stay where they are"))
        elif again:
            self._step = "retry"
            footer.show_step(*again)
            self._show_other(None)
        else:
            self._step = "unlock"
            footer.show_step("Enter password", "next", "Go to the password field in the list (Ctrl+Enter)")
            self._show_other(None)

    def _show_other(self, other: tuple[str, str, str, str] | None) -> None:
        self._second = other[0] if other else ""
        self.footer.show_second(*(other[1:] if other else ()))

    def _show_batch(self) -> None:
        """Files that are done, and the part of those at work."""
        parts = sum(done / total if total else 0 for _name, done, total in self._running.values())
        self.footer.show_progress(self._finished + parts, len(self._batch), f"{self._finished:,} of {len(self._batch):,} done")

    def _update_foot(self) -> None:
        log, busy, selected = self.log, self._busy(), len(self.list.selectionModel().selectedRows())
        stuck = bool(self._states["failed"] + self._states["not_saved"])
        log.count.setText(f"{selected:,} of {len(self._files):,} selected" if selected > 1
                          else f"{count_text(len(self._files), 'file')}, {size_text(self._bytes)}")
        log.failed_key.setVisible(stuck)
        log.count.setVisible(not (self.compact and stuck and selected < 2))
        log.remove_key.set_off(LATER if busy else "" if selected else "Select a file in the list first.")
        log.clear_key.set_off(LATER if busy else "")
        self.list.set_locks_off(LATER if busy else "")

    @Slot()
    def _save_and_close(self) -> None:
        self._save_all()
        if not self._unsaved() and self.isVisible():
            self.close()

    def closeEvent(self, event: QCloseEvent) -> None:  # noqa: N802 - Qt override
        event.ignore()
        if self._busy():
            if self._closing:  # it closes by itself as soon as the work has stopped
                return
            unsaved = self._unsaved()
            lost = f" {messages.unsaved_text(unsaved)} The app asks about that next." if unsaved else ""
            if self._thread is not None and self._ask(
                "Files are still converting",
                f"{self._finished:,} of {count_text(len(self._batch), 'file')} done.{lost} Stop the rest and close?",
                "Stop and close", "Keep converting", enter=1,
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
                f"{messages.unsaved_text(unsaved)} Save in {self.footer.path.text()}?",
                "Save and close", "Close without saving", "Go back",
            )
            if answer == 0:
                # Not in this event: Qt would take a second click on X for the end of it, whatever was saved by then.
                QTimer.singleShot(0, self._save_and_close)
            if answer != 1:
                return
        self._incoming = None
        self._batch_converter.close()
        self.updater.window_closed()
        event.accept()
