import gc
import os
import time
import weakref
from collections import Counter
from io import BytesIO
from pathlib import Path
from threading import Event

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
import threading
from PySide6.QtWidgets import QApplication
from PySide6.QtCore import QCoreApplication, QMimeData, QPoint, QPointF, QSettings, QSignalBlocker, QSize, QThread, QUrl, Qt
from PySide6.QtCore import QTimer
from PySide6.QtGui import QDesktopServices, QDragEnterEvent, QDragMoveEvent, QDropEvent
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QFileDialog, QLineEdit, QTreeWidgetItem

from document_converter.converters.office_package import RIGHTS_MANAGED_MESSAGE, PASSWORD_NEEDED_MESSAGE, UNKNOWN_ENCRYPTION_MESSAGE, WRONG_PASSWORD_MESSAGE
from document_converter.core.validator import SUPPORTED_FORMATS
from document_converter.core.models import (
    BatchConversionResult,
    ConversionResult,
    FileConversionOutcome,
)
from document_converter.gui.app import collect_garbage_in_this_thread
from document_converter.gui import main_window
from document_converter.gui.batch import choose_output_paths
from document_converter.gui.file_intake import FILE_KINDS, PICTURE_FOLDER, find_documents, file_filters
from document_converter.gui.main_window import BUSY_HINT, MainWindow
from document_converter.gui.file_list import DONE_ROLE, REASON_ROLE, TOTAL_ROLE, STATUS_WORD_ROLE
from document_converter.gui.messages import tooltip_html
from document_converter.services.batch_converter import BatchConverter
from document_converter.services.machine import long_path


@pytest.fixture(scope="module")
def app():
    app = QApplication.instance() or QApplication([])
    collect_garbage_in_this_thread(app)
    yield app
    gc.collect()
    gc.enable()


@pytest.fixture(autouse=True)
def prepared(monkeypatch):
    """The formats a window prepared for; no test needs a parser process for that."""
    extensions = []
    monkeypatch.setattr(BatchConverter, "prepare", lambda _self, extension: extensions.append(extension))
    return extensions


class _Questions(list):
    """Titles of the questions; ``on_enter`` holds what the Enter key would have answered."""


@pytest.fixture(autouse=True)
def asked(monkeypatch):
    """The questions of the window; each gets the answer that loses the results, as a test may."""
    questions, safe = _Questions(), []
    questions.on_enter = safe

    def answer(_self, title, _text, *answers, default_answer=0):
        questions.append(title)
        safe.append(answers[default_answer])
        return next(i for i, text in enumerate(answers)
                    if text in ("Clear the list", "Close without saving", "Stop and close", "Replace"))

    monkeypatch.setattr(MainWindow, "_ask", answer)
    return questions


@pytest.fixture(autouse=True)
def settings(tmp_path_factory):
    """Settings of the tests, not those of the user."""
    QCoreApplication.setOrganizationName("Tests of the window")
    QSettings.setDefaultFormat(QSettings.Format.IniFormat)
    QSettings.setPath(QSettings.Format.IniFormat, QSettings.Scope.UserScope, str(tmp_path_factory.mktemp("settings")))


@pytest.fixture
def window(app):
    widget = MainWindow()
    yield widget
    widget.close()


def create_files(tmp_path: Path, *names: str) -> list[Path]:
    paths = []
    for name in names:
        path = tmp_path / name
        path.write_text("content", encoding="utf-8")
        paths.append(path)
    return paths


def file_mime(*paths: Path) -> QMimeData:
    mime = QMimeData()
    mime.setUrls([QUrl.fromLocalFile(str(path)) for path in paths])
    return mime


def drop_event(mime: QMimeData) -> QDropEvent:
    event = QDropEvent(
        QPointF(10, 10),
        Qt.DropAction.CopyAction,
        mime,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
    )
    # QDropEvent keeps a native pointer, not a Python ownership reference.
    event._test_mime = mime
    return event


def test_bundled_pixel_fonts_are_loaded(window):
    from PySide6.QtGui import QFontDatabase

    families = QFontDatabase.families()
    assert "VT323" in families
    assert "Press Start 2P" in families


def test_gui_uses_compact_user_facing_pdf_profile(window):
    options = window._batch_converter._process_converter.options

    assert options.pdf_mode == "images"
    assert options.metadata_mode == "omit"


@pytest.mark.parametrize(
    "extension",
    [extension.lstrip(".") for extension in sorted(SUPPORTED_FORMATS)],
)
def test_drop_auto_detects_every_supported_extension(window, tmp_path, extension):
    source = create_files(tmp_path, f"Laporan café 01.{extension.upper()}")[0]
    event = drop_event(file_mime(source))

    window.dropEvent(event)

    assert event.isAccepted()
    assert window.list.topLevelItemCount() == 1
    assert window.list.topLevelItem(0).text(0) == source.name


@pytest.mark.filterwarnings("ignore:Function.*QDrag.*deprecated:DeprecationWarning")
def test_drag_events_accept_supported_local_file_and_show_feedback(window, tmp_path):
    source = create_files(tmp_path, "drag me.pdf")[0]
    mime = file_mime(source)
    enter = QDragEnterEvent(
        QPoint(10, 10), Qt.DropAction.CopyAction, mime,
        Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier,
    )
    move = QDragMoveEvent(
        QPoint(12, 12), Qt.DropAction.CopyAction, mime,
        Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier,
    )

    window.dragEnterEvent(enter)
    window.dragMoveEvent(move)

    assert enter.isAccepted() and move.isAccepted()
    assert window.list_panel.invitation.is_dragging and not window.list_panel.invitation.isHidden()
    window.dragLeaveEvent(None)
    assert not window.list_panel.invitation.is_dragging


@pytest.mark.filterwarnings("ignore:Function.*QDrag.*deprecated:DeprecationWarning")
def test_drag_rejects_non_url_and_unsupported_payloads(window, tmp_path):
    unsupported = create_files(tmp_path, "archive.zip")[0]
    for mime in (QMimeData(), file_mime(unsupported)):
        event = QDragEnterEvent(
            QPoint(10, 10), Qt.DropAction.CopyAction, mime,
            Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier,
        )
        window.dragEnterEvent(event)
        assert not event.isAccepted()


@pytest.mark.filterwarnings("ignore:Function.*QDrag.*deprecated:DeprecationWarning")
def test_a_server_is_not_asked_while_something_is_only_dragged_over_the_window(window, monkeypatch):
    mime = QMimeData()
    mime.setUrls([QUrl("file://server/share/x.docx")])
    asked = []
    monkeypatch.setattr(Path, "is_dir", lambda path, **_: asked.append(path) or False)
    monkeypatch.setattr(Path, "is_file", lambda path, **_: asked.append(path) or False)
    event = QDragEnterEvent(QPoint(10, 10), Qt.DropAction.CopyAction, mime,
                            Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier)
    window.dragEnterEvent(event)
    assert event.isAccepted() and not asked


def test_drop_accepts_same_type_batch_and_reports_skipped_files(window, tmp_path):
    first, second, unsupported = create_files(
        tmp_path, "one file.PDF", "dua_日本語.pdf", "notes.exe"
    )

    window.dropEvent(drop_event(file_mime(first, second, unsupported)))

    assert window.list.topLevelItemCount() == 2
    assert window.list_panel.count_label.text() == "2 files, 14 B"
    assert window.shown_message == ("2 files to convert", "Added 2 files. Left out 1: 1 of other types (.exe).")


def test_folders_and_mixed_files_go_into_one_list(window, tmp_path):
    create_files(tmp_path, "b.pdf", "A.docx", "~$A.docx", "setup.exe")
    deep = tmp_path / "2026" / "Q3"
    deep.mkdir(parents=True)
    create_files(deep, "sheet.xlsx", "scan.rtf")
    (tmp_path / ".git").mkdir()
    create_files(tmp_path / ".git", "config.txt")
    loose = tmp_path.parent / "loose.csv"
    loose.write_text("a", encoding="utf-8")

    window.dropEvent(drop_event(file_mime(tmp_path, loose, tmp_path / "b.pdf")))

    names = [window.list.topLevelItem(row).text(0) for row in range(window.list.topLevelItemCount())]
    assert names == ["A.docx", "b.pdf", "scan.rtf", "sheet.xlsx", "loose.csv"]
    assert window.shown_message[1] == (
        "Added 5 files. Left out 4: 1 of other types (.exe), 1 already in the list, "
        "1 temporary Office file, 1 hidden folder."
    )


def test_a_large_folder_comes_in_pieces_and_clear_stops_it(window, app, tmp_path, monkeypatch):
    from document_converter.gui import main_window

    create_files(tmp_path, *(f"{number}.txt" for number in range(6)))
    clock = iter(range(10_000))
    monkeypatch.setattr(main_window, "monotonic", lambda: next(clock))  # time is up after every file
    window.add_files([tmp_path])
    assert window.list.topLevelItemCount() < 6
    while window._document_search is not None:
        app.processEvents()
    assert window.list.topLevelItemCount() == 6

    window._clear_files()
    window.add_files([tmp_path])
    window._clear_files()
    app.processEvents()
    assert window.list.topLevelItemCount() == 0 and window._document_search is None

    monkeypatch.setattr(main_window, "MAX_FILES", 4)
    window.add_files([tmp_path])
    while window._document_search is not None:
        app.processEvents()
    assert window.list.topLevelItemCount() == 4
    assert "The list is full" in window.shown_message[1]


def test_a_drop_without_documents_says_why(window, tmp_path):
    window.add_files(create_files(tmp_path, "tool.exe") + [tmp_path / "gone.pdf"])
    assert "Left out 2: 1 of other types (.exe), 1 not found." in window.shown_message[1]


def test_the_name_of_a_folder_leaves_room_for_what_was_left_out(window, tmp_path):
    folder = tmp_path / "Laporan Keuangan Semester 1 Tahun 2025 Bagian Umum"
    folder.mkdir()
    create_files(folder, "a.pdf", "b.exe")
    window.add_files([folder])
    assert window.shown_message[1] == "Added 1 file from Laporan Keuan…agian Umum. Left out 1: 1 of other types (.exe)."


def test_names_that_windows_tells_apart_stay_apart(window, tmp_path):
    window.add_files(create_files(tmp_path, "Straße.txt", "Strasse.txt"))
    assert window.list.topLevelItemCount() == 2


def test_add_files_accepts_same_extension_case_insensitively(
    window,
    tmp_path,
):
    files = create_files(tmp_path, "one.PDF", "two.pdf")
    window.add_files(files)

    assert window.list.topLevelItemCount() == 2
    assert window.footer.next_button.text() == "Convert 2 files" and window.footer.next_button.isEnabled()


def test_adding_files_prepares_their_parser_once_per_drop(window, tmp_path, prepared):
    window.add_files(create_files(tmp_path, "one.txt", "two.txt"))
    window.add_files(create_files(tmp_path, "one.txt"))  # already in the list
    assert prepared == [".txt"]


def test_conversion_worker_and_export_complete_real_txt_workflow(
    window,
    app,
    tmp_path,
):
    source = create_files(tmp_path, "notes.txt")[0]
    output_directory = tmp_path / "markdown-output"
    window._output_folder = output_directory
    window.add_files([source])

    window._start_conversion()
    deadline = time.monotonic() + 60
    while window._thread is not None and time.monotonic() < deadline:
        app.processEvents()
        time.sleep(0.01)

    assert window._thread is None
    assert _statuses(window)[0] == "Converted"
    assert window.result.text_view.toPlainText()

    window._save_all()

    assert (output_directory / "notes.md").read_text(encoding="utf-8")
    assert _statuses(window)[0] == "Saved"


def test_export_targets_disambiguate_duplicate_source_names(tmp_path):
    first = tmp_path / "first" / "report.txt"
    second = tmp_path / "second" / "report.txt"
    first.parent.mkdir()
    second.parent.mkdir()
    first.write_text("first", encoding="utf-8")
    second.write_text("second", encoding="utf-8")

    targets = choose_output_paths([first.resolve(), second.resolve()], tmp_path / "output", {})

    assert [target.name for target in targets.values()] == [
        "report.md",
        "report (2).md",
    ]


def test_gui_remains_responsive_and_cancels_active_parser(window, app, tmp_path, monkeypatch):
    import sys
    script = tmp_path / "slow_worker.py"
    ready = tmp_path / "ready"
    script.write_text("import pathlib, sys, time\npathlib.Path(sys.argv[1]).write_text('ready')\ntime.sleep(60)\n")
    monkeypatch.setattr(window._batch_converter._process_converter, "_worker_command",
                        lambda request: [sys.executable, str(script), str(ready)])
    window.add_files(create_files(tmp_path, "slow.txt"))
    ticks = []
    timer = QTimer()
    timer.setInterval(10)
    timer.timeout.connect(lambda: ticks.append(1))
    timer.start()
    window._start_conversion()
    try:
        deadline = time.monotonic() + 60
        while (not ready.exists() or len(ticks) < 3) and time.monotonic() < deadline:
            app.processEvents()
            time.sleep(.01)
        assert ready.exists() and len(ticks) >= 3
        assert window.footer.second_button.isEnabled()
        window._batch_start_time -= 1  # later than a double click
        window.footer.second_button.click()
        deadline = time.monotonic() + 60
        while window._thread is not None and time.monotonic() < deadline:
            app.processEvents()
            time.sleep(.01)
        assert window._thread is None
        assert window._main_action == "convert" and window.footer.next_button.isEnabled()
        assert window.shown_message == ("Stopped", "1 still waits and can be converted later.")
    finally:
        timer.stop()
        window._batch_converter.cancel()
        deadline = time.monotonic() + 60
        while window._thread is not None and time.monotonic() < deadline:
            app.processEvents()
            time.sleep(.01)


def _converted_batch(source, markdown="# Report\n\nConverted locally."):
    conversion = ConversionResult(
        source_path=source.resolve(), source_format="txt", markdown=markdown,
    )
    return BatchConversionResult(
        extension=".txt",
        outcomes=(FileConversionOutcome(source_path=source.resolve(), result=conversion),),
    )


def test_each_finished_file_updates_its_row_before_the_batch_ends(window, tmp_path):
    first, second = create_files(tmp_path, "one.txt", "two.txt")
    window.add_files([first, second])
    window._file_started(first)
    assert _statuses(window)[0] == "Converting"

    window._file_converted(_converted_batch(first).outcomes[0])
    window._file_started(second)

    assert _statuses(window)[0] == "Converted"
    assert _statuses(window)[1] == "Converting"
    assert window._unsaved_count() == 1


class _FailingExporter:
    def export(self, markdown, output_path, overwrite=False):
        raise PermissionError("read-only folder")


def test_failed_save_still_counts_as_converted(app, tmp_path):
    window = MainWindow(exporter=_FailingExporter())
    try:
        source = create_files(tmp_path, "report.txt")[0]
        window.add_files([source])
        window._conversion_finished(_converted_batch(source))
        window._output_folder = tmp_path / "out"

        window._save_all()

        assert _statuses(window)[0] == "Not saved"
        assert window.footer.next_button.text() == "Save 1 file"
    finally:
        window.close()
        window.deleteLater()


def test_batch_failure_keeps_rows_that_already_converted(window, tmp_path):
    first, second = create_files(tmp_path, "one.txt", "two.txt")
    window.add_files([first, second])
    window._file_converted(_converted_batch(first).outcomes[0])

    window._conversion_failed("RuntimeError: worker stopped")

    assert _statuses(window)[0] == "Converted"
    assert _statuses(window)[1] == "Failed"


def test_copy_turns_on_when_a_converted_row_is_selected_mid_batch(window, tmp_path):
    first, second = create_files(tmp_path, "one.txt", "two.txt")
    window.add_files([first, second])
    window._file_converted(_converted_batch(first).outcomes[0])
    assert not window.result.copy_button.isEnabled()

    window.list.setCurrentItem(window.list.topLevelItem(0))

    assert window.result.copy_button.isEnabled()


class _Service:
    """A batch service without a parser: names with "bad" fail, and it may stop in the middle."""

    def __init__(self, stop_after=None):
        self.batches, self.stop_after, self.stopped = [], stop_after, False

    def convert(self, paths, on_outcome=None, on_progress=None, on_start=None):
        paths = list(paths)
        self.batches.append([path.name for path in paths])
        outcomes = []
        for path in paths:
            if self.stopped or self.stop_after == sum(map(len, self.batches[:-1])) + len(outcomes):
                self.stopped = True
                outcome = FileConversionOutcome(path, error="Cancelled before conversion")
            elif "bad" in path.name:
                outcome = FileConversionOutcome(path, error="ConversionProcessError: UnsupportedSource: Locked. Unlock it.")
            else:
                outcome = _converted_batch(path, f"# {path.name}").outcomes[0]
            on_start(path)
            on_outcome(outcome)
            outcomes.append(outcome)
        return BatchConversionResult(paths[0].suffix, tuple(outcomes))

    def reset_cancellation(self):
        self.stopped = False

    def cancel(self):
        self.stopped = True

    def prepare(self, extension):
        pass

    def close(self):
        pass


@pytest.fixture
def served(app):
    """A window with that service, and a function that converts and waits."""
    service = _Service()
    widget = MainWindow(batch_converter=service)

    def convert():
        widget.footer.next_button.click()
        finish(widget, app)

    yield widget, service, convert
    widget.close()
    widget.deleteLater()


def finish(window, app):
    deadline = time.monotonic() + 60  # a parser may start cold on a busy computer
    while window._thread is not None and time.monotonic() < deadline:
        app.processEvents()
        time.sleep(0.005)  # the worker may have to share a single core with this loop
    assert window._thread is None


def _statuses(window):
    return [(window.list.topLevelItem(row).data(0, STATUS_WORD_ROLE) or "Converting") for row in range(window.list.topLevelItemCount())]


def test_a_stopped_batch_goes_on_with_the_rest(served, tmp_path):
    window, service, convert = served
    window.add_files(create_files(tmp_path, "one.txt", "two.txt", "three.txt"))
    service.stop_after = 1
    convert()
    assert _statuses(window) == ["Converted", "Waiting", "Waiting"]
    assert window.footer.next_button.text() == "Convert 2 files" and window.footer.second_button.text() == "Save 1"
    service.stop_after = None
    convert()
    assert service.batches[-1] == ["two.txt", "three.txt"]
    assert _statuses(window) == ["Converted"] * 3


def test_what_is_left_out_while_files_convert_is_said_after_them(served, app, tmp_path):
    window, _service, convert = served
    window.add_files(create_files(tmp_path, "one.txt"))
    window.footer.next_button.click()
    window.add_files(create_files(tmp_path, "two.txt", "tool.exe"))
    window.add_files([tmp_path / "two.txt"][:0])  # a later drop with nothing to say takes no news away
    finish(window, app)
    assert window.shown_message == ("1 file to convert", "Left out 1: 1 of other types (.exe).")
    convert()
    assert window.shown_message[0] == "2 files converted" and "Left out" not in window.shown_message[1]


def test_a_batch_is_over_only_when_its_thread_has_ended(served, tmp_path, monkeypatch):
    window, _service, convert = served
    waited = []

    class Thread(QThread):
        def wait(self, *args):
            waited.append(window._worker is not None)
            return super().wait(*args)

    monkeypatch.setattr(main_window, "QThread", Thread)
    window.add_files(create_files(tmp_path, "a.txt"))
    convert()
    assert waited == [True]  # letting go of the worker while the thread was still ending crashed the app now and then


def test_saving_again_writes_only_new_files_and_never_over_another_one(served, tmp_path, asked):
    window, _service, convert = served
    out = tmp_path / "out"
    window._output_folder = out
    window.add_files(create_files(tmp_path, "report.txt"))
    convert()
    window._save_all()
    assert window.footer.next_button.text() == "Open folder" and window.shown_message[0] == "Quest complete"

    window.add_files(create_files(tmp_path, "report.pdf"))
    convert()
    window._save_all()
    assert asked == []
    assert (out / "report.md").read_text() == "# report.txt"
    assert (out / "report (pdf).md").read_text() == "# report.pdf"

    window._save_all()  # a double click on Save asks nothing
    assert asked == [] and "Already saved" in window.shown_message[1]
    (out / "report.md").unlink()
    window._save_all()
    assert asked == [] and (out / "report.md").exists()
    assert _statuses(window) == ["Saved", "Saved"]


def test_unsaved_results_are_not_lost_without_a_question(served, tmp_path, asked, monkeypatch):
    window, _service, convert = served
    window.add_files(create_files(tmp_path, "report.txt"))
    convert()
    monkeypatch.setattr(MainWindow, "_ask", lambda _self, title, _text, *answers, **_: asked.append(title) or len(answers) - 1)
    window._clear_files()
    assert not window.close()
    assert asked == ["Clear the list?", "Save before closing?"]
    assert window.list.topLevelItemCount() == 1

    window._output_folder = tmp_path / "out"
    window.show()
    monkeypatch.setattr(MainWindow, "_ask", lambda *_args, **_: 0)
    window.close()
    QApplication.processEvents()
    assert not window.isVisible()
    assert (tmp_path / "out" / "report.md").exists()


def test_closing_while_files_convert_stops_them_and_closes(app, tmp_path, monkeypatch, asked):
    import sys

    window = MainWindow()
    window.show()
    monkeypatch.setattr(window._batch_converter._process_converter, "_worker_command",
                        lambda _request: [sys.executable, "-c", "import time; time.sleep(60)"])
    window.add_files(create_files(tmp_path, "slow.txt", "slow too.txt"))
    window._start_conversion()
    assert not window.close()
    assert window.isVisible() and window.footer.second_button.text() == "Stopping…" and window.shown_message[0] == "Stopping"
    finish(window, app)
    assert not window.isVisible()
    assert asked == ["Files are still converting"]
    window.deleteLater()


def test_a_second_click_on_x_while_results_are_saved_loses_nothing(served, tmp_path, monkeypatch):
    window, _service, convert = served
    window.show()
    window.add_files(create_files(tmp_path, "one.txt", "two.txt"))
    convert()
    window._output_folder = tmp_path / "out"
    answers, export = [2, 0], window._exporter.export
    monkeypatch.setattr(MainWindow, "_ask", lambda *_args, **_: answers.pop())

    def slow(*arguments, **options):
        window.close()  # the second click
        return export(*arguments, **options)

    monkeypatch.setattr(window._exporter, "export", slow)
    window.close()
    QApplication.processEvents()
    assert window.isVisible() and window._unsaved_count() == 1 and not answers
    monkeypatch.setattr(MainWindow, "_ask", lambda *_args, **_: 1)


def test_removing_asks_like_clearing_and_the_panel_removes_its_own_file(served, tmp_path, monkeypatch):
    window, _service, convert = served
    paths = create_files(tmp_path, "one.txt", "two.txt", "three.txt")
    window.add_files(paths)
    convert()
    asked = []
    monkeypatch.setattr(MainWindow, "_ask", lambda _self, title, *_rest, **_: asked.append(title) or 1)
    window.list.selectAll()
    window._remove_selected()
    assert asked == ["Remove these files?"] and window.list.topLevelItemCount() == 3
    window.result.remove_requested.emit(str(paths[1].resolve()))
    assert [path.name for path in window._files] == ["one.txt", "three.txt"] and len(asked) == 1


def test_a_failed_second_conversion_keeps_the_first_result(served, tmp_path):
    window, _service, convert = served
    source, = create_files(tmp_path, "report.txt")
    window.add_files([source])
    convert()
    key = window._path_key(source.resolve())
    first = window._outcomes[key]
    for error in ("The file is not there any more.", None):
        window._previous_results[key] = [(window._outcomes, first)]
        window._outcomes.pop(key)
        outcome = FileConversionOutcome(source.resolve(), error=error or "Conversion cancelled")
        for _ in range(2):  # the row first, the batch again at its end
            window._store_outcome(key, outcome)
        assert window._outcomes[key] is first and _statuses(window) == ["Converted"]


def test_a_locked_file_keeps_its_password_field_when_another_one_goes(window, tmp_path):
    locked, other = create_files(tmp_path, "locked.pdf", "other.txt")
    window.add_files([locked, other])
    window._store_outcome(window._path_key(locked.resolve()), FileConversionOutcome(locked.resolve(), error="This PDF is password-protected."))
    item = window._items[window._path_key(locked.resolve())]
    window.result.remove_requested.emit(str(other.resolve()))
    assert window.list.itemWidget(item, 0) is not None


def test_the_question_names_a_picture_folder_that_would_be_overwritten(window, tmp_path, monkeypatch):
    source, = create_files(tmp_path, "report.txt")
    window.add_files([source])
    window._conversion_finished(_converted_batch(source))
    (tmp_path / "out" / "report_files").mkdir(parents=True)
    window._output_folder, window._pictures_beside, texts = tmp_path / "out", True, []
    monkeypatch.setattr(MainWindow, "_ask", lambda _self, _title, text, *answers, **_: texts.append(text) or len(answers) - 1)
    window._save_all()
    assert "report_files" in texts[0] and "report.md" not in texts[0]
    monkeypatch.setattr(MainWindow, "_ask", lambda *_args, **_: 1)


def test_the_counter_of_the_update_leaves_other_news_alone(window):
    window._show_updater_message("Downloading", "1 of 48 MB", False)
    window._show_updater_message("Downloading", "2 of 48 MB", False)
    assert window.shown_message[1] == "2 of 48 MB"
    window.show_message(("1 file not saved", "The disk is full."), is_bad=True)
    window._show_updater_message("Downloading", "3 of 48 MB", False)
    assert window.shown_message[0] == "1 file not saved"


def test_the_window_does_not_close_for_an_update_while_the_user_chooses_files(window, monkeypatch):
    window.show()
    monkeypatch.setattr(QFileDialog, "getExistingDirectory", lambda *_: window._close_for_update() or "")
    window._choose_folder()
    assert window.isVisible()
    window._close_for_update()
    assert not window.isVisible()


def test_open_folder_does_not_start_a_program_with_the_name_of_the_folder(window, tmp_path, monkeypatch):
    opened = []
    monkeypatch.setattr(QDesktopServices, "openUrl", lambda url: opened.append(url.toLocalFile()) or True)
    window._saved_paths["a"] = tmp_path / "a.md"
    window._open_output_folder()
    assert opened[0].endswith("/")


@pytest.mark.skipif(os.name != "nt", reason="junctions")
def test_folders_that_lead_back_and_pictures_of_results_are_left_out(tmp_path):
    import _winapi

    create_files(tmp_path, "report.md", "a.txt")
    (tmp_path / "report_files").mkdir()
    create_files(tmp_path / "report_files", "image1.png")
    for name in ("one", "two"):
        _winapi.CreateJunction(str(tmp_path), str(tmp_path / name))
    left = Counter()
    found = [path.name for path in find_documents([tmp_path], left) if path]
    assert found.count("a.txt") == 1 and "image1.png" not in found and left[PICTURE_FOLDER] == 1


def test_a_document_behind_a_long_path_is_added(window, tmp_path):
    folder = tmp_path / ("a" * 100) / ("b" * 100)
    source = folder / ("c" * 60 + ".txt")
    long_path(folder).mkdir(parents=True)
    long_path(source).write_text("x")
    window.add_files([source])
    assert _statuses(window) == ["Waiting"]


def test_names_of_250_letters_leave_room_for_a_number():
    name = "n" * 250
    targets = choose_output_paths([Path("a", name + ".txt"), Path("b", name + ".txt")], Path("out"), {})
    assert len({*targets.values()}) == 2 and all(len(target.name) <= 255 for target in targets.values())


def test_a_list_of_2000_files_stays_quick(served, tmp_path, monkeypatch):
    window, _service, _convert = served
    monkeypatch.setattr(MainWindow, "_ask", lambda *_args, **_: 0)
    window.show()
    window._append_rows(create_files(tmp_path, *(f"{number}.txt" for number in range(2000))))
    batch = BatchConversionResult(".txt", tuple(_converted_batch(path).outcomes[0] for path in window._files))
    began = time.process_time()
    window._conversion_finished(batch)
    window.list.selectAll()
    window._remove_selected()
    assert time.process_time() - began < 5  # it was a minute, and removing never came to an end


def test_a_result_that_left_the_disk_can_be_made_again(window, tmp_path):
    class Gone(ConversionResult):
        markdown = property(lambda self: (_ for _ in ()).throw(FileNotFoundError(2, "gone")), lambda self, value: None)

    source = create_files(tmp_path, "large.txt")[0]
    window.add_files([source])
    window._conversion_finished(BatchConversionResult(
        ".txt", (FileConversionOutcome(source.resolve(), result=Gone(source.resolve(), "txt", "")),)))
    assert _statuses(window) == ["Failed"] and window.result.tabs.current == "happened"
    assert window.footer.next_button.text() == "Try 1 again"


def test_a_busy_clipboard_is_not_reported_as_copied(window, tmp_path, monkeypatch):
    from types import SimpleNamespace

    source = create_files(tmp_path, "report.txt")[0]
    window.add_files([source])
    window._conversion_finished(_converted_batch(source))
    monkeypatch.setattr(QApplication, "clipboard", lambda: SimpleNamespace(
        setText=lambda _text: None, ownsClipboard=lambda: False, text=lambda: "something else"))
    window.result.copy_button.click()
    assert window.shown_message[0] == "1 file converted" and "nothing was copied" in window.shown_message[1]


def test_a_window_smaller_than_its_content_scrolls(window, app):
    window.setMinimumSize(200, 200)  # what a small screen with 200 % scaling leaves
    window.show()
    window.resize(800, 430)
    app.processEvents()
    scroll = window.centralWidget()
    assert scroll.verticalScrollBar().maximum() > 0 and scroll.horizontalScrollBar().maximum() > 0


def test_every_text_has_enough_contrast():
    from document_converter.gui.theme import COLORS, HIGH_CONTRAST

    def light(colour):
        parts = [int(colour[start:start + 2], 16) / 255 for start in (1, 3, 5)]
        parts = [part / 12.92 if part <= 0.03928 else ((part + 0.055) / 1.055) ** 2.4 for part in parts]
        return sum(part * weight for part, weight in zip(parts, (0.2126, 0.7152, 0.0722)))

    texts = ("text", "strong", "muted", "off", "gold", "green", "orange", "red", "blue")
    for colours, least in ((COLORS, 4.5), (COLORS | HIGH_CONTRAST, 7)):
        for text in texts:
            for behind in ("well", "surface"):
                bright, dark = sorted((light(colours[text]), light(colours[behind])), reverse=True)
                assert (bright + 0.05) / (dark + 0.05) >= least, (text, behind)


def _failed(path, error="ValueError: no"):
    return FileConversionOutcome(path, error=error)


def test_a_tool_tip_shows_a_document_s_text_as_text_and_stays_on_the_screen(window, tmp_path):
    window.add_files(create_files(tmp_path, "report.docx"))
    window._conversion_finished(BatchConversionResult(".docx", (
        FileConversionOutcome(window._files[0], result=ConversionResult(
            window._files[0], "docx", "# Text", ("The picture <img src=//evil/x.png> is missing",))),)))
    assert "<img" not in window.list.topLevelItem(0).toolTip(0)
    assert "&lt;img" in window.list.topLevelItem(0).toolTip(0)
    many = tooltip_html("\n".join(f"Warning {number}" for number in range(300)))
    assert many.count("<br>") == 11 and "289 more" in many
    assert tooltip_html("C:\\report.docx") == "C:\\report.docx"


@pytest.mark.parametrize("size", [(1024, 530), (1366, 697)])
def test_a_failed_file_with_a_long_name_leaves_every_button_in_sight(window, app, tmp_path, size):
    window.add_files(create_files(tmp_path, "x" * 180 + ".docx", "report.docx"))
    window.resize(*size)
    window.show()
    bad, good = window._files
    window._conversion_finished(BatchConversionResult(".docx", (
        _failed(bad, "FileNotFoundError: gone"), *_converted_batch(good, "line\n" * 9_000).outcomes)))
    app.processEvents()
    area = window.centralWidget()
    assert (area.horizontalScrollBar().maximum(), area.verticalScrollBar().maximum()) == (0, 0)


def test_a_double_click_on_convert_does_not_reach_cancel(window, app, tmp_path):
    window.add_files(create_files(tmp_path, "one.docx", "two.docx", "three.docx"))
    go_on, stopped = Event(), []
    window._batch_converter.convert = lambda paths, **_: go_on.wait(10) and BatchConversionResult(".docx", ())
    window._batch_converter.cancel = lambda: stopped.append(True)
    window.footer.next_button.click()
    window.footer.second_button.click()  # it may be where Convert was
    assert not stopped
    window._batch_start_time -= 1
    window.footer.second_button.click()
    go_on.set()
    finish(window, app)
    assert stopped == [True]


def test_open_folder_shows_where_the_files_are_after_another_folder_was_chosen(window, tmp_path, monkeypatch):
    opened = []
    monkeypatch.setattr("document_converter.gui.main_window.QDesktopServices.openUrl",
                        lambda url: opened.append(Path(url.toLocalFile())) or True)
    window.add_files(create_files(tmp_path, "report.docx"))
    window._conversion_finished(_converted_batch(window._files[0]))
    window._output_folder = tmp_path / "first"
    window._save_all()
    window._output_folder = tmp_path / "second"
    window._open_output_folder()
    assert opened == [tmp_path / "first"] and window.shown_message[0] == "Quest complete"


def test_removing_the_failed_files_removes_their_message(window, tmp_path):
    window.add_files(create_files(tmp_path, "bad.docx", "good.docx"))
    bad, good = window._files
    window._conversion_finished(BatchConversionResult(".docx", (_failed(bad), *_converted_batch(good).outcomes)))
    window.list.setCurrentItem(window.list.topLevelItem(0))
    window._remove_selected()
    assert window.shown_message[0] == "1 file converted" and window.list_panel.show_failed_button.isHidden()
    assert [window.list.topLevelItem(0).text(0), window.list.topLevelItemCount()] == ["good.docx", 1]


def test_removing_half_of_a_large_list_does_not_freeze_the_window(window):
    for number in range(6_000):  # files on a disk would take longer than the test
        path = Path(f"C:/none/{number}.docx")
        item = QTreeWidgetItem([path.name])
        window._set_item_state(item, "waiting", "Waiting")
        item.setData(0, Qt.ItemDataRole.UserRole, str(path))
        window._files.append(path)
        window._items[os.path.normcase(path)] = item
    window.list.addTopLevelItems(list(window._items.values()))
    with QSignalBlocker(window.list):
        for row in range(0, 6_000, 2):
            window.list.topLevelItem(row).setSelected(True)
    started = time.process_time()
    window._remove_selected()
    assert time.process_time() - started < 2
    assert window._files[0].name == "1.docx" and window.list.topLevelItemCount() == 3_000


def test_a_failed_save_gives_one_piece_of_advice(window, tmp_path, monkeypatch):
    window.add_files(create_files(tmp_path, "report.docx"))
    window._conversion_finished(_converted_batch(window._files[0]))
    window._output_folder = tmp_path

    def refuse(*_args, **_kwargs):
        raise PermissionError(13, "Permission denied")
    monkeypatch.setattr(window._exporter, "export", refuse)
    window._save_all()
    assert window.shown_message == ("1 file not saved", "Windows does not allow writing there. Choose another folder, then save again.")
    assert window.list.topLevelItem(0).data(0, REASON_ROLE) == "Writing there is not allowed. Choose another folder."
    assert window.strip._counts == (1, 0, 1, 0, 0, 0)  # converted, and not failed as well
    assert window.result._details[-1] == ("Not saved", window.list.topLevelItem(0).data(0, REASON_ROLE))


def test_an_old_file_that_another_program_holds_is_named_as_the_reason(served, tmp_path):
    window, _service, convert = served
    out = tmp_path / "out"
    out.mkdir()
    (out / "report.md").write_text("old", encoding="utf-8")
    window._set_output_folder(out)
    window.add_files(create_files(tmp_path, "report.txt"))
    convert()
    with open(out / "report.md", encoding="utf-8") as held:
        window._save_all()
        assert held.read() == "old"
    assert window.shown_message == ("1 file not saved", "Windows blocks the old file. Close it in other programs, or choose another folder.")
    window._save_all()
    assert window.shown_message[0] == "Quest complete"


def test_a_failed_save_holds_no_result_after_the_list_is_cleared(served, tmp_path, monkeypatch):
    window, _service, convert = served
    window._set_output_folder(tmp_path / "out")
    window.add_files(create_files(tmp_path, "report.txt"))
    convert()
    result = weakref.ref(next(iter(window._outcomes.values())).result)
    monkeypatch.setattr(os, "rename", lambda *_: os.replace(tmp_path / "gone", tmp_path / "x"))
    window._save_all()
    assert window.shown_message[0] == "1 file not saved"
    # a large result is a file in TEMP that goes with the last use of it
    window._clear_files()
    assert result() is None


def test_a_folder_that_cannot_be_made_is_no_complete_quest(served, tmp_path):
    window, _service, convert = served
    window._set_output_folder(tmp_path / "out")
    window.add_files(create_files(tmp_path, "report.txt"))
    convert()
    window._save_all()
    assert window.shown_message[0] == "Quest complete"
    window._set_output_folder(tmp_path / "report.txt" / "out")  # a file is in the way
    window._save_all()
    assert window.shown_message[0] == "1 file not saved" and window._state_counts["saved"] == 1


def test_a_result_too_large_for_the_free_memory_is_kept_and_never_saved_empty(window, tmp_path):
    class Large:
        warnings, room = (), False

        @property
        def markdown(self):
            if not self.room:
                raise MemoryError
            return "# Large"

    window.add_files(create_files(tmp_path, "large.docx"))
    result = Large()
    window._conversion_finished(BatchConversionResult(".docx", (FileConversionOutcome(window._files[0], result),)))
    assert _statuses(window) == ["Converted"] and not window.result.copy_button.isEnabled()
    window._output_folder = tmp_path / "out"
    window._save_all()
    assert list((tmp_path / "out").iterdir()) == []
    result.room = True
    window._save_all()
    assert (tmp_path / "out" / "large.md").read_text() == "# Large"


def test_enter_never_answers_a_question_with_the_loss_of_files(window, tmp_path, asked):
    window.add_files(create_files(tmp_path, "report.docx"))
    window._conversion_finished(_converted_batch(window._files[0]))
    (tmp_path / "out").mkdir()
    (tmp_path / "out" / "report.md").write_text("mine")
    window._output_folder = tmp_path / "out"
    window._save_all()
    window._outcomes[window._path_key(window._files[0])] = _converted_batch(window._files[0]).outcomes[0]
    window._saved_paths.clear()
    window._refresh_row(window._path_key(window._files[0]))
    window._clear_files()
    assert asked == ["Files with these names exist", "Clear the list?"]
    assert asked.on_enter == ["Save only new names", "Go back"]


def test_the_empty_window_offers_the_first_step_only(window):
    assert not window.windowIcon().isNull() and window.acceptDrops()
    assert window.shown_message[0] == "Documents to Markdown"
    assert window.footer.next_button.text() == "Convert" and not window.footer.next_button.isEnabled()
    assert window.footer.next_button.toolTip() == "Add files first"
    assert window.footer.second_button.isHidden() and window.list_panel.bottom_bar.isHidden() and window.list_panel.files_button.isHidden()
    assert not window.list_panel.invitation.isHidden()


def test_every_format_is_in_one_kind_and_in_the_file_picker(window, tmp_path, monkeypatch):
    listed = [extension for _picture, _name, extensions in FILE_KINDS for extension in extensions]
    assert sorted(listed) == sorted(SUPPORTED_FORMATS) and len(file_filters()) == len(FILE_KINDS) + 1
    seen = []
    source = create_files(tmp_path, "notes.txt")[0]
    monkeypatch.setattr("document_converter.gui.main_window.QFileDialog.getOpenFileNames",
                        lambda *args, **kwargs: seen.append(args) or ([str(source)], ""))
    window.list_panel.kind_menu.buttons[2].click()  # PDF
    assert seen[0][4] == "PDF (*.pdf)" and seen[0][4] in seen[0][3]
    assert seen[0][3].startswith("All supported files (*.docx ")
    assert window.list.topLevelItemCount() == 1  # typed by name: it is a document, so it counts
    window.list_panel.files_button.click()
    assert seen[1][2] == str(tmp_path) and seen[1][4].startswith("All supported files")


def test_a_batch_from_files_to_saved_text(served, tmp_path):
    window, service, convert = served
    files = create_files(tmp_path, "one.txt", "bad.pdf", "two.txt", "bad too.docx")
    window.add_files(files)
    assert window.shown_message[0] == "4 files to convert" and window.footer.next_button.text() == "Convert 4 files"
    convert()

    assert service.batches == [["one.txt", "bad.pdf", "two.txt", "bad too.docx"]]
    assert _statuses(window) == ["Converted", "Failed", "Converted", "Failed"]
    assert window.shown_message[0] == "2 converted, 2 failed"
    assert (window.footer.next_button.text(), window.footer.second_button.text()) == ("Save 2 files", "Try 2 again")
    for name in ("bad.pdf", "bad too.docx", "bad.pdf"):
        window.list_panel.show_failed_button.click()
        assert window._shown_item().text(0) == name and window.result.tabs.current == "happened"

    kept = window._outcomes[window._path_key(files[0])]
    window.footer.second_button.click()
    finish(window, QApplication.instance())
    assert service.batches[1:] == [["bad.pdf", "bad too.docx"]]
    assert window._outcomes[window._path_key(files[0])] is kept

    window.add_files(create_files(tmp_path, "three.txt"))
    assert (window.footer.next_button.text(), window.footer.second_button.text()) == ("Convert 1 file", "Save 2")
    window._output_folder = tmp_path / "out"
    window._start_conversion()
    finish(window, QApplication.instance())
    assert service.batches[-1] == ["three.txt"]
    window._run_main_action()
    assert _statuses(window) == ["Saved", "Failed", "Saved", "Failed", "Saved"]
    assert window.footer.second_button.text() == "Try 2 again"
    window.list.clearSelection()
    for row in (1, 3):
        window.list.topLevelItem(row).setSelected(True)
    window._remove_selected()
    assert (window.footer.next_button.text(), window.footer.second_button.text()) == ("Open folder", "New batch")
    assert window.shown_message == ("Quest complete", "3 files saved to out.")
    window.footer.second_button.click()
    assert window._files == [] and window.shown_message[0] == "Documents to Markdown" and window.list_panel.bottom_bar.isHidden()


def test_notes_lead_to_the_places_worth_a_look(window, tmp_path):
    window.add_files(create_files(tmp_path, "one.txt", "two.txt", "three.txt"))
    noted = [FileConversionOutcome(path, result=ConversionResult(path, "txt", "# Text", ("A table is a picture",) * number))
             for number, path in enumerate(window._files)]
    window._conversion_finished(BatchConversionResult(".txt", tuple(noted)))
    assert _statuses(window) == ["Converted", "1 to check", "2 to check"]
    assert "not errors" in window.list.topLevelItem(1).toolTip(0)
    window.list.setCurrentItem(window.list.topLevelItem(0))
    for name in ("two.txt", "three.txt", "two.txt"):
        window.strip.to_check_clicked.emit()
        assert window._shown_item().text(0) == name and window.result.tabs.current == "check"
    window._output_folder = tmp_path / "out"
    window._save_all()
    assert _statuses(window) == ["Saved", "Saved, 1 to check", "Saved, 2 to check"]


def test_the_row_and_the_strip_follow_the_pages_of_a_long_file(served, app, tmp_path):
    window, service, _convert = served
    seen, plain = [], service.convert

    def convert(paths, on_outcome=None, on_progress=None, on_start=None):
        on_start(paths[0])
        on_progress(paths[0], 3, 12)
        return plain(paths, on_outcome, on_progress, lambda _path: None)

    service.convert = convert
    window.add_files(create_files(tmp_path, "book.pdf"))
    item, say = window.list.topLevelItem(0), window.strip.show_message

    def listen(*words, **how):
        seen.append((words[1], item.data(0, DONE_ROLE), item.data(0, TOTAL_ROLE)))
        say(*words, **how)

    window.strip.show_message = listen
    window._start_conversion()
    assert not window.footer.progress_meter.isHidden() and window.footer.next_button.isHidden()
    assert window.list_panel.clear_button.toolTip() == BUSY_HINT and not window.list_panel.clear_button.isEnabled()
    finish(window, app)
    assert any(text.endswith(" 4 of 12") and numbers == [3, 12] for text, *numbers in seen)
    assert item.data(0, TOTAL_ROLE) == 0


def test_the_window_works_from_the_keyboard(served, app, tmp_path):
    window, _service, _convert = served
    window.show()
    window.activateWindow()
    app.processEvents()
    assert window.focusWidget() is window.list_panel.invitation.files_button
    window.add_files(create_files(tmp_path, "one.txt", "two.txt", "three.txt"))
    window._output_folder = tmp_path / "out"
    assert window.focusWidget() is window.list_panel.files_button

    QTest.keyClick(window, Qt.Key.Key_Return, Qt.KeyboardModifier.ControlModifier)
    assert window.focusWidget() is window.list
    finish(window, app)
    QTest.keyClick(window, Qt.Key.Key_S, Qt.KeyboardModifier.ControlModifier)
    assert _statuses(window) == ["Saved"] * 3
    QTest.keyClick(window.list, Qt.Key.Key_Down)
    assert window._shown_item().text(0) == "two.txt"
    QTest.keyClick(window.list, Qt.Key.Key_Delete)
    assert [path.name for path in window._files] == ["one.txt", "three.txt"]
    assert window._shown_item().text(0) == "three.txt"
    QTest.keyClick(window.list, Qt.Key.Key_A, Qt.KeyboardModifier.ControlModifier)
    assert window.list_panel.count_label.text() == "2 of 2 selected"
    QTest.keyClick(window.list, Qt.Key.Key_Delete)
    assert window._files == [] and window.focusWidget() is window.list_panel.invitation.files_button


@pytest.mark.parametrize("files", [0, 2])
def test_tab_goes_round_the_whole_window(window, app, tmp_path, files):
    window.show()
    window.add_files(create_files(tmp_path, *("a.txt", "b.txt")[:files]))
    start = window.footer.update_button
    start.setFocus()
    passed = []
    while start not in passed and len(passed) < 60:
        QTest.keyClick(window.focusWidget(), Qt.Key.Key_Tab)
        passed.append(window.focusWidget())
    assert passed[-1] is start and len(set(passed)) == len(passed)
    assert (window.footer.next_button in passed) == bool(files)


def test_after_saving_the_strip_says_so_and_the_keyboard_is_where_it_was(window, app, tmp_path):
    window.show()
    good, bad = create_files(tmp_path, "a.txt", "b.txt")
    window.add_files([good, bad])
    window._output_folder = tmp_path / "out"
    window._conversion_finished(BatchConversionResult(".txt", (_converted_batch(good).outcomes[0], _failed(bad))))
    assert window.shown_message[0] == "1 converted, 1 failed"
    window.footer.next_button.setFocus()
    window._save_all()
    assert window.shown_message[0] == "1 saved, 1 failed" and window.focusWidget() is window.footer.next_button


def test_a_file_at_work_shows_its_page_as_soon_as_it_is_selected(window, tmp_path):
    first, second = create_files(tmp_path, "a.pdf", "b.pdf")
    window.add_files([first, second])
    window._file_started(first)
    window._show_file_progress(first, 3, 9)
    window.list.setCurrentItem(window.list.topLevelItem(0))
    assert "Page 4 of 9" in window.result.message_page.accessibleName()


def test_the_menu_of_kinds_works_from_the_keyboard(window, app):
    window.show()
    window.list_panel.kind_menu.open_below(window.list_panel)
    app.processEvents()
    chosen = []
    window.list_panel.kind_menu.chosen.disconnect()
    window.list_panel.kind_menu.chosen.connect(chosen.append)
    for key in (Qt.Key.Key_Down, Qt.Key.Key_Right, Qt.Key.Key_Down, Qt.Key.Key_Return):
        QTest.keyClick(window.list_panel.kind_menu.focusWidget(), key)
    assert chosen == [FILE_KINDS.index(next(kind for kind in FILE_KINDS if kind[1] == "Web page")) + 1] and window.list_panel.kind_menu.isHidden()


@pytest.mark.parametrize("size, compact", [((1280, 820), False), ((1366, 689), False), ((1180, 620), False),
                                           ((1179, 700), True), ((1000, 530), True)])
def test_every_part_fits_in_every_size(served, app, tmp_path, size, compact):
    window, _service, convert = served
    window._output_folder = Path("C:/a long folder/" + "x" * 90)
    window._set_output_folder(window._output_folder)
    window.show()
    window.resize(*size)
    window.add_files(create_files(tmp_path, "x" * 100 + ".docx", *(f"bad {number}.docx" for number in range(120))))
    convert()
    app.processEvents()
    assert window.compact is compact and window.size() == QSize(*size)
    area = window.centralWidget()
    assert (area.horizontalScrollBar().maximum(), area.verticalScrollBar().maximum()) == (0, 0)
    parts = (window.footer.update_button, window.footer.folder_label, window.footer.change_button, window.footer.second_button, window.footer.next_button)
    edges = [(part.geometry().left(), part.geometry().right()) for part in parts]
    assert all(before[1] < after[0] for before, after in zip(edges, edges[1:]))
    assert window.footer.second_button.width() >= window.footer.second_button.sizeHint().width()
    window.footer.show_next_step("Convert 10,000 files", "pen", "")
    app.processEvents()
    assert window.footer.next_button.width() >= window.footer.next_button.sizeHint().width() and area.horizontalScrollBar().maximum() == 0


def test_menus_do_not_put_light_text_on_a_light_system_theme(window):
    menu = window.result.text_view.createStandardContextMenu()
    menu.resize(200, 200)
    assert menu.grab().toImage().pixelColor(195, 100).lightness() < 80


def test_pictures_go_inside_the_file_or_into_a_folder_beside_it(window, tmp_path, asked):
    dot = "data:image/png;base64,iVBORw0KGgo="
    text = f"![A plan][hybrid-media-1] and ![again][hybrid-media-1]\n\n`![x]({dot})`\n\n[hybrid-media-1]: {dot}\n"
    window.add_files(create_files(tmp_path, "my (report) é.txt", "plain.txt"))
    window._output_folder = out = tmp_path / "out"
    with_picture, plain = window._files
    window._conversion_finished(BatchConversionResult(".txt", (
        _converted_batch(with_picture, text).outcomes[0], _converted_batch(plain).outcomes[0])))
    window._save_all()
    assert (out / "my (report) é.md").read_text("utf-8") == text
    assert window.footer.next_button.text() == "Open folder"

    window.footer.picture_menu.buttons[1].click()
    assert window.footer.pictures_button.accessibleName() == "Pictures: in a folder beside the file"
    assert window.footer.next_button.text() == "Save 1 file"  # the other one has no pictures
    window._save_all()
    assert asked == ["Files with these names exist"]
    link = "my%20%28report%29%20%C3%A9_files/image1.png"
    assert (out / "my (report) é.md").read_text("utf-8") == f"![A plan]({link}) and ![again]({link})\n\n`![x]({dot})`\n"
    assert (out / "my (report) é_files" / "image1.png").read_bytes() == b"\x89PNG\r\n\x1a\n"
    assert window.shown_message[1] == "2 files and 1 picture saved to out."
    assert MainWindow()._pictures_beside  # the choice is remembered


def test_half_a_document_never_stays_in_a_folder(tmp_path):
    from document_converter.services.picture_export import export_with_pictures

    (tmp_path / "report.md").write_text("mine")
    with pytest.raises(FileExistsError):
        export_with_pictures("![x](data:image/png;base64,iVBORw0KGgo=)", tmp_path / "report.md")
    assert [path.name for path in tmp_path.iterdir()] == ["report.md"]
    assert (tmp_path / "report.md").read_text() == "mine"


def test_another_output_folder_offers_to_save_there(window, tmp_path):
    window.add_files(create_files(tmp_path, "report.txt"))
    window._conversion_finished(_converted_batch(window._files[0]))
    window._output_folder = tmp_path / "one"
    window._save_all()
    window._set_output_folder(tmp_path / "two")
    window._refresh_controls()
    assert window.footer.next_button.text() == "Save 1 file"
    window._run_main_action()
    assert (tmp_path / "two" / "report.md").exists() and window.footer.next_button.text() == "Open folder"


def _locked_pdf(path: Path, password: str) -> None:
    """A page with one line, encrypted as PDF 1.4 does it (standard handler, revision 2)."""
    from hashlib import md5

    def rc4(key, data):
        box, j = list(range(256)), 0
        for i in range(256):
            j = (j + box[i] + key[i % len(key)]) % 256
            box[i], box[j] = box[j], box[i]
        i, j, out = 0, 0, bytearray()
        for byte in data:
            i = (i + 1) % 256
            j = (j + box[i]) % 256
            box[i], box[j] = box[j], box[i]
            out.append(byte ^ box[(box[i] + box[j]) % 256])
        return bytes(out)

    fill = bytes.fromhex("28BF4E5E4E758A4164004E56FFFA01082E2E00B6D0683E802F0CA9FE6453697A")
    padded = (password.encode("latin-1") + fill)[:32]
    owner = rc4(md5(padded).digest()[:5], padded)
    key = md5(padded + owner + (-4 & 0xFFFFFFFF).to_bytes(4, "little") + b"0123456789abcdef").digest()[:5]
    page = b"BT /F1 24 Tf 72 700 Td (The secret plan) Tj ET"
    page = rc4(md5(key + (4).to_bytes(3, "little") + b"\0\0").digest()[:10], page)
    objects = [b"<</Type/Catalog/Pages 2 0 R>>", b"<</Type/Pages/Kids[3 0 R]/Count 1>>",
               b"<</Type/Page/Parent 2 0 R/MediaBox[0 0 612 792]/Contents 4 0 R/Resources<</Font<</F1 5 0 R>>>>>>",
               b"<</Length %d>>stream\n%s\nendstream" % (len(page), page),
               b"<</Type/Font/Subtype/Type1/BaseFont/Helvetica>>",
               b"<</Filter/Standard/V 1/R 2/P -4/O<%s>/U<%s>>>" % (owner.hex().encode(), rc4(key, fill).hex().encode())]
    out, places = bytearray(b"%PDF-1.4\n"), []
    for number, body in enumerate(objects, 1):
        places.append(len(out))
        out += b"%d 0 obj\n%s\nendobj\n" % (number, body)
    start = len(out)
    out += b"xref\n0 7\n0000000000 65535 f \n" + b"".join(b"%010d 00000 n \n" % place for place in places)
    ident = b"0123456789abcdef".hex().encode()
    out += b"trailer<</Size 7/Root 1 0 R/Encrypt 6 0 R/ID[<%s><%s>]>>\nstartxref\n%d\n%%%%EOF" % (ident, ident, start)
    path.write_bytes(out)


def _locked_word(path: Path, password: str) -> None:
    from docx import Document
    from office_lock import agile

    plain = BytesIO()
    document = Document()
    document.add_paragraph("The secret plan")
    document.save(plain)
    path.write_bytes(agile(plain.getvalue(), password))


@pytest.mark.parametrize("name, lock", [("plan.pdf", _locked_pdf), ("plan.docx", _locked_word)])
def test_a_locked_file_asks_for_its_password_and_forgets_it(window, app, tmp_path, name, lock):
    lock(tmp_path / name, "s3cret")
    window._batch_converter._process_converter.scratch_root = tmp_path / "work"
    window.show()
    window.add_files([tmp_path / name])
    window._run_main_action()
    finish(window, app)
    field = window.list.findChild(QLineEdit)
    assert _statuses(window) == ["Failed"] and field.isVisible()
    assert window.footer.next_button.text() == "Enter password"
    window._retry_failed()
    assert window._thread is None  # it would only ask again
    for password, right in (("wrong", False), ("s3cret", True)):
        window._run_main_action()
        field = window.focusWidget()
        assert isinstance(field, QLineEdit)
        QTest.keyClicks(field, password)
        QTest.keyClick(field, Qt.Key.Key_Return)
        finish(window, app)
        assert (_statuses(window) != ["Failed"]) == right
        assert isinstance(window.focusWidget(), QLineEdit) != right  # after a wrong one the next can be typed at once
        outcome = window._outcomes[window._path_key(window._files[0])]
        assert password not in repr(outcome) and not window._batch_converter._passwords
    assert "The secret plan" in outcome.result.markdown
    assert window.list.itemWidget(window.list.topLevelItem(0), 0) is None and window.footer.next_button.text() == "Save 1 file"
    assert not [path for path in (tmp_path / "work").rglob("*") if path.is_file()]


def test_only_a_lock_that_the_app_knows_has_a_password_field(window, tmp_path):
    window.add_files(create_files(tmp_path, "locked.docx"))
    for words, asks in ((RIGHTS_MANAGED_MESSAGE, False), (UNKNOWN_ENCRYPTION_MESSAGE, False), ("This file is password-protected. Remove the password and convert again.", False),
                        (PASSWORD_NEEDED_MESSAGE, True), (WRONG_PASSWORD_MESSAGE, True)):
        window._conversion_finished(BatchConversionResult(".docx", (_failed(window._files[0], words),)))
        assert (window.list.findChild(QLineEdit) is not None) == asks
        assert window.footer.next_button.text() == ("Enter password" if asks else "Try 1 again")


def test_python_clears_away_objects_only_in_the_thread_of_the_window(app):
    """By itself it does so in any thread, and Qt crashes when that takes a part of the window along."""
    kept, here = [], []

    class Knot:  # nothing uses it any more except itself
        def __init__(self):
            self.me = self

        def __del__(self):
            here.append(threading.current_thread() is threading.main_thread())

    Knot()
    busy = threading.Thread(target=lambda: kept.extend([] for _ in range(50_000)))
    busy.start()
    busy.join()
    assert not here
    deadline = time.monotonic() + 30
    while not here and time.monotonic() < deadline:
        app.processEvents()
        time.sleep(0.01)
    assert here == [True]
