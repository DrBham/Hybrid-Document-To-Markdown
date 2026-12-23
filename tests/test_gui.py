import os
import time
from pathlib import Path
from threading import Event

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from PySide6.QtWidgets import QApplication
from PySide6.QtCore import QMimeData, QPoint, QPointF, QSignalBlocker, QSize, QUrl, Qt
from PySide6.QtCore import QTimer
from PySide6.QtGui import QDragEnterEvent, QDragMoveEvent, QDropEvent
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QPlainTextEdit, QTreeWidgetItem

from document_converter.core.validator import SUPPORTED_FORMATS
from document_converter.core.models import (
    BatchConversionResult,
    ConversionResult,
    FileConversionOutcome,
)
from document_converter.gui.main_window import MainWindow
from document_converter.gui.wording import tip
from document_converter.services.batch_converter import BatchConverter


@pytest.fixture(scope="module")
def app():
    return QApplication.instance() or QApplication([])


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

    def answer(_self, title, _text, *answers, enter=0):
        questions.append(title)
        safe.append(answers[enter])
        return next(i for i, text in enumerate(answers)
                    if text in ("Clear the list", "Close without saving", "Stop and close", "Replace"))

    monkeypatch.setattr(MainWindow, "_ask", answer)
    return questions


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


def test_window_exposes_accessible_file_workflow(window):
    assert window.drop_zone.accessibleName() == "Document drop zone"
    assert window.drop_zone.browse_button.text() == "Choose files"
    assert window.convert_button.text() == "Convert files"
    assert window.export_button.text() == "Save Markdown"
    assert window.export_button.isHidden()
    assert not window.windowIcon().isNull()
    assert window.drop_zone.format_selector.currentText() == (
        "All supported documents"
    )
    assert "folders" in window.drop_zone.drop_hint.text()
    assert "automatically" in window.drop_zone.format_selector.toolTip()


def test_bundled_pixel_fonts_are_loaded(window):
    from PySide6.QtGui import QFontDatabase

    families = QFontDatabase.families()
    assert "VT323" in families
    assert "Press Start 2P" in families


def test_document_panels_show_scrollbars_only_when_needed(window):
    as_needed = Qt.ScrollBarPolicy.ScrollBarAsNeeded

    assert window.file_tree.horizontalScrollBarPolicy() == as_needed
    assert window.file_tree.verticalScrollBarPolicy() == as_needed
    assert window.preview.horizontalScrollBarPolicy() == as_needed
    assert window.preview.verticalScrollBarPolicy() == as_needed
    assert window.preview.lineWrapMode() == QPlainTextEdit.LineWrapMode.WidgetWidth


def test_embedded_media_is_automatic_and_local(window):
    assert not hasattr(window, "privacy_badge")
    helper = window.media_helper.text().lower()
    assert "base64" in helper
    assert "automatically" in helper
    assert "nothing is uploaded" in helper


def test_gui_uses_compact_user_facing_pdf_profile(window):
    options = window._batch_converter._process.options

    assert options.pdf_mode == "images"
    assert options.metadata_mode == "omit"


def test_the_format_list_only_filters_the_file_picker(window, tmp_path, monkeypatch):
    seen = []
    source = create_files(tmp_path, "notes.txt")[0]
    monkeypatch.setattr("document_converter.gui.main_window.QFileDialog.getOpenFileNames",
                        lambda *args, **kwargs: seen.append(args) or ([str(source)], ""))
    window.format_buttons.button(3).click()  # PDF
    window._choose_files()

    assert seen[0][4] == "PDF document (*.pdf)" and seen[0][4] in seen[0][3]
    assert seen[0][3].startswith("All supported documents (*.txt ")
    assert window.file_tree.topLevelItemCount() == 1  # typed by name: it is a document, so it counts
    window._choose_files()
    assert seen[1][2] == str(tmp_path)  # the picker comes back to the same folder


@pytest.mark.parametrize(
    "extension",
    [extension.lstrip(".") for extension in sorted(SUPPORTED_FORMATS)],
)
def test_drop_auto_detects_every_supported_extension(window, tmp_path, extension):
    source = create_files(tmp_path, f"Laporan café 01.{extension.upper()}")[0]
    event = drop_event(file_mime(source))

    window.drop_zone.dropEvent(event)

    assert event.isAccepted()
    assert window.file_tree.topLevelItemCount() == 1
    assert window.file_tree.topLevelItem(0).text(0) == source.name
    assert f".{extension}" in window.drop_zone.selected_extensions()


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

    window.drop_zone.dragEnterEvent(enter)
    window.drop_zone.dragMoveEvent(move)

    assert enter.isAccepted() and move.isAccepted()
    assert window.drop_zone.property("dragActive") is True


@pytest.mark.filterwarnings("ignore:Function.*QDrag.*deprecated:DeprecationWarning")
def test_add_documents_children_forward_drop_to_drop_zone(window, tmp_path):
    source = create_files(tmp_path, "dropped over file selector.PDF")[0]
    mime = file_mime(source)
    enter = QDragEnterEvent(
        QPoint(500, 500), Qt.DropAction.CopyAction, mime,
        Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier,
    )
    dropped = drop_event(mime)

    target = window.drop_zone.format_selector
    assert target.acceptDrops()
    QApplication.sendEvent(target, enter)
    QApplication.sendEvent(target, dropped)

    assert enter.isAccepted() and dropped.isAccepted()
    assert window.file_tree.topLevelItemCount() == 1
    assert window.file_tree.topLevelItem(0).text(0) == source.name
    assert window.drop_zone.property("dragActive") is False


@pytest.mark.filterwarnings("ignore:Function.*QDrag.*deprecated:DeprecationWarning")
def test_selected_files_panel_is_not_a_drop_target(window):
    assert not window.file_tree.viewport().acceptDrops()


@pytest.mark.filterwarnings("ignore:Function.*QDrag.*deprecated:DeprecationWarning")
def test_drag_rejects_non_url_and_unsupported_payloads(window, tmp_path):
    unsupported = create_files(tmp_path, "archive.zip")[0]
    for mime in (QMimeData(), file_mime(unsupported)):
        event = QDragEnterEvent(
            QPoint(10, 10), Qt.DropAction.CopyAction, mime,
            Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier,
        )
        window.drop_zone.dragEnterEvent(event)
        assert not event.isAccepted()


def test_drop_accepts_same_type_batch_and_reports_skipped_files(window, tmp_path):
    first, second, unsupported = create_files(
        tmp_path, "one file.PDF", "dua_日本語.pdf", "notes.exe"
    )

    window.drop_zone.dropEvent(drop_event(file_mime(first, second, unsupported)))

    assert window.file_tree.topLevelItemCount() == 2
    assert window.summary_label.text() == "2 files · PDF"
    assert window.statusBar().currentMessage() == "Added 2 files. Left out 1: 1 of other types (.exe)."


def test_folders_and_mixed_files_go_into_one_list(window, tmp_path):
    create_files(tmp_path, "b.pdf", "A.docx", "~$A.docx", "setup.exe")
    deep = tmp_path / "2026" / "Q3"
    deep.mkdir(parents=True)
    create_files(deep, "sheet.xlsx", "scan.odt")
    (tmp_path / ".git").mkdir()
    create_files(tmp_path / ".git", "config.txt")
    loose = tmp_path.parent / "loose.csv"
    loose.write_text("a", encoding="utf-8")

    window.drop_zone.dropEvent(drop_event(file_mime(tmp_path, loose, tmp_path / "b.pdf")))

    names = [window.file_tree.topLevelItem(row).text(0) for row in range(window.file_tree.topLevelItemCount())]
    assert names == ["A.docx", "b.pdf", "scan.odt", "sheet.xlsx", "loose.csv"]
    assert window.statusBar().currentMessage() == (
        "Added 5 files. Left out 4: 1 of other types (.exe), 1 already in the list, "
        "1 temporary Office file, 1 hidden folder."
    )
    assert window.format_buttons.button(0).text() == "ALL  5"
    assert window.error_bar.isHidden()


def test_a_large_folder_comes_in_pieces_and_clear_stops_it(window, app, tmp_path, monkeypatch):
    from document_converter.gui import main_window

    create_files(tmp_path, *(f"{number}.txt" for number in range(6)))
    clock = iter(range(10_000))
    monkeypatch.setattr(main_window, "monotonic", lambda: next(clock))  # time is up after every file
    window.add_files([tmp_path])
    assert window.file_tree.topLevelItemCount() < 6
    while window._incoming is not None:
        app.processEvents()
    assert window.file_tree.topLevelItemCount() == 6

    window._clear_files()
    window.add_files([tmp_path])
    window._clear_files()
    app.processEvents()
    assert window.file_tree.topLevelItemCount() == 0 and window._incoming is None

    monkeypatch.setattr(main_window, "MOST_FILES", 4)
    window.add_files([tmp_path])
    while window._incoming is not None:
        app.processEvents()
    assert window.file_tree.topLevelItemCount() == 4
    assert "The list is full" in window.statusBar().currentMessage()


def test_a_drop_without_documents_says_why(window, tmp_path):
    window.add_files(create_files(tmp_path, "tool.exe") + [tmp_path / "gone.pdf"])
    assert "Left out 2: 1 of other types (.exe), 1 not found." in window.error_banner.text()


def test_names_that_windows_tells_apart_stay_apart(window, tmp_path):
    window.add_files(create_files(tmp_path, "Straße.txt", "Strasse.txt"))
    assert window.file_tree.topLevelItemCount() == 2


def test_add_files_accepts_same_extension_case_insensitively(
    window,
    tmp_path,
):
    files = create_files(tmp_path, "one.PDF", "two.pdf")
    window.add_files(files)

    assert window.file_tree.topLevelItemCount() == 2
    assert window.summary_label.text() == "2 files · PDF"
    assert window.convert_button.isEnabled()


def test_conversion_result_updates_status_and_preview(window, tmp_path):
    source = create_files(tmp_path, "report.txt")[0]
    window.add_files([source])
    conversion = ConversionResult(
        source_path=source.resolve(),
        source_format="txt",
        markdown="# Report\n\nConverted locally.",
    )
    batch = BatchConversionResult(
        extension=".txt",
        outcomes=(
            FileConversionOutcome(
                source_path=source.resolve(),
                result=conversion,
            ),
        ),
    )

    window._conversion_finished(batch)

    item = window.file_tree.topLevelItem(0)
    assert item.text(3) == "Converted"
    assert window.preview.toPlainText() == conversion.markdown
    assert window.preview_file.text() == "report.txt"
    assert window.preview_file.toolTip() == tip(str(source.resolve()))
    assert "not saved yet" in window.details_view.toPlainText()
    assert window.export_button.isEnabled()
    assert not window.export_button.isHidden()


def test_clear_resets_files_results_and_preview(window, tmp_path):
    source = create_files(tmp_path, "sample.csv")[0]
    window.add_files([source])

    window._clear_files()

    assert window.file_tree.topLevelItemCount() == 0
    assert window.preview.toPlainText() == ""
    assert not window.convert_button.isEnabled()
    assert not window.export_button.isEnabled()
    assert window.export_button.isHidden()
    assert window.drop_zone.format_selector.currentIndex() == 0
    assert window.drop_zone.format_selector.currentText() == (
        "All supported documents"
    )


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
    window.output_path.setText(str(output_directory))
    window.add_files([source])

    window._start_conversion()
    deadline = time.monotonic() + 10
    while window._thread is not None and time.monotonic() < deadline:
        app.processEvents()
        time.sleep(0.01)

    assert window._thread is None
    assert window.file_tree.topLevelItem(0).text(3) == "Converted"
    assert window.preview.toPlainText()

    window._export_successful()

    assert (output_directory / "notes.md").read_text(encoding="utf-8")
    assert window.file_tree.topLevelItem(0).text(3) == "Saved"


def test_export_targets_disambiguate_duplicate_source_names(window, tmp_path):
    first = tmp_path / "first" / "report.txt"
    second = tmp_path / "second" / "report.txt"
    first.parent.mkdir()
    second.parent.mkdir()
    first.write_text("first", encoding="utf-8")
    second.write_text("second", encoding="utf-8")

    outcomes = [
        FileConversionOutcome(
            source_path=path.resolve(),
            result=ConversionResult(
                source_path=path.resolve(),
                source_format="txt",
                markdown=path.read_text(encoding="utf-8"),
            ),
        )
        for path in (first, second)
    ]

    targets = window._build_export_targets(outcomes, tmp_path / "output")

    assert [target.name for target in targets.values()] == [
        "report.md",
        "report (2).md",
    ]


def test_large_preview_copies_and_exports_complete_result(window, app, tmp_path):
    source = create_files(tmp_path, "large.txt")[0]
    window.add_files([source])
    text = "x" * 200_010 + "END"
    result = ConversionResult(source.resolve(), "txt", text, ("Example warning",))
    window._conversion_finished(BatchConversionResult(".txt", (FileConversionOutcome(source.resolve(), result=result),)))
    assert len(window.preview.toPlainText()) == 200_000
    assert "Preview shortened" in window.preview_summary.text()
    assert window.file_tree.topLevelItem(0).text(3) == "Converted with warnings"
    window._copy_preview()
    assert app.clipboard().text() == text
    window.output_path.setText(str(tmp_path))
    window._export_successful()
    assert (tmp_path / "large.md").read_text() == text


def test_gui_remains_responsive_and_cancels_active_parser(window, app, tmp_path, monkeypatch):
    import sys
    script = tmp_path / "slow_worker.py"
    ready = tmp_path / "ready"
    script.write_text("import pathlib, sys, time\npathlib.Path(sys.argv[1]).write_text('ready')\ntime.sleep(60)\n")
    monkeypatch.setattr(window._batch_converter._process, "_command",
                        lambda request: [sys.executable, str(script), str(ready)])
    window.add_files(create_files(tmp_path, "slow.txt"))
    ticks = []
    timer = QTimer()
    timer.setInterval(10)
    timer.timeout.connect(lambda: ticks.append(1))
    timer.start()
    window._start_conversion()
    try:
        deadline = time.monotonic() + 10
        while (not ready.exists() or len(ticks) < 3) and time.monotonic() < deadline:
            app.processEvents()
            time.sleep(.01)
        assert ready.exists() and len(ticks) >= 3
        assert window.cancel_button.isEnabled()
        window._started -= 1  # later than a double click
        window.cancel_button.click()
        deadline = time.monotonic() + 5
        while window._thread is not None and time.monotonic() < deadline:
            app.processEvents()
            time.sleep(.01)
        assert window._thread is None
        assert window.export_button.isHidden()
        assert window.convert_button.isEnabled()
    finally:
        timer.stop()
        window._batch_converter.cancel()
        deadline = time.monotonic() + 5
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


def _stats(window):
    return {key: label.text() for key, label in window.stat_labels.items()}


def test_header_stats_follow_add_convert_save(window, tmp_path):
    assert _stats(window) == {"files": "0", "converted": "0", "warnings": "0", "saved": "0"}
    source = create_files(tmp_path, "report.txt")[0]
    window.add_files([source])
    assert _stats(window)["files"] == "1"

    window._conversion_finished(_converted_batch(source))
    assert _stats(window)["converted"] == "1"
    assert window.toast.isVisible() or window.toast.text().endswith("ready to save")

    window.output_path.setText(str(tmp_path / "out"))
    window._export_successful()
    assert window.file_tree.topLevelItem(0).text(3) == "Saved"
    assert _stats(window) == {"files": "1", "converted": "1", "warnings": "0", "saved": "1"}
    assert "Saved 1 file" in window.toast.text()


def test_format_sidebar_drives_the_browse_filter(window):
    pdf_index = window.drop_zone.format_selector.findText("PDF document (.pdf)")

    window.format_buttons.button(pdf_index).click()

    assert window.drop_zone.selected_extensions() == (".pdf",)
    assert window.format_buttons.checkedId() == pdf_index


def test_each_finished_file_updates_its_row_before_the_batch_ends(window, tmp_path):
    first, second = create_files(tmp_path, "one.txt", "two.txt")
    window.add_files([first, second])
    window._file_started(first)
    assert window.file_tree.topLevelItem(0).text(3) == "Converting"

    window._file_converted(_converted_batch(first).outcomes[0])
    window._file_started(second)

    assert window.file_tree.topLevelItem(0).text(3) == "Converted"
    assert window.file_tree.topLevelItem(1).text(3) == "Converting"
    assert window.stat_labels["converted"].text() == "1"


def test_status_tags_are_coloured(window, tmp_path):
    source = create_files(tmp_path, "report.txt")[0]
    window.add_files([source])
    item = window.file_tree.topLevelItem(0)
    pending = item.foreground(3).color().name()

    window._conversion_finished(_converted_batch(source))
    assert item.text(3) == "Converted"
    assert item.foreground(3).color().name() != pending


def test_copy_button_confirms_then_restores(window, tmp_path, app):
    source = create_files(tmp_path, "report.txt")[0]
    window.add_files([source])
    window._conversion_finished(_converted_batch(source))

    window._copy_preview()
    assert window.copy_button.text() == "Copied!"
    assert QApplication.clipboard().text().startswith("# Report")

    deadline = time.monotonic() + 3
    while window.copy_button.text() != "Copy" and time.monotonic() < deadline:
        app.processEvents()
        time.sleep(0.02)
    assert window.copy_button.text() == "Copy"


def test_preview_highlighter_handles_long_embedded_media(window, tmp_path):
    source = create_files(tmp_path, "report.txt")[0]
    window.add_files([source])
    markdown = "# Title\n\n- item\n\n$x^2$\n\n[hybrid-media-1]: <data:image/png;base64," + "A" * 50_000 + ">"
    window._conversion_finished(_converted_batch(source, markdown))
    shown = window.preview.toPlainText()
    assert "A" * 200 not in shown
    assert "embedded image" in shown and "saved in full" in shown
    window._copy_preview()
    assert QApplication.clipboard().text() == markdown
    block = window.preview.document().firstBlock()
    formats = block.layout().formats()
    assert formats, "headings should be coloured"


def test_warnings_chip_explains_converted_with_warnings(window, tmp_path):
    source = create_files(tmp_path, "report.txt")[0]
    window.add_files([source])
    result = ConversionResult(source.resolve(), "txt", "# Report", ("Table kept as HTML",))
    window._conversion_finished(BatchConversionResult(".txt", (FileConversionOutcome(source.resolve(), result=result),)))
    assert not window.warnings_button.isHidden()
    assert window.warnings_button.text() == "1 warning"
    assert "not errors" in window.file_tree.topLevelItem(0).toolTip(3)
    window.warnings_button.click()
    assert window.preview_tabs.currentWidget() is window.warnings_view
    assert window.preview_tabs.tabText(1) == "Warnings · 1"
    shown = window.warnings_view.toPlainText()
    assert "not errors" in shown and "Table kept as HTML" in shown
    window._clear_files()
    assert window.warnings_button.isHidden()


def test_format_sync_ignores_the_index_a_dying_combo_box_emits(window):
    # QComboBox emits currentIndexChanged(-1) while the window is destroyed.
    window._sync_format_buttons(-1)

    assert window.format_buttons.checkedId() == 0


def test_file_count_stays_on_the_batch_format_button(window, tmp_path):
    window.add_files(create_files(tmp_path, "one.txt", "two.txt"))

    pdf_index = window.drop_zone.format_selector.findText("PDF document (.pdf)")
    window.format_buttons.button(pdf_index).click()

    assert window.format_buttons.button(0).text() == "ALL  2"
    assert window.format_buttons.button(1).text() == "TXT  2"
    assert window.format_buttons.button(pdf_index).text() == "PDF"


class _FailingExporter:
    def export(self, markdown, output_path, overwrite=False):
        raise PermissionError("read-only folder")


def test_failed_save_still_counts_as_converted(app, tmp_path):
    window = MainWindow(exporter=_FailingExporter())
    try:
        source = create_files(tmp_path, "report.txt")[0]
        window.add_files([source])
        window._conversion_finished(_converted_batch(source))
        window.output_path.setText(str(tmp_path / "out"))

        window._export_successful()

        assert window.file_tree.topLevelItem(0).text(3) == "Save failed"
        assert window.stat_labels["converted"].text() == "1"
    finally:
        window.close()
        window.deleteLater()


def test_batch_failure_keeps_rows_that_already_converted(window, tmp_path):
    first, second = create_files(tmp_path, "one.txt", "two.txt")
    window.add_files([first, second])
    window._file_converted(_converted_batch(first).outcomes[0])

    window._conversion_failed("RuntimeError: worker stopped")

    assert window.file_tree.topLevelItem(0).text(3) == "Converted"
    assert window.file_tree.topLevelItem(1).text(3) == "Failed"


def test_copy_turns_on_when_a_converted_row_is_selected_mid_batch(window, tmp_path):
    first, second = create_files(tmp_path, "one.txt", "two.txt")
    window.add_files([first, second])
    window._file_converted(_converted_batch(first).outcomes[0])
    assert not window.copy_button.isEnabled()

    window.file_tree.setCurrentItem(window.file_tree.topLevelItem(0))

    assert window.copy_button.isEnabled()


def test_every_format_has_an_icon_and_a_browse_entry():
    from document_converter.gui.main_window import FORMAT_OPTIONS, FORMATS
    from document_converter.gui.pixel_widgets import FILE_TYPES

    assert set(FORMAT_OPTIONS[0][1]) == SUPPORTED_FORMATS
    listed = [extension for _, extensions in FORMATS for extension in extensions]
    assert sorted(listed) == sorted(SUPPORTED_FORMATS)
    assert set(FILE_TYPES) >= set(SUPPORTED_FORMATS)  # pictures have an icon, but no reader yet


def test_small_screens_get_a_selector_instead_of_the_format_list(window, app):
    from document_converter.gui.main_window import SIDEBAR_SIZE

    window.show()
    window.drop_zone.format_selector.setCurrentIndex(1)  # the widest hint
    for size, listed in ((SIDEBAR_SIZE, True), (QSize(1024, 530), False)):
        window.resize(size)
        window.export_button.show()
        window._show_error("One line of trouble.")
        app.processEvents()
        assert window.format_sidebar.isVisible() is listed
        assert window.drop_zone.format_selector.isVisible() is not listed
        assert window.minimumSizeHint().boundedTo(size) == window.minimumSizeHint()
        assert window.size() == size
    assert size.width() <= 1024 and size.height() <= 600 - 70
    window.drop_zone.format_selector.setCurrentIndex(2)
    assert window.format_buttons.checkedId() == 2


def test_the_row_follows_the_pages_of_a_long_file(app, tmp_path):
    class Paged:
        def convert(self, paths, on_outcome=None, on_progress=None, on_start=None):
            on_progress(paths[0], 3, 12)
            return _converted_batch(paths[0])

        def cancel(self):
            pass

        reset_cancellation = close = cancel

        def prepare(self, extension):
            pass

    window = MainWindow(batch_converter=Paged())
    try:
        window.add_files(create_files(tmp_path, "book.txt"))
        shown = []
        window.statusBar().messageChanged.connect(shown.append)
        window._start_conversion()
        deadline = time.monotonic() + 10
        while window._thread is not None and time.monotonic() < deadline:
            app.processEvents()
        assert "Converting book.txt — part 3 of 12" in shown
        assert window.file_tree.topLevelItem(0).data(4, Qt.ItemDataRole.UserRole) == 0.25
        window._start_conversion()
        assert window.file_tree.topLevelItem(0).data(4, Qt.ItemDataRole.UserRole) is None
        while window._thread is not None and time.monotonic() < deadline:
            app.processEvents()
    finally:
        window.close()
        window.deleteLater()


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
        widget.convert_button.click()
        finish(widget, app)

    yield widget, service, convert
    widget.close()
    widget.deleteLater()


def finish(window, app):
    deadline = time.monotonic() + 10
    while window._thread is not None and time.monotonic() < deadline:
        app.processEvents()
    assert window._thread is None


def _statuses(window):
    return [window.file_tree.topLevelItem(row).text(3) for row in range(window.file_tree.topLevelItemCount())]


def test_a_mixed_batch_reports_failures_and_repeats_only_these(served, tmp_path):
    window, service, convert = served
    files = create_files(tmp_path, "one.txt", "bad.pdf", "two.txt", "bad too.docx")
    window.add_files(files)
    convert()

    assert service.batches == [["one.txt", "bad.pdf", "two.txt", "bad too.docx"]]
    assert _statuses(window) == ["Converted", "Failed", "Converted", "Failed"]
    assert window.error_banner.text().startswith("2 of 4 files could not be converted.")
    assert window.statusBar().currentMessage() == "Finished: 2 converted, 2 failed."
    assert window.convert_button.text() == "Try 2 again"
    for name in ("bad.pdf", "bad too.docx", "bad.pdf"):
        window.failed_button.click()
        assert window.preview_file.text() == name
    assert window.preview.toPlainText() == "Locked. Unlock it."

    kept = window._outcomes[window._path_key(files[0])]
    convert()
    assert service.batches[1:] == [["bad.pdf", "bad too.docx"]]
    assert window._outcomes[window._path_key(files[0])] is kept

    window.add_files(create_files(tmp_path, "three.txt"))
    assert window.convert_button.text() == "Convert 3 more"
    window.file_tree.clearSelection()
    for row in (1, 3):
        window.file_tree.topLevelItem(row).setSelected(True)
    window._remove_selected()
    convert()
    assert service.batches[-1] == ["three.txt"]
    assert window.convert_button.text() == "Convert again"


def test_a_stopped_batch_goes_on_with_the_rest(served, tmp_path):
    window, service, convert = served
    window.add_files(create_files(tmp_path, "one.txt", "two.txt", "three.txt"))
    service.stop_after = 1
    convert()
    assert _statuses(window) == ["Converted", "Cancelled", "Cancelled"]
    assert window.error_bar.isHidden()  # the user stopped it; nothing went wrong
    assert window.statusBar().currentMessage() == "Stopped: 1 converted, 2 stopped."
    service.stop_after = None
    convert()
    assert service.batches[-1] == ["two.txt", "three.txt"]
    assert _statuses(window) == ["Converted"] * 3


def test_saving_again_writes_only_new_files_and_never_over_another_one(served, tmp_path, asked):
    window, _service, convert = served
    out = tmp_path / "out"
    window.output_path.setText(str(out))
    window.add_files(create_files(tmp_path, "report.txt"))
    convert()
    window._export_successful()
    assert not window.open_folder_button.isHidden()

    window.add_files(create_files(tmp_path, "report.pdf"))
    convert()
    window._export_successful()
    assert asked == []
    assert (out / "report.md").read_text() == "# report.txt"
    assert (out / "report (pdf).md").read_text() == "# report.pdf"

    window._export_successful()  # a double click on Save asks nothing
    assert asked == [] and "Already saved" in window.statusBar().currentMessage()
    (out / "report.md").unlink()
    window._export_successful()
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
    assert window.file_tree.topLevelItemCount() == 1

    window.output_path.setText(str(tmp_path / "out"))
    monkeypatch.setattr(MainWindow, "_ask", lambda *_args, **_: 0)
    assert window.close()
    assert (tmp_path / "out" / "report.md").exists()


def test_closing_while_files_convert_stops_them_and_closes(app, tmp_path, monkeypatch, asked):
    import sys

    window = MainWindow()
    window.show()
    monkeypatch.setattr(window._batch_converter._process, "_command",
                        lambda _request: [sys.executable, "-c", "import time; time.sleep(60)"])
    window.add_files(create_files(tmp_path, "slow.txt", "slow too.txt"))
    window._start_conversion()
    assert not window.close()
    assert window.isVisible() and window.cancel_button.text() == "Stopping…"
    finish(window, app)
    assert not window.isVisible()
    assert asked == ["Files are still converting"]
    window.deleteLater()


def test_a_list_of_2000_files_stays_quick(served, tmp_path):
    window, _service, _convert = served
    window.show()
    window._append_rows(create_files(tmp_path, *(f"{number}.txt" for number in range(2000))))
    batch = BatchConversionResult(".txt", tuple(_converted_batch(path).outcomes[0] for path in window._files))
    began = time.monotonic()
    window._conversion_finished(batch)
    window.file_tree.selectAll()
    window._remove_selected()
    assert time.monotonic() - began < 5  # it was a minute, and removing never came to an end


def test_only_the_moving_cells_are_painted_again(window, app, tmp_path):
    from document_converter.gui.pixel_widgets import ProgressDelegate

    painted = []

    class Recorder(ProgressDelegate):
        def paint(self, painter, option, index):
            painted.append(index.row())

    window._progress_delegate = Recorder(window.file_tree)
    window.file_tree.setItemDelegateForColumn(4, window._progress_delegate)
    window.resize(1280, 800)
    window.show()
    files = create_files(tmp_path, *(f"{number}.txt" for number in range(5)))
    window.add_files(files)
    window._file_started(files[2])
    app.processEvents()
    assert set(painted) == set(range(5))
    for _ in range(3):  # the first ones still meet the painting of a new window
        painted.clear()
        window._advance_pulse()
        app.processEvents()
    assert set(painted) == {2}


def test_the_preview_shows_the_beginning_of_a_document_with_endless_lines(window, tmp_path):
    source = create_files(tmp_path, "lines.txt")[0]
    window.add_files([source])
    window._conversion_finished(_converted_batch(source, "\n" * 150_000))
    assert window.preview.blockCount() <= 5_001
    assert "Preview shortened" in window.preview_summary.text()


def test_a_result_that_left_the_disk_can_be_made_again(window, tmp_path):
    class Gone(ConversionResult):
        markdown = property(lambda self: (_ for _ in ()).throw(FileNotFoundError(2, "gone")), lambda self, value: None)

    source = create_files(tmp_path, "large.txt")[0]
    window.add_files([source])
    window._conversion_finished(BatchConversionResult(
        ".txt", (FileConversionOutcome(source.resolve(), result=Gone(source.resolve(), "txt", "")),)))
    assert "Convert this file again" in window.preview.toPlainText()
    assert window.convert_button.text() == "Try 1 again"


def test_errors_say_what_to_do_and_keep_the_technical_text_under_details(window, tmp_path):
    from document_converter.gui.wording import plain_error

    assert "not there any more" in plain_error("ConversionProcessError: FileNotFoundError: Conversion failed; check")
    assert "Close it in other programs" in plain_error("PermissionError: File is not readable: x")
    assert "may be damaged" in plain_error("ConversionProcessError: Parser process exited with code 3; the file")
    assert plain_error("ConversionProcessError: UnsupportedSource: Error: is in the text") == "Error: is in the text"
    source = create_files(tmp_path, "broken.docx")[0]
    window.add_files([source])
    window._conversion_finished(BatchConversionResult(
        ".docx", (FileConversionOutcome(source.resolve(), error="ConversionProcessError: BadZipFile: Conversion failed; x"),)))
    assert window.error_banner.text().startswith("broken.docx could not be converted. This file could not be read")
    assert "BadZipFile" in window.details_view.toPlainText()


def test_a_busy_clipboard_is_not_reported_as_copied(window, tmp_path, monkeypatch):
    from types import SimpleNamespace

    source = create_files(tmp_path, "report.txt")[0]
    window.add_files([source])
    window._conversion_finished(_converted_batch(source))
    monkeypatch.setattr(QApplication, "clipboard", lambda: SimpleNamespace(
        setText=lambda _text: None, ownsClipboard=lambda: False, text=lambda: "something else"))
    window._copy_preview()
    assert "nothing was copied" in window.error_banner.text()
    assert window.copy_button.text() == "Copy"


def test_the_window_works_from_the_keyboard(served, app, tmp_path):
    from PySide6.QtTest import QTest

    window, service, _convert = served
    window.show()
    window.activateWindow()
    app.processEvents()
    assert window.focusWidget() is window.drop_zone.browse_button
    assert window.drop_zone.focusPolicy() == Qt.FocusPolicy.NoFocus  # its buttons take the keyboard
    window.add_files(create_files(tmp_path, "one.txt", "two.txt", "three.txt"))
    window.output_path.setText(str(tmp_path / "out"))

    QTest.keyClick(window, Qt.Key.Key_Return, Qt.KeyboardModifier.ControlModifier)
    assert window.focusWidget() is window.file_tree
    finish(window, app)
    QTest.keyClick(window, Qt.Key.Key_S, Qt.KeyboardModifier.ControlModifier)
    assert _statuses(window) == ["Saved"] * 3
    window._show_error("Something")
    QTest.keyClick(window, Qt.Key.Key_Escape)
    assert window.error_bar.isHidden()
    window.file_tree.setCurrentItem(window.file_tree.topLevelItem(1))
    QTest.keyClick(window.file_tree, Qt.Key.Key_Delete)
    assert [path.name for path in window._files] == ["one.txt", "three.txt"]
    assert window.preview_file.text() == "three.txt"
    QTest.keyClick(window.file_tree, Qt.Key.Key_A, Qt.KeyboardModifier.ControlModifier)
    QTest.keyClick(window.file_tree, Qt.Key.Key_Delete)
    assert window._files == []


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

    texts = ("foreground", "muted_foreground", "dim_text", "strong_text", "table_text", "math_text", "primary",
             "danger", "success", "success_text", "warning_chip")
    for colours, least in ((COLORS, 4.5), (COLORS | HIGH_CONTRAST, 7)):
        for text in texts:
            for behind in ("input", "surface"):
                bright, dark = sorted((light(colours[text]), light(colours[behind])), reverse=True)
                assert (bright + 0.05) / (dark + 0.05) >= least, (text, behind)


def test_dialogs_and_menus_do_not_put_light_text_on_a_light_system_theme(window):
    from PySide6.QtWidgets import QMessageBox

    menu = window.preview.createStandardContextMenu()
    for widget in (QMessageBox(QMessageBox.Icon.Question, "Title", "Text", parent=window), menu):
        widget.resize(200, 200)
        assert widget.grab().toImage().pixelColor(195, 100).lightness() < 80


def _failed(path, error="ValueError: no"):
    return FileConversionOutcome(path, error=error)


def test_a_tool_tip_shows_a_document_s_text_as_text_and_stays_on_the_screen(window, tmp_path):
    window.add_files(create_files(tmp_path, "report.docx"))
    window._conversion_finished(BatchConversionResult(".docx", (
        _failed(window._files[0], "KeyError: \"There is no item named '<img src=//evil/x.png>' in the archive\""),)))
    assert "<img" not in window.file_tree.topLevelItem(0).toolTip(3)
    assert "&lt;img" in window.file_tree.topLevelItem(0).toolTip(3)
    many = tip("\n".join(f"Warning {number}" for number in range(300)))
    assert many.count("<br>") == 11 and "289 more" in many
    assert tip("C:\\report.docx") == "C:\\report.docx"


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
    window.convert_button.click()
    window.cancel_button.click()  # it may be where Convert was
    assert not stopped
    window._started -= 1
    window.cancel_button.click()
    go_on.set()
    finish(window, app)
    assert stopped == [True]


def test_open_folder_shows_where_the_files_are_after_another_folder_was_chosen(window, tmp_path, monkeypatch):
    opened = []
    monkeypatch.setattr("document_converter.gui.main_window.QDesktopServices.openUrl",
                        lambda url: opened.append(Path(url.toLocalFile())) or True)
    window.add_files(create_files(tmp_path, "report.docx"))
    window._conversion_finished(_converted_batch(window._files[0]))
    window.output_path.setText(str(tmp_path / "first"))
    window._export_successful()
    window.output_path.setText(str(tmp_path / "second"))
    window._open_output_folder()
    assert opened == [tmp_path / "first"] and window.error_bar.isHidden()


def test_enter_presses_the_focused_button(window, app):
    pressed = []
    window.show()
    window.dismiss_button.clicked.connect(lambda: pressed.append(True))
    window._show_error("Trouble.")
    QTest.keyClick(window.dismiss_button, Qt.Key.Key_Return)
    assert pressed and window.error_bar.isHidden()


def test_removing_the_failed_files_removes_their_message(window, tmp_path):
    window.add_files(create_files(tmp_path, "bad.docx", "good.docx"))
    bad, good = window._files
    window._conversion_finished(BatchConversionResult(".docx", (_failed(bad), *_converted_batch(good).outcomes)))
    window.file_tree.setCurrentItem(window.file_tree.topLevelItem(0))
    window._remove_selected()
    assert window.error_bar.isHidden()
    assert [window.file_tree.topLevelItem(0).text(0), window.file_tree.topLevelItemCount()] == ["good.docx", 1]


def test_removing_half_of_a_large_list_does_not_freeze_the_window(window):
    for number in range(6_000):  # files on a disk would take longer than the test
        path = Path(f"C:/none/{number}.docx")
        item = QTreeWidgetItem([path.name, "DOCX", "1 KB", "Pending"])
        item.setData(0, Qt.ItemDataRole.UserRole, str(path))
        window._files.append(path)
        window._items[os.path.normcase(path)] = item
    window.file_tree.addTopLevelItems(list(window._items.values()))
    with QSignalBlocker(window.file_tree):
        for row in range(0, 6_000, 2):
            window.file_tree.topLevelItem(row).setSelected(True)
    started = time.perf_counter()
    window._remove_selected()
    assert time.perf_counter() - started < 2
    assert window._files[0].name == "1.docx" and window.file_tree.topLevelItemCount() == 3_000


def test_a_failed_save_gives_one_piece_of_advice(window, tmp_path, monkeypatch):
    window.add_files(create_files(tmp_path, "report.docx"))
    window._conversion_finished(_converted_batch(window._files[0]))
    window.output_path.setText(str(tmp_path))

    def refuse(*_args, **_kwargs):
        raise PermissionError("The disk is full. Free some space there.")
    monkeypatch.setattr(window._exporter, "export", refuse)
    window._export_successful()
    assert window.error_banner.text().endswith("The disk is full. Free some space there.")
    assert window.preview_summary.text() == "Not saved. The disk is full. Free some space there."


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
    assert "not enough free memory" in window.preview.toPlainText()
    window.output_path.setText(str(tmp_path / "out"))
    window._export_successful()
    assert list((tmp_path / "out").iterdir()) == []
    result.room = True
    window._export_successful()
    assert (tmp_path / "out" / "large.md").read_text() == "# Large"


def test_enter_never_answers_a_question_with_the_loss_of_files(window, tmp_path, asked):
    window.add_files(create_files(tmp_path, "report.docx"))
    window._conversion_finished(_converted_batch(window._files[0]))
    (tmp_path / "out").mkdir()
    (tmp_path / "out" / "report.md").write_text("mine")
    window.output_path.setText(str(tmp_path / "out"))
    window._export_successful()
    window._outcomes[window._path_key(window._files[0])] = _converted_batch(window._files[0]).outcomes[0]
    window._saved.clear()
    window._clear_files()
    assert asked == ["Files with these names exist", "Clear the list?"]
    assert asked.on_enter == ["Save only new names", "Go back"]
