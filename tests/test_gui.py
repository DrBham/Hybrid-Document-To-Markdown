import os
import time
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from PySide6.QtWidgets import QApplication
from PySide6.QtCore import QMimeData, QPoint, QPointF, QUrl, Qt
from PySide6.QtCore import QTimer
from PySide6.QtGui import QDragEnterEvent, QDragMoveEvent, QDropEvent
from PySide6.QtWidgets import QPlainTextEdit

from document_converter.core.validator import SUPPORTED_FORMATS
from document_converter.core.models import (
    BatchConversionResult,
    ConversionResult,
    FileConversionOutcome,
)
from document_converter.gui.main_window import MainWindow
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
        "Text document (.txt)"
    )
    assert ".TXT" in window.drop_zone.drop_hint.text()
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


def test_file_type_selector_filters_added_files(window, tmp_path):
    pdf_index = window.drop_zone.format_selector.findText(
        "PDF document (.pdf)"
    )
    window.drop_zone.format_selector.setCurrentIndex(pdf_index)
    txt_file = create_files(tmp_path, "notes.txt")[0]

    window.add_files([txt_file])

    assert window.file_tree.topLevelItemCount() == 0
    assert ".PDF" in window.error_banner.text()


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
    assert window.drop_zone.selected_extensions() == (".pdf",)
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
    assert window.summary_label.text() == "2 files selected · .PDF batch"
    assert "1 unsupported or missing file(s) skipped" in window.statusBar().currentMessage()


def test_drop_rejects_mixed_supported_formats_without_partial_state(window, tmp_path):
    pdf, docx = create_files(tmp_path, "one.pdf", "two.docx")

    window.drop_zone.dropEvent(drop_event(file_mime(pdf, docx)))

    assert window.file_tree.topLevelItemCount() == 0
    assert "different formats" in window.error_banner.text()
    assert window.drop_zone.selected_extensions() == (".txt",)


def test_browse_still_uses_selected_format(window, tmp_path, monkeypatch):
    source = create_files(tmp_path, "chosen file.pdf")[0]
    pdf_index = window.drop_zone.format_selector.findText("PDF document (.pdf)")
    window.drop_zone.format_selector.setCurrentIndex(pdf_index)
    monkeypatch.setattr(
        "document_converter.gui.main_window.QFileDialog.getOpenFileNames",
        lambda *args, **kwargs: ([str(source)], "PDF document (*.pdf)"),
    )

    window._choose_files()

    assert window.file_tree.topLevelItemCount() == 1
    assert window.file_tree.topLevelItem(0).text(0) == source.name


def test_add_files_accepts_same_extension_case_insensitively(
    window,
    tmp_path,
):
    files = create_files(tmp_path, "one.PDF", "two.pdf")
    pdf_index = window.drop_zone.format_selector.findText(
        "PDF document (.pdf)"
    )
    window.drop_zone.format_selector.setCurrentIndex(pdf_index)

    window.add_files(files)

    assert window.file_tree.topLevelItemCount() == 2
    assert window.summary_label.text() == "2 files selected · .PDF batch"
    assert window.convert_button.isEnabled()


def test_file_type_selector_skips_other_extensions(window, tmp_path):
    files = create_files(tmp_path, "one.pdf", "two.docx")
    pdf_index = window.drop_zone.format_selector.findText(
        "PDF document (.pdf)"
    )
    window.drop_zone.format_selector.setCurrentIndex(pdf_index)

    window.add_files(files)

    assert window.file_tree.topLevelItemCount() == 1
    assert window.file_tree.topLevelItem(0).text(0) == "one.pdf"
    assert "1 unsupported or missing file(s) skipped" in (
        window.statusBar().currentMessage()
    )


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
    assert window.preview_file.toolTip() == str(source.resolve())
    assert "report.md" in window.details_view.toPlainText()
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
        "Text document (.txt)"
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
    assert ".PDF" in window.drop_zone.drop_hint.text()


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

    assert window.format_buttons.button(0).text() == "TXT  2"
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
    from document_converter.gui.main_window import FORMAT_OPTIONS
    from document_converter.gui.pixel_widgets import FILE_TYPES

    listed = [extension for _, extensions in FORMAT_OPTIONS for extension in extensions]
    assert sorted(listed) == sorted(SUPPORTED_FORMATS)
    assert set(FILE_TYPES) >= set(SUPPORTED_FORMATS)  # pictures have an icon, but no reader yet


def test_small_screens_get_a_selector_instead_of_the_format_list(window, app):
    from document_converter.gui.main_window import SIDEBAR_SIZE

    window.show()
    window.drop_zone.format_selector.setCurrentIndex(1)  # the widest hint
    for size, listed in ((SIDEBAR_SIZE, True), (window.minimumSize(), False)):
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
