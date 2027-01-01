"""The right panel, the words and the questions of the window."""

import gc
import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import textwrap
import time
from pathlib import Path

import pytest
from PySide6.QtCore import QEvent, Qt, QTimer
from PySide6.QtGui import QFocusEvent, QFontMetrics
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QLabel, QWidget

from document_converter.converters.office_package import ACCOUNT_LOCK, DAMAGED, LOCKED, UNKNOWN_LOCK
from document_converter.converters.pictures import TOO_LARGE as LARGE_PICTURE
from document_converter.core.models import TOO_LARGE, ConversionResult, FileConversionOutcome
from document_converter.gui.app import collect_here
from document_converter.gui import questions, result, wording
from document_converter.gui.parts import Key
from document_converter.gui.theme import load_theme_fonts
from document_converter.services.conversion_worker import DISK_FULL

REPORT, BUDGET = Path("C:/Library/Annual report 2025.pdf"), Path("C:/Library/Budget 2026.xlsx")
PICTURE = "data:image/png;base64," + "A" * 4000


@pytest.fixture(scope="module")
def app():
    application = QApplication.instance() or QApplication([])
    collect_here(application)
    load_theme_fonts()
    yield application
    gc.collect()
    gc.enable()


@pytest.fixture
def panel(app):
    widget = result.ResultPanel(lambda outcome: outcome.result.markdown)
    widget.resize(532, 604)
    widget.show()
    yield widget
    widget.close()
    widget.deleteLater()


def good(markdown="# Title\n\nText\n", notes=(), path=REPORT):
    return FileConversionOutcome(path, ConversionResult(path, path.suffix, markdown, tuple(notes)))


def bad(error, path=BUDGET):
    return FileConversionOutcome(path, error=error)


def tabs(panel):
    return [label for _, label in panel.tabs._tabs]


def said(panel):
    return " ".join(label.text() for label in panel.page.widget().findChildren(QLabel)).replace("\u200b", "")


def keys(panel):
    return {key.text(): key for key in panel.page.widget().findChildren(Key)}


# ---- words


def test_headlines_and_sentences():
    assert wording.empty()[0] == "Documents to Markdown"
    assert wording.looking(120) == ("Looking for files", "120 documents so far. Clear all ends the search.")
    paths = ["a.pdf", "b.pdf", "c.docx", "d.xlsx", "e.pptx", "f.csv"]
    assert wording.ready(paths) == ("6 files to convert", "PDF, Word, Excel and 2 other kinds.\nReady to convert.")
    assert wording.ready(["a.pdf"], "Added 1 file", "Left out 1: 1 already in the list")[1] == (
        "Added 1 file. Left out 1: 1 already in the list.")
    assert wording.converting([("Annual report 2025.pdf", 23, 48), ("notes.docx", 0, 0)], 7) == (
        "Converting 7 files", "Annual report 2025.pdf, page 24 of 48\nnotes.docx, reading")
    assert wording.stopped(1, 1)[1] == "1 file is converted. 1 still waits and can be converted later."
    assert wording.done(7, 0, [])[0] == "7 files converted"
    assert wording.done(7, 1, [])[1].startswith("1 file has a place worth a look.")
    assert wording.done(6, 0, [("Budget 2026.xlsx", DAMAGED)]) == (
        "6 converted, 1 failed", "Budget 2026.xlsx could not be read. The list says why and what to do.")
    assert wording.done(6, 0, [("a.pdf", DAMAGED)], on_disk=True)[0] == "6 saved, 1 failed"
    assert wording.saved(7, "C:/Documents/Markdown Output", 53) == (
        "Quest complete", "7 files and 53 pictures saved to Markdown Output.")
    assert wording.unsaved(1) == "1 converted file is not saved yet."
    assert wording.not_saved(5, 2, "Why.") == ("5 saved, 2 not saved", "Why.")


def test_lines_of_the_strip_fit_and_keep_the_ending():
    name = "A very long name of a report that nobody would ever type by hand.pdf"
    for letters in (35, 47, 49):
        line = wording.converting([(name, 23, 48)], 7, letters)[1]
        assert len(line) <= letters and ".pdf, " in line
    assert wording.middle("a\u202efdp.exe", 40) == "a\ufffdfdp.exe"
    assert len(textwrap.wrap(wording.done(999, 99, [])[1], 35)) == 2  # the usual end of a batch, in the small window


@pytest.mark.parametrize("error, title, password", [
    ("UnsupportedSource: This file is not there any more: it was moved, renamed or deleted", "This file is gone", False),
    ("PermissionError: [Errno 13] Permission denied", "Windows blocks this file", False),
    ("This file cannot be opened. Close it in the program that uses it, check", "Windows blocks this file", False),
    ("This file needs more memory than the app may use on this computer. Split", "This file is too large", False),
    ("Stopped, because nothing of this file was finished for 120 seconds.", "The app stopped this file", False),
    ("This workbook has more than 1,000,000 cells. Split it", "This file is too large", False),
    ("This workbook has too many cells. Split it, or delete unused rows and columns.", "This file is too large", False),
    (TOO_LARGE, "This file is too large", False),
    (LARGE_PICTURE, "This picture is too large", False),
    (LOCKED, "This file needs a password", True),
    (UNKNOWN_LOCK, "This file needs a password", True),
    (ACCOUNT_LOCK, "This file is locked to an account", False),
    (DAMAGED, "This file could not be read", False),
    (DISK_FULL, "The disk is full", False),
    ("The result is gone from the temporary folder. Convert this file again.", "This result is gone", False),
    ("KeyError: 'nobody foresaw this'", "This file could not be read", False),
    (None, "This file could not be read", False),
    ("Cancelled before conversion", "This file was stopped", False),
    ("FileNotFoundError: C:/Cancelled/password.pdf", "This file is gone", False),
])
def test_every_error_has_a_reason_and_steps(error, title, password):
    reason = wording.failure(error, BUDGET.name)
    assert (reason.title, reason.password) == (title, password)
    assert 1 <= len(reason.steps) <= 2
    assert "foresaw" not in " ".join((reason.row, *reason.steps))


def test_a_folder_that_takes_nothing():
    assert "room left on E:" in wording.save_failure(OSError(28, "No space left"), "E:\\Out")[0]
    for error in (OSError(28, "full"), PermissionError(13, "denied"), FileNotFoundError(2, "gone"), OSError(22, "other")):
        assert len(wording.save_failure(error, "E:\\Out")[0]) <= 58  # the second line of a row at 1280
    assert "does not allow" in wording.save_failure(PermissionError(13, "denied"), "E:\\Out")[1]
    replaced = PermissionError(13, "denied", "new.tmp", 5, "report.md")  # os.replace over a file that is open
    assert all("the old file" in text for text in wording.save_failure(replaced, "E:\\Out"))


# ---- the panel


def test_empty_and_nothing_selected(panel):
    assert panel.name.shown() == "What you get" and "It looks like this:" in said(panel)
    assert panel.copy_key.isHidden() and panel.tabs.isHidden()
    panel.show_result(None, None, "waiting")
    assert panel.name.shown() == "Result" and "Nothing is converted yet." in said(panel)
    panel.set_busy(True)
    assert "Press Convert" not in said(panel) and "when the file is done" in said(panel)
    panel.set_busy(False)
    panel.show_result(None, None, "none")
    assert "No file is selected." in said(panel)


def test_a_file_that_waits_and_converts(panel):
    panel.show_result(REPORT, None, "waiting")
    assert tabs(panel) == ["Markdown", "Details"] and "Not converted yet." in said(panel)
    assert not panel.copy_key.isEnabled() and "before this file is converted" in panel.copy_key.toolTip()
    panel.show_result(REPORT, None, "writing")
    panel.set_progress(23, 48)
    assert "Page 24 of 48" in said(panel)


def test_a_converted_file(panel):
    panel.show_result(REPORT, good(), "converted", [("Status", "Converted")])
    assert panel.stack.currentWidget() is panel.text and panel.text.toPlainText() == "# Title\n\nText"
    assert panel.foot.text() == "3 lines, 14 characters"
    assert panel.text_key.isHidden() and tabs(panel) == ["Markdown", "To check", "Details"]
    panel.copy_key.click()
    assert QApplication.clipboard().text() == "# Title\n\nText\n" and panel.copy_key.text() == "Copied"
    panel.open_tab("details")
    assert "Lines\t3" in panel.details_text.toPlainText()


def test_pictures_are_short_on_the_screen_whole_in_copy_and_gone_in_text_only(panel):
    markdown = f"# A\n\n![Map \\[1\\]][hybrid-media-1] ![other][x]\n\n<img alt=\"Plan\" src=\"{PICTURE}\">\n\n[hybrid-media-1]: {PICTURE}\n"
    panel.show_result(REPORT, good(markdown), "converted")
    assert "A" * 100 not in panel.text.toPlainText() and not panel.text_key.isHidden()
    panel.copy_key.click()
    assert QApplication.clipboard().text() == markdown
    panel.text_key.click()
    assert QApplication.clipboard().text() == "# A\n\n[Picture: Map \\[1\\]] ![other][x]\n\n[Picture: Plan]\n"


def test_text_without_pictures_never_becomes_a_link():
    evil = "(javascript:alert(1))"
    for picture in (f'<img alt="x" src="{PICTURE}">', f"![x]({PICTURE})"):
        assert result.without_pictures(picture + evil) == f"[Picture: x\\]{evil}"
        assert result.without_pictures(f"{picture}: https://a.b") == "[Picture: x\\]: https://a.b"
        assert result.without_pictures(f"{picture} (see)") == "[Picture: x] (see)"
    assert result.without_pictures(f'<img alt="x]{evil} [y" src="{PICTURE}">') == f"[Picture: x\\]{evil} \\[y]"


def test_text_without_pictures_has_no_empty_section_of_pictures():
    section = "\n---\n\n# Embedded document images\n\n"
    source, data = "<!-- Source media: Embedded image: image1.png -->\n\n", f"[hybrid-media-1]: {PICTURE}\n"
    assert result.without_pictures(f"Text\n\n![Logo][hybrid-media-1]\n{section}{source}{data}") == "Text\n\n[Picture: Logo]\n"
    assert result.without_pictures(f"Text\n\n![Logo][hybrid-media-1]\n{section}{data}") == "Text\n\n[Picture: Logo]\n"
    # A picture without a place in the text stands in that section and stays.
    assert result.without_pictures(f"Text\n{section}{source}![Logo][hybrid-media-1]\n\n{data}") == f"Text\n{section}{source}[Picture: Logo]\n"


def test_text_without_pictures_is_quick_on_hostile_text():
    hostile = "![" * 200_000 + "<img " * 100_000 + "][" * 100_000
    started = time.process_time()
    assert result.without_pictures(hostile) == hostile
    assert time.process_time() - started < 3


def test_a_very_long_text_is_shortened_on_the_screen_only(panel):
    panel.show_result(REPORT, good("line\n" * 9000), "converted")
    text = panel.text.toPlainText()
    assert text.endswith(result.SHORTENED) and text.count("\n") < 5010
    assert panel.foot.text().startswith("9,000 lines")


def test_an_endless_word_does_not_freeze_the_window(panel):
    panel.show_result(REPORT, good("x" * 100_000 + " end " + "\u6f22" * 3000), "converted")
    text = panel.text.toPlainText()
    assert len(text) < 5000 and "saved in full) end" in text and "\u6f22" * 3000 in text


def test_a_file_name_stays_one_line_that_reads_forwards():
    assert wording.one_line("a\u202egnp.txt\n") == "a\ufffdgnp.txt\ufffd"
    assert wording.one_line("Laporan\u00a02025 \u0645\u06cc\u200c\u062e.txt") == "Laporan 2025 \u0645\u06cc\u200c\u062e.txt"
    assert "\u202e" not in wording.tip("C:\\x\\a\u202egnp.txt")


def test_thai_without_spaces_does_not_freeze_the_window(panel):
    paragraph = "\u0e01\u0e34\u0e19" * 900
    panel.show_result(REPORT, good(f"{paragraph}\n\n" + paragraph * 60), "converted")
    text = panel.text.toPlainText()
    assert text.startswith(paragraph + "\n") and len(text) < 7000 and "saved in full" in text


def test_a_file_without_text(panel):
    panel.show_result(REPORT, good("\n"), "converted")
    assert result.NO_TEXT in said(panel)


def test_notes_are_text_and_never_html(panel):
    panel.show_result(REPORT, good(notes=["<b>One</b>", "Two"]), "check")
    assert tabs(panel)[1] == "To check 2"
    panel.open_tab("check")
    assert "<b>One</b> Two" in said(panel)
    assert all(label.textFormat() == Qt.TextFormat.PlainText for label in panel.page.widget().findChildren(QLabel))


def test_the_next_file_to_check_keeps_the_tab(panel):
    noted = good(notes=["Look"], path=BUDGET)
    shown = []
    panel.show_file.connect(lambda path: (shown.append(path), panel.show_result(BUDGET, noted, "check")))
    panel.show_result(REPORT, good(), "converted")
    panel.open_tab("check")
    assert "Nothing to check in this file." in said(panel) and not keys(panel)
    panel.set_to_check({BUDGET: 2})
    assert "Budget 2026.xlsx has 2 places worth a look." in said(panel)
    keys(panel)["Show it"].click()
    assert shown == [str(BUDGET)] and panel.tabs.current == "check" and "Look" in said(panel)


def test_a_failed_file(panel):
    asked = []
    panel.retry.connect(asked.append)
    panel.remove.connect(asked.append)
    panel.show_result(BUDGET, bad("PermissionError: [Errno 13]"), "failed")
    assert tabs(panel) == ["What happened", "Details"] and panel.foot.isHidden()
    assert "Close Budget 2026.xlsx in other programs, usually Excel." in said(panel)
    keys(panel)["Try again"].click()
    keys(panel)["Remove"].click()
    assert asked == [str(BUDGET)] * 2
    panel.set_busy(True)
    assert not keys(panel)["Try again"].isEnabled()
    panel.open_tab("details")
    assert "PermissionError: [Errno 13]" in panel.details_text.toPlainText()


@pytest.mark.parametrize("error, title", [
    ("This PDF is password-protected. Save a copy without the password and convert again.", "This file needs a password"),
    (LOCKED, "This file needs a password"),
    ("The password was not right. Type it again.", "That password was not right")])
def test_a_locked_file_leads_to_its_field(panel, error, title):
    panel.show_result(REPORT, bad(error, REPORT), "failed")
    assert title in said(panel) and "Type the password in the list" in said(panel)
    assert "Enter password" in keys(panel) and "Try again" not in keys(panel)
    panel.show_result(BUDGET, bad(UNKNOWN_LOCK), "failed")
    assert "Try again" in keys(panel) and "Type the password" not in said(panel)


@pytest.mark.parametrize("problem, words", [
    (MemoryError(), "not enough free memory"), (None, "not enough free memory"), (OSError(), "This result is gone")])
def test_a_result_that_cannot_be_read(app, problem, words):
    def read(outcome):
        if problem:
            raise problem

    panel = result.ResultPanel(read)
    panel.show_result(REPORT, good(), "converted")
    assert words in said(panel) and not panel.copy_key.isEnabled()
    panel.deleteLater()


def test_small_window_and_long_names(panel):
    panel.set_compact(True)
    panel.resize(440, 354)
    path = Path("C:/" + "n" * 150 + ".pdf")
    panel.show_result(path, good(f"![a][m]\n\n[m]: {PICTURE}\n", path=path), "converted")
    QApplication.processEvents()
    assert panel.text_key.text() == "Text" and panel.name.shown().endswith(".pdf")
    assert panel.name.geometry().right() < panel.copy_key.geometry().left() + 8
    assert panel.text_key.geometry().right() <= panel.width() - 4 - 8
    assert QFontMetrics(panel.text.font()).horizontalAdvance("files") == 50  # "fi" is two letters


@pytest.mark.parametrize("reason, lit", [(Qt.FocusReason.TabFocusReason, True), (Qt.FocusReason.MouseFocusReason, False)])
def test_the_keyboard_sees_that_it_is_in_the_reading_pane(panel, reason, lit):
    panel.show_result(REPORT, good(), "converted")
    QApplication.sendEvent(panel.text, QFocusEvent(QEvent.Type.FocusIn, reason))
    assert panel.well.lit is lit
    QApplication.sendEvent(panel.text, QFocusEvent(QEvent.Type.FocusOut))
    assert not panel.well.lit


# ---- questions


def test_the_harmless_answer_is_gold_and_has_the_focus(app):
    window = QWidget()
    window.resize(1000, 530)
    window.show()
    question = questions.Question(window, "Clear the list?", "Lost <b>", ("Clear the list", "Go back"), 1)
    question.show()
    QApplication.processEvents()
    assert question.keys[1].look == "gold answer" and question.focusWidget() is question.keys[1]
    assert question.keys[1].x() > question.keys[0].x() and question.size() == window.size()
    assert question.words.textFormat() == Qt.TextFormat.PlainText
    assert question.rect().contains(question.panel.geometry())
    QTest.keyClick(question.keys[1], Qt.Key.Key_Return)
    assert question.answer == 1 and not question.isVisible()
    window.close()


@pytest.mark.parametrize("key, answer", [(Qt.Key.Key_Escape, 2), (Qt.Key.Key_Return, 0)])
def test_ask(app, key, answer):
    window = QWidget()
    window.show()
    QTimer.singleShot(50, lambda: QTest.keyClick(QApplication.activeModalWidget().focusWidget(), key))
    assert questions.ask(window, "Save before closing?", "Text", "Save and close", "Close without saving", "Go back") == answer
    window.close()
