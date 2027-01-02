"""The painted parts of the window: scene, rows, keys, tabs and the clock that moves them."""

import gc
import os
import subprocess
import sys

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QPoint, Qt
from PySide6.QtGui import QFocusEvent
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QTreeWidgetItem, QWidget

from document_converter.gui.app import collect_garbage_in_this_thread
from document_converter.gui import animation, artwork, file_list
from document_converter.gui.animation import animation_clock
from document_converter.gui.widgets import PixelButton, ProgressMeter, FramedPanel, PixelTabs, InsetFrame
from document_converter.gui.status_strip import StatusStrip
from document_converter.gui.theme import APP_STYLESHEET, load_theme_fonts


@pytest.fixture(scope="module", autouse=True)
def app():
    app = QApplication.instance() or QApplication([])
    collect_garbage_in_this_thread(app)
    load_theme_fonts()
    yield app
    gc.collect()
    gc.enable()


@pytest.fixture(autouse=True)
def lively():
    """Effects on, whatever Windows says; nothing may move after a test."""
    moving = animation_clock()
    was, moving._is_motion_reduced = moving._is_motion_reduced, False
    yield moving
    moving._widget_by_step.clear()
    moving._start_or_stop()
    moving._is_motion_reduced = was


@pytest.fixture
def styled():
    app = QApplication.instance()
    app.setStyleSheet(APP_STYLESHEET)  # as in the real window
    yield
    app.setStyleSheet("")


def shown(widget, width, height):
    widget.resize(width, height)
    widget.show()
    QTest.qWaitForWindowExposed(widget)
    return widget


def colours(widget, rect=None):
    image = widget.grab(rect).toImage() if rect else widget.grab().toImage()
    return {image.pixelColor(x, y).name() for x in range(0, image.width(), 2) for y in range(0, image.height(), 2)}


def fill(tree, *files):
    items = []
    for name, state, *more in files:
        item = QTreeWidgetItem([name])
        tree.addTopLevelItem(item)
        for role, value in zip((file_list.STATUS_WORD_ROLE, file_list.REASON_ROLE, file_list.DONE_ROLE, file_list.TOTAL_ROLE), more):
            item.setData(0, role, value)
        item.setData(0, file_list.STATE_ROLE, state)
        items.append(item)
    return items


def test_every_picture_lies_inside_its_sheet():
    for name, (file, x, y, width, height) in artwork._load_picture_places().items():
        sheet = artwork._load_sheet(file)
        assert not sheet.isNull() and sheet.rect().contains(x, y) and sheet.rect().contains(x + width - 1, y + height - 1), name


def test_scene_shows_waiting_scrolls_finished_books_and_an_open_chest():
    desk = artwork.DeskScene(363, 50)
    assert ("desk_asleep", artwork.furniture_positions(363)["desk"], 7) in desk.layers()
    desk.file_count, desk.waiting_count, desk.converted_count, desk.failed_count = 7, 2, 3, 1
    names = [name for name, _, _ in desk.layers()]
    assert (names.count("scroll"), names.count("book"), names.count("torn")) == (2, 3, 1) and "desk_ready" in names
    desk.converted_count = 0
    desk.show_saved_files(3)
    pictures_shown = 0
    while desk.is_moving and pictures_shown < 40:
        desk.advance_frame()
        pictures_shown += 1
    assert pictures_shown == 14 and "chest3" in [name for name, _, _ in desk.layers()]


def test_scene_repaints_only_what_changed():
    desk = artwork.DeskScene(363, 50)
    desk.file_count, desk.is_busy = 3, True
    desk.refresh()
    areas = [desk.advance_frame() for _ in range(16)]
    assert sum(not area.isEmpty() for area in areas) == 8  # the scribe moves in every second picture
    assert max(area.width() * area.height() for area in areas) < 600


def test_calm_shows_the_end_at_once(lively):
    desk = artwork.DeskScene(363, 50, is_motion_reduced=True)
    desk.file_count = desk.converted_count = 2
    desk.show_added_files()
    desk.show_finished_file(True)
    desk.show_saved_files(2)
    assert not desk.is_moving and desk.lid_frame == 3
    strip = shown(StatusStrip(), 1248, 116)
    lively._is_motion_reduced = True
    strip.set_counts(3, 0, 0, 0, 0, 3)
    strip.show_message("Quest complete", "3 files saved to Notes.", has_ribbon=True)
    assert strip._ribbon_frame == 4 and not lively.is_running
    strip.close()


def test_clock_runs_only_while_something_moves_and_is_in_sight(lively):
    strip = shown(StatusStrip(), 1248, 116)
    strip.set_counts(3, 3, 0, 0, 0, 0)
    assert not lively.is_running
    strip.set_busy(True)
    assert lively.is_running
    strip.hide()
    QTest.qWait(20)
    assert not lively.is_running
    strip.show()
    QTest.qWait(20)
    assert lively.is_running
    strip.set_busy(False)
    lively._tick()
    assert not lively.is_running
    strip.close()


def test_strip_leads_to_failed_files_and_places_to_check():
    strip = shown(StatusStrip(), 1248, 116)
    heard = []
    strip.failed_clicked.connect(lambda: heard.append("failed"))
    strip.to_check_clicked.connect(lambda: heard.append("check"))
    strip.set_counts(4, 0, 2, 0, 0, 2)
    assert not strip._failed_button.isVisible() and not strip._to_check_button.isVisible()
    strip.set_counts(4, 0, 2, 1, 1, 1)
    assert (strip._failed_button.text(), strip._to_check_button.text()) == ("1 failed", "1 to check")
    QTest.mouseClick(strip._failed_button, Qt.MouseButton.LeftButton)
    strip._to_check_button.setFocus()
    QTest.keyClick(strip._to_check_button, Qt.Key.Key_Space)
    assert heard == ["failed", "check"]
    strip.show_message("3 converted, 1 failed", "Plan.pdf could not be read.", is_bad=True)
    assert strip.accessibleName() == "3 converted, 1 failed. Plan.pdf could not be read."
    strip.close()


def test_a_sentence_too_long_for_the_strip_ends_visibly_and_is_whole_in_the_hint():
    strip = shown(StatusStrip(), 1248, 116)
    strip.show_message("3 files to convert", "Added 3 files from Reports. Left out 3: 1 of other types, 1 temporary Office file, 1 hidden folder.")
    lines = strip._shown_sentence.split("\n")
    assert len(lines) == 2 and max(map(len, lines)) <= 47 and lines[1].endswith(" …")
    assert "1 hidden folder." in strip.toolTip()
    strip.show_message("3 files to convert", "Added 3 files.")
    assert strip._shown_sentence == "Added 3 files." and not strip.toolTip()
    strip.close()


def test_thousands_of_files_stay_inside_a_small_strip():
    strip = StatusStrip()
    strip.set_compact(True)
    shown(strip, 984, 96)
    strip.show_message("10,000 converted, 135 failed", "Text")
    strip.set_counts(10000, 0, 0, 0, 0, 10000)
    image = strip.grab().toImage()
    light = {artwork.STRONG_TEXT.lower(), artwork.GOLD.lower()}
    words, scene = strip._message_area(), strip._scene_area()
    beside = [x for x in range(words.right() - 3, scene.x()) for y in range(12, 50) if image.pixelColor(x, y).name() in light]
    assert not beside
    x, y = strip._counter_positions()[2]
    assert x + 6 * 10 > scene.right() - 16  # the case is real: six small letters end at the edge, large ones would not fit
    strip.close()


def test_rows_show_state_reason_and_progress():
    tree = shown(file_list.FileList(), 656, 464)
    items = fill(tree, ("a.pdf", "waiting"), ("b.docx", "failed", "", "Windows blocks this file."), ("c.png", "writing", "", "", 3, 4))
    heights = [tree.visualItemRect(item).height() for item in items]
    assert heights == [40, 70, 40]
    seal, word = tree._status_columns(tree.visualItemRect(items[2]))
    assert artwork.GOLD.lower() in colours(tree.viewport(), tree.visualItemRect(items[2]).adjusted(word, 0, 0, 0))
    items[1].setData(0, file_list.REASON_ROLE, "")
    items[1].setData(0, file_list.STATE_ROLE, "converted")
    QApplication.processEvents()
    assert tree.visualItemRect(items[1]).height() == 40
    tree.close()


def test_word_of_a_row_leads_to_its_file():
    tree = shown(file_list.FileList(), 656, 464)
    items = fill(tree, ("a.pdf", "check", "2 to check"), ("b.pdf", "converted"))
    heard = []
    tree.status_clicked.connect(heard.append)
    for item in items:
        rect = tree.visualItemRect(item)
        QTest.mouseClick(tree.viewport(), Qt.MouseButton.LeftButton, pos=QPoint(tree._status_columns(rect)[1] + 5, rect.y() + 20))
    assert heard == [items[0]]
    tree.close()


def test_rows_stop_moving_when_they_are_done_or_gone(lively):
    tree = shown(file_list.FileList(), 656, 464)
    first, second = fill(tree, ("a.pdf", "writing"), ("b.pdf", "writing"))
    tree.mark_new([first])
    assert lively.is_running
    first.setData(0, file_list.STATE_ROLE, "converted")
    tree.animate_status(first)
    assert tree._status_picture(id(first), "converted") == "row_converted_1"
    tree.clear()
    del first, second
    lively._tick()
    assert not lively.is_running
    tree.close()


def test_clock_stops_when_the_row_at_work_is_taken_away(lively):
    tree = shown(file_list.FileList(), 656, 464)
    item, = fill(tree, ("a.pdf", "writing"))
    tree.takeTopLevelItem(0)
    lively._tick()
    assert not lively.is_running and not tree._converting_rows
    tree.close()


def test_key_that_is_off_says_why():
    window = shown(QWidget(), 300, 200)
    key = PixelButton("Remove", "trash", "small", window)
    key.setToolTip("Remove the selected files from the list")
    key.set_disabled_reason("Select a file in the list first.")
    key.show()
    assert not key.isEnabled() and key.toolTip() == "Select a file in the list first."
    key.set_disabled_reason("")
    assert key.isEnabled() and key.toolTip() == "Remove the selected files from the list"
    window.close()


def test_gold_key_ignores_the_second_click_of_a_double_click():
    key = shown(PixelButton("Convert 2 files", "pen", "gold"), 324, 52)
    pressed = []
    key.clicked.connect(lambda: pressed.append(key.text()))
    key.clicked.connect(lambda: key.show_as("Save 2 files", "save"))
    QTest.mouseClick(key, Qt.MouseButton.LeftButton)
    QTest.mouseClick(key, Qt.MouseButton.LeftButton)
    assert pressed == ["Convert 2 files"]
    QTest.keyClick(key, Qt.Key.Key_Return)
    assert pressed[1:] == ["Save 2 files"]
    key.close()


def test_tabs_work_with_mouse_and_arrows():
    tabs = PixelTabs()
    tabs.set_tabs([("markdown", "Markdown"), ("check", "To check 2"), ("details", "Details")], "markdown")
    shown(tabs, tabs.sizeHint().width(), 38)
    heard = []
    tabs.changed.connect(heard.append)
    QTest.mouseClick(tabs, Qt.MouseButton.LeftButton, pos=QPoint(150, 20))
    QTest.keyClick(tabs, Qt.Key.Key_Right)
    QTest.keyClick(tabs, Qt.Key.Key_Right)
    assert heard == ["check", "details", "markdown"] and tabs.current == "markdown"
    tabs.set_tabs([("happened", "What happened"), ("details", "Details")])
    assert tabs.current == "happened"
    tabs.close()


def test_effects_follow_the_setting_of_windows(monkeypatch):
    for animates in (True, False):
        monkeypatch.setattr(animation, "are_windows_animations_on", lambda: animates)
        assert animation.AnimationClock().is_motion_reduced is not animates


def test_frames_and_meter_paint_in_the_colours_of_the_design(lively):
    meter = ProgressMeter()
    meter.set_progress(1, 2, "1 of 2 done")
    assert {artwork.GOLD.lower(), artwork.INSET_BACKGROUND} <= colours(shown(meter, 324, 52)) and meter.accessibleName() == "1 of 2 done, 50 percent"
    assert "#211f1c" in colours(shown(FramedPanel(), 100, 80)) and artwork.INSET_BACKGROUND in colours(shown(InsetFrame(), 100, 80))


def test_focus_ring_follows_the_keyboard_and_survives_another_window():
    key = shown(PixelButton("Copy", "copy"), 98, 44)
    for reason, visible in ((Qt.FocusReason.MouseFocusReason, False), (Qt.FocusReason.ActiveWindowFocusReason, False),
                            (Qt.FocusReason.TabFocusReason, True), (Qt.FocusReason.ActiveWindowFocusReason, True)):
        QApplication.sendEvent(key, QFocusEvent(QFocusEvent.Type.FocusIn, reason))
        assert key._is_keyboard_focus is visible
    QApplication.sendEvent(key, QFocusEvent(QFocusEvent.Type.FocusIn, Qt.FocusReason.OtherFocusReason))
    assert key._is_keyboard_focus  # the window moved the focus after a key was pressed
    QTest.mouseClick(key, Qt.MouseButton.LeftButton)
    QApplication.sendEvent(key, QFocusEvent(QFocusEvent.Type.FocusIn, Qt.FocusReason.OtherFocusReason))
    assert not key._is_keyboard_focus
    key.close()


def test_long_word_of_a_saved_row_fits_the_small_window():
    tree = file_list.FileList()
    assert tree._fit_status_text("Saved, 2 to check") == "Saved, 2 to check"
    tree.set_compact(True)
    assert tree._fit_status_text("Saved, 12 to check") == "Saved, check 12" and tree._fit_status_text("2 to check") == "2 to check"


def test_bar_gives_way_to_a_long_text():
    meter = ProgressMeter()
    meter.set_progress(1200, 2000, "1,200 of 2,000 saved")
    shown(meter, 292, 52)
    gold = [x for x in range(meter.width()) if meter.grab().toImage().pixelColor(x, 26).name() == artwork.GOLD.lower()]
    assert gold and min(gold) > 4 + 12 + 200
    meter.close()


@pytest.mark.parametrize("compact", [False, True])
@pytest.mark.parametrize("done, total", [(148, 160), (1480, 1600)])
def test_page_numbers_of_a_long_file_are_not_cut(monkeypatch, compact, done, total):
    listed = file_list.FileList()
    listed.set_compact(compact)
    item = QTreeWidgetItem(["a.pdf"])
    listed.addTopLevelItem(item)
    for role, value in ((file_list.DONE_ROLE, done), (file_list.TOTAL_ROLE, total), (file_list.STATE_ROLE, "writing")):
        item.setData(0, role, value)
    written, write = {}, artwork.draw_text
    monkeypatch.setattr(artwork, "draw_text", lambda painter, x, y, words, *rest: written.update({words: x}) or write(painter, x, y, words, *rest))
    shown(listed, 500, 100).grab()
    words = f"{done} of {total}"
    assert written[words] + len(words) * 10 <= listed.viewport().width()
    listed.close()


def test_rows_below_a_new_reason_move_down():
    tree = shown(file_list.FileList(), 656, 464)
    items = fill(tree, *((f"{n}.pdf", "waiting") for n in range(5)))
    tree.grab()
    items[1].setData(0, file_list.REASON_ROLE, "Could not be read.")
    QTest.qWait(20)
    assert tree.visualItemRect(items[2]).y() == 110
    on_screen = tree.screen().grabWindow(tree.winId()).toImage()
    assert on_screen == tree.grab().toImage().convertToFormat(on_screen.format())
    tree.close()


def test_saved_rows_follow_one_another(lively):
    tree = shown(file_list.FileList(), 656, 464)
    items = fill(tree, ("a.pdf", "saved"), ("b.pdf", "saved", "Saved, 2 to check"), ("c.pdf", "saved"))
    lively._timer.stop()
    for item in items:
        tree.animate_status(item)
    assert [tree._status_frames[id(item)] for item in items] == [0, -1, -2]
    seen = [tree.grab().toImage()]
    for _ in range(6):
        tree._next_frame()
        seen.append(tree.grab().toImage())
    assert not tree._status_frames and all(one != other for one, other in zip(seen[:3], seen[1:4]))
    tree.close()


def test_password_is_handed_on_once_and_not_kept(styled):
    tree = shown(file_list.FileList(), 656, 464)
    first, locked = fill(tree, ("a.pdf", "converted"), ("Contract.pdf", "failed"))
    heard = []
    tree.password_given.connect(lambda item, typed: heard.append((item.text(0), typed)))
    tree.show_password_field(locked)
    tree.setCurrentItem(locked)
    QTest.qWait(20)
    line = tree.itemWidget(locked, 0)
    assert tree.visualItemRect(locked).height() == 76 and line.y() > tree.visualItemRect(locked).y() + 30
    QTest.keyClick(tree, Qt.Key.Key_Return)
    assert line.field.hasFocus()
    QTest.keyClick(line.field, Qt.Key.Key_Return)  # nothing typed, nothing sent
    QTest.keyClicks(line.field, "geheim 1")
    assert line.field.displayText() == "\u2022" * 8
    QTest.keyClick(line.field, Qt.Key.Key_Return)
    assert heard == [("Contract.pdf", "geheim 1")] and not line.field.text() and not line.field.isUndoAvailable()
    tree.set_password_fields_disabled("Not while files convert.")
    assert not line.field.isEnabled() and line.unlock_button.toolTip() == line.field.toolTip() == "Not while files convert."
    tree.hide_password_field(locked)
    QTest.qWait(20)
    assert tree.itemWidget(locked, 0) is None and tree.visualItemRect(locked).height() == 40
    tree.close()


BATCH_IN_PIECES = """
from PIL import Image, ImageChops
from PySide6.QtGui import QImage
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QWidget
from document_converter.gui.animation import animation_clock
from document_converter.gui.status_strip import StatusStrip
from document_converter.gui.theme import load_theme_fonts

app = QApplication([])
load_theme_fonts()
animation_clock()._is_motion_reduced = False
window = QWidget()
window.setStyleSheet("background: #171614")
window.resize(1600, 200)  # the offscreen screen hands out as many pixels as this, so the strip has to be smaller
strip = StatusStrip(window)
strip.set_compact(True)
strip.setGeometry(8, 8, 984, 96)
window.show()
QTest.qWaitForWindowExposed(window)
animation_clock()._timer.setInterval(10 ** 6)
strip.set_counts(3, 3, 0, 0, 0, 0)
strip.show_added_files()
steps = {4: lambda: strip.set_busy(True), 5: strip.show_started_file, 9: lambda: (strip.set_counts(3, 0, 3, 0, 0, 0), strip.show_finished_file(True)),
         15: lambda: (strip.set_counts(3, 0, 0, 0, 0, 3), strip.show_saved_files(3), strip.show_message("Quest complete", "Saved.", has_ribbon=True))}
for picture in range(30):
    steps.get(picture, lambda: None)()
    animation_clock()._tick()
    app.processEvents()
    on_screen = window.screen().grabWindow(window.winId()).toImage()
    assert on_screen.width() > 992 * window.devicePixelRatio()
    pieces, whole = (image.convertToFormat(QImage.Format.Format_RGB888) for image in (on_screen, window.grab().toImage().copy(on_screen.rect())))
    pieces, whole = (Image.frombuffer("RGB", image.size().toTuple(), bytes(image.constBits()), "raw", "RGB", image.bytesPerLine(), 1)
                     for image in (pieces, whole))
    assert max(high for _low, high in ImageChops.difference(pieces, whole).getextrema()) < 8, picture
"""


@pytest.mark.parametrize("scale", ["1.25", "1.5"])
def test_pieces_of_the_scene_fit_together_at_every_scale(scale):
    env = {**os.environ, "QT_SCALE_FACTOR": scale, "PYTHONPATH": os.pathsep.join(sys.path)}
    done = subprocess.run([sys.executable, "-c", BATCH_IN_PIECES], env=env, capture_output=True, text=True, timeout=60)
    assert done.returncode == 0, done.stderr[-600:]
