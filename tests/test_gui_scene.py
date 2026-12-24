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

from document_converter.gui.app import collect_here
from document_converter.gui import motion, pictures, rows
from document_converter.gui.motion import clock
from document_converter.gui.parts import Key, Meter, Panel, Tabs, Torch, Well
from document_converter.gui.strip import Strip
from document_converter.gui.theme import APP_STYLESHEET, load_theme_fonts


@pytest.fixture(scope="module", autouse=True)
def app():
    app = QApplication.instance() or QApplication([])
    collect_here(app)
    load_theme_fonts()
    yield app
    gc.collect()
    gc.enable()


@pytest.fixture(autouse=True)
def lively():
    """Effects on, without touching what the user chose; nothing may move after a test."""
    moving = clock()
    was, moving._calm = moving._calm, False
    yield moving
    moving._steps.clear()
    moving._wind()
    moving._calm = was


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
        for role, value in zip((rows.WORD, rows.REASON, rows.DONE, rows.TOTAL), more):
            item.setData(0, role, value)
        item.setData(0, rows.STATE, state)
        items.append(item)
    return items


def test_every_picture_lies_inside_its_sheet():
    for name, (file, x, y, width, height) in pictures._names().items():
        sheet = pictures._file(file)
        assert not sheet.isNull() and sheet.rect().contains(x, y) and sheet.rect().contains(x + width - 1, y + height - 1), name


def test_scene_shows_waiting_scrolls_finished_books_and_an_open_chest():
    desk = pictures.Desk(363, 50)
    assert ("desk_asleep", pictures.places(363)["desk"], 7) in desk.layers()
    desk.files, desk.waiting, desk.converted, desk.failed = 7, 2, 3, 1
    names = [name for name, _, _ in desk.layers()]
    assert (names.count("scroll"), names.count("book"), names.count("torn")) == (2, 3, 1) and "desk_ready" in names
    desk.converted = 0
    desk.saved(3)
    pictures_shown = 0
    while desk.moving and pictures_shown < 40:
        desk.tick()
        pictures_shown += 1
    assert pictures_shown == 14 and "chest3" in [name for name, _, _ in desk.layers()]


def test_scene_repaints_only_what_changed():
    desk = pictures.Desk(363, 50)
    desk.files, desk.busy = 3, True
    desk.refresh()
    areas = [desk.tick() for _ in range(16)]
    assert sum(not area.isEmpty() for area in areas) == 8  # the scribe moves in every second picture
    assert max(area.width() * area.height() for area in areas) < 600


def test_calm_shows_the_end_at_once(lively):
    desk = pictures.Desk(363, 50, calm=True)
    desk.files = desk.converted = 2
    desk.added()
    desk.finished(True)
    desk.saved(2)
    assert not desk.moving and desk.lid == 3
    strip = shown(Strip(), 1248, 116)
    lively._calm = True
    strip.count(3, 0, 0, 0, 0, 3)
    strip.say("Quest complete", "3 files saved to Notes.", ribbon=True)
    assert strip._ribbon == 4 and not lively.running
    strip.close()


def test_clock_runs_only_while_something_moves_and_is_in_sight(lively):
    strip = shown(Strip(), 1248, 116)
    strip.count(3, 3, 0, 0, 0, 0)
    assert not lively.running
    strip.set_busy(True)
    assert lively.running
    strip.hide()
    QTest.qWait(20)
    assert not lively.running
    strip.show()
    QTest.qWait(20)
    assert lively.running
    strip.set_busy(False)
    lively._tick()
    assert not lively.running
    strip.close()


def test_choice_of_calm_is_remembered_and_starts_with_windows(monkeypatch):
    kept = {}

    class Settings:
        def value(self, key):
            return kept.get(key)

        def setValue(self, key, value):
            kept[key] = value

    monkeypatch.setattr(motion, "QSettings", Settings)
    monkeypatch.setattr(motion, "windows_animates", lambda: False)
    first = motion.Clock()
    assert first.calm
    first.set_calm(False)
    assert not motion.Clock().calm
    kept["window/calm"] = "true"  # as the registry gives it back
    assert motion.Clock().calm


def test_strip_leads_to_failed_files_and_places_to_check():
    strip = shown(Strip(), 1248, 116)
    heard = []
    strip.failed_clicked.connect(lambda: heard.append("failed"))
    strip.check_clicked.connect(lambda: heard.append("check"))
    strip.count(4, 0, 2, 0, 0, 2)
    assert not strip._failed.isVisible() and not strip._check.isVisible()
    strip.count(4, 0, 2, 1, 1, 1)
    assert (strip._failed.text(), strip._check.text()) == ("1 failed", "1 to check")
    QTest.mouseClick(strip._failed, Qt.MouseButton.LeftButton)
    strip._check.setFocus()
    QTest.keyClick(strip._check, Qt.Key.Key_Space)
    assert heard == ["failed", "check"]
    strip.say("3 converted, 1 failed", "Plan.pdf could not be read.", bad=True)
    assert strip.accessibleName() == "3 converted, 1 failed. Plan.pdf could not be read."
    strip.close()


def test_a_sentence_too_long_for_the_strip_ends_visibly_and_is_whole_in_the_hint():
    strip = shown(Strip(), 1248, 116)
    strip.say("3 files to convert", "Added 3 files from Reports. Left out 3: 1 of other types, 1 temporary Office file, 1 hidden folder.")
    lines = strip._shown.split("\n")
    assert len(lines) == 2 and max(map(len, lines)) <= 47 and lines[1].endswith(" …")
    assert "1 hidden folder." in strip.toolTip()
    strip.say("3 files to convert", "Added 3 files.")
    assert strip._shown == "Added 3 files." and not strip.toolTip()
    strip.close()


def test_thousands_of_files_stay_inside_a_small_strip():
    strip = Strip()
    strip.set_compact(True)
    shown(strip, 984, 96)
    strip.say("10,000 converted, 135 failed", "Text")
    strip.count(10000, 0, 0, 0, 0, 10000)
    image = strip.grab().toImage()
    light = {pictures.STRONG.lower(), pictures.GOLD.lower()}
    words, scene = strip._words(), strip._scene()
    beside = [x for x in range(words.right() - 3, scene.x()) for y in range(12, 50) if image.pixelColor(x, y).name() in light]
    assert not beside
    x, y = strip._stations()[2]
    assert x + 6 * 10 > scene.right() - 16  # the case is real: six small letters end at the edge, large ones would not fit
    strip.close()


def test_rows_show_state_reason_and_progress():
    tree = shown(rows.FileList(), 656, 464)
    items = fill(tree, ("a.pdf", "waiting"), ("b.docx", "failed", "", "Windows blocks this file."), ("c.png", "writing", "", "", 3, 4))
    heights = [tree.visualItemRect(item).height() for item in items]
    assert heights == [40, 70, 40]
    seal, word = tree._columns(tree.visualItemRect(items[2]))
    assert pictures.GOLD.lower() in colours(tree.viewport(), tree.visualItemRect(items[2]).adjusted(word, 0, 0, 0))
    items[1].setData(0, rows.REASON, "")
    items[1].setData(0, rows.STATE, "converted")
    QApplication.processEvents()
    assert tree.visualItemRect(items[1]).height() == 40
    tree.close()


def test_word_of_a_row_leads_to_its_file():
    tree = shown(rows.FileList(), 656, 464)
    items = fill(tree, ("a.pdf", "check", "2 to check"), ("b.pdf", "converted"))
    heard = []
    tree.word_clicked.connect(heard.append)
    for item in items:
        rect = tree.visualItemRect(item)
        QTest.mouseClick(tree.viewport(), Qt.MouseButton.LeftButton, pos=QPoint(tree._columns(rect)[1] + 5, rect.y() + 20))
    assert heard == [items[0]]
    tree.close()


def test_rows_stop_moving_when_they_are_done_or_gone(lively):
    tree = shown(rows.FileList(), 656, 464)
    first, second = fill(tree, ("a.pdf", "writing"), ("b.pdf", "writing"))
    tree.mark_new([first])
    assert lively.running
    first.setData(0, rows.STATE, "converted")
    tree.stamp(first)
    assert tree._seal(id(first), "converted") == "row_converted_1"
    tree.clear()
    del first, second
    lively._tick()
    assert not lively.running
    tree.close()


def test_calm_during_a_batch_shows_final_rows_and_ends_calm_again(lively):
    tree = shown(rows.FileList(), 656, 464)
    done, item = fill(tree, ("a.pdf", "converted"), ("b.pdf", "writing"))
    tree.stamp(done)
    tree.mark_new([done])
    lively.set_calm(True)
    assert not lively.running and not tree._stamps and not tree._new
    lively.set_calm(False)
    assert lively.running  # the quill writes on
    item.setData(0, rows.STATE, "converted")
    lively._tick()
    assert not lively.running
    tree.close()


def test_clock_stops_when_the_row_at_work_is_taken_away(lively):
    tree = shown(rows.FileList(), 656, 464)
    item, = fill(tree, ("a.pdf", "writing"))
    tree.takeTopLevelItem(0)
    lively._tick()
    assert not lively.running and not tree._writing
    tree.close()


def test_key_that_is_off_says_why():
    window = shown(QWidget(), 300, 200)
    key = Key("Remove", "trash", "small", window)
    key.setToolTip("Remove the selected files from the list")
    key.set_off("Select a file in the list first.")
    key.show()
    assert not key.isEnabled() and key.toolTip() == "Select a file in the list first."
    key.set_off("")
    assert key.isEnabled() and key.toolTip() == "Remove the selected files from the list"
    window.close()


def test_gold_key_ignores_the_second_click_of_a_double_click():
    key = shown(Key("Convert 2 files", "pen", "gold"), 324, 52)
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
    tabs = Tabs()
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


def test_frames_meter_and_torch_paint_in_the_colours_of_the_design(lively):
    meter = Meter()
    meter.set(1, 2, "1 of 2 done")
    assert {pictures.GOLD.lower(), pictures.WELL} <= colours(shown(meter, 324, 52)) and meter.accessibleName() == "1 of 2 done, 50 percent"
    assert "#211f1c" in colours(shown(Panel(), 100, 80)) and pictures.WELL in colours(shown(Well(), 100, 80))
    torch = shown(Torch(), 52, 52)
    burning = torch.grab().toImage()
    torch._show(True)
    assert torch.grab().toImage() != burning


def test_focus_ring_follows_the_keyboard_and_survives_another_window():
    key = shown(Key("Copy", "copy"), 98, 44)
    for reason, visible in ((Qt.FocusReason.MouseFocusReason, False), (Qt.FocusReason.ActiveWindowFocusReason, False),
                            (Qt.FocusReason.TabFocusReason, True), (Qt.FocusReason.ActiveWindowFocusReason, True)):
        QApplication.sendEvent(key, QFocusEvent(QFocusEvent.Type.FocusIn, reason))
        assert key._ring is visible
    QApplication.sendEvent(key, QFocusEvent(QFocusEvent.Type.FocusIn, Qt.FocusReason.OtherFocusReason))
    assert key._ring  # the window moved the focus after a key was pressed
    QTest.mouseClick(key, Qt.MouseButton.LeftButton)
    QApplication.sendEvent(key, QFocusEvent(QFocusEvent.Type.FocusIn, Qt.FocusReason.OtherFocusReason))
    assert not key._ring
    key.close()


def test_long_word_of_a_saved_row_fits_the_small_window():
    tree = rows.FileList()
    assert tree._fitted("Saved, 2 to check") == "Saved, 2 to check"
    tree.set_compact(True)
    assert tree._fitted("Saved, 12 to check") == "Saved, check 12" and tree._fitted("2 to check") == "2 to check"


def test_bar_gives_way_to_a_long_text():
    meter = Meter()
    meter.set(1200, 2000, "1,200 of 2,000 saved")
    shown(meter, 292, 52)
    gold = [x for x in range(meter.width()) if meter.grab().toImage().pixelColor(x, 26).name() == pictures.GOLD.lower()]
    assert gold and min(gold) > 4 + 12 + 200
    meter.close()


@pytest.mark.parametrize("compact", [False, True])
@pytest.mark.parametrize("done, total", [(148, 160), (1480, 1600)])
def test_page_numbers_of_a_long_file_are_not_cut(monkeypatch, compact, done, total):
    listed = rows.FileList()
    listed.set_compact(compact)
    item = QTreeWidgetItem(["a.pdf"])
    listed.addTopLevelItem(item)
    for role, value in ((rows.DONE, done), (rows.TOTAL, total), (rows.STATE, "writing")):
        item.setData(0, role, value)
    written, write = {}, pictures.write
    monkeypatch.setattr(pictures, "write", lambda painter, x, y, words, *rest: written.update({words: x}) or write(painter, x, y, words, *rest))
    shown(listed, 500, 100).grab()
    words = f"{done} of {total}"
    assert written[words] + len(words) * 10 <= listed.viewport().width()
    listed.close()


def test_rows_below_a_new_reason_move_down():
    tree = shown(rows.FileList(), 656, 464)
    items = fill(tree, *((f"{n}.pdf", "waiting") for n in range(5)))
    tree.grab()
    items[1].setData(0, rows.REASON, "Could not be read.")
    QTest.qWait(20)
    assert tree.visualItemRect(items[2]).y() == 110
    on_screen = tree.screen().grabWindow(tree.winId()).toImage()
    assert on_screen == tree.grab().toImage().convertToFormat(on_screen.format())
    tree.close()


def test_saved_rows_follow_one_another(lively):
    tree = shown(rows.FileList(), 656, 464)
    items = fill(tree, ("a.pdf", "saved"), ("b.pdf", "saved", "Saved, 2 to check"), ("c.pdf", "saved"))
    lively._timer.stop()
    for item in items:
        tree.stamp(item)
    assert [tree._stamps[id(item)] for item in items] == [0, -1, -2]
    seen = [tree.grab().toImage()]
    for _ in range(6):
        tree._step()
        seen.append(tree.grab().toImage())
    assert not tree._stamps and all(one != other for one, other in zip(seen[:3], seen[1:4]))
    tree.close()


def test_password_is_handed_on_once_and_not_kept(styled):
    tree = shown(rows.FileList(), 656, 464)
    first, locked = fill(tree, ("a.pdf", "converted"), ("Contract.pdf", "failed"))
    heard = []
    tree.password_given.connect(lambda item, typed: heard.append((item.text(0), typed)))
    tree.lock(locked)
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
    tree.set_locks_off("Not while files convert.")
    assert not line.field.isEnabled() and line.key.toolTip() == line.field.toolTip() == "Not while files convert."
    tree.unlock(locked)
    QTest.qWait(20)
    assert tree.itemWidget(locked, 0) is None and tree.visualItemRect(locked).height() == 40
    tree.close()


BATCH_IN_PIECES = """
from PIL import Image, ImageChops
from PySide6.QtGui import QImage
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QWidget
from document_converter.gui.motion import clock
from document_converter.gui.strip import Strip
from document_converter.gui.theme import load_theme_fonts

app = QApplication([])
load_theme_fonts()
clock()._calm = False
window = QWidget()
window.setStyleSheet("background: #171614")
window.resize(1600, 200)  # the offscreen screen hands out as many pixels as this, so the strip has to be smaller
strip = Strip(window)
strip.set_compact(True)
strip.setGeometry(8, 8, 984, 96)
window.show()
QTest.qWaitForWindowExposed(window)
clock()._timer.setInterval(10 ** 6)
strip.count(3, 3, 0, 0, 0, 0)
strip.added()
steps = {4: lambda: strip.set_busy(True), 5: strip.started, 9: lambda: (strip.count(3, 0, 3, 0, 0, 0), strip.finished(True)),
         15: lambda: (strip.count(3, 0, 0, 0, 0, 3), strip.saved(3), strip.say("Quest complete", "Saved.", ribbon=True))}
for picture in range(30):
    steps.get(picture, lambda: None)()
    clock()._tick()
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
