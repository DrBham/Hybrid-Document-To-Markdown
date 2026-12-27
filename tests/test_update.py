"""The key Update: which release it takes, what it refuses, and how it replaces the app."""
import hashlib
import os
import subprocess
import sys
import time
import zipfile
from pathlib import Path

import pytest
from PySide6.QtWidgets import QApplication

from document_converter.gui import updater
from document_converter.services import update

VERSIONS = ["0.1.0-beta", "0.1.0-beta.2", "0.1.0-beta.10", "0.1.0-rc.1", "0.1.0", "0.1.1", "0.2.0-beta.1", "1.0.0"]


def entry(version, data=b"", **changed):
    name = f"HybridDocToMarkdown-{version}-windows-x64.zip"
    asset = {"name": name, "size": len(data), "digest": "sha256:" + hashlib.sha256(data).hexdigest(),
             "browser_download_url": f"https://github.com/{update.REPOSITORY}/releases/download/v{version}/{name}"} | changed
    return {"tag_name": "v" + version, "draft": False, "body": "## New\n\n- Reads **more** `files`\n", "assets": [asset]}


def test_versions_stand_in_the_order_of_semver():
    assert sorted(reversed(VERSIONS), key=update.order) == VERSIONS
    assert update.order("latest") is None


def test_newest_release_wins_and_a_final_version_gets_no_beta():
    releases = [entry("0.1.0-beta.7"), entry("0.1.0-beta.10"), entry("0.1.0-beta.9")]
    assert update.newest(releases, "0.1.0-beta.7").version == "0.1.0-beta.10"
    assert update.newest(releases, "0.1.0-beta.10") is None
    assert update.newest([entry("0.2.0-beta.1")], "0.1.0") is None


@pytest.mark.parametrize("changed", [
    {"digest": None}, {"digest": "md5:1"}, {"name": "other.zip"},
    {"browser_download_url": "https://github.com.evil.example/a.zip"},
    {"browser_download_url": "http://github.com/a.zip"},
])
def test_zip_from_elsewhere_or_without_a_checksum_is_not_offered(changed):
    assert update.newest([entry("9.0.0", **changed)], "0.1.0") is None


def test_changes_are_short_plain_points():
    notes = "**Hello**\r\n\r\n- See the [changelog](https://a.b/c) `x`\r\n" + "- word " * 1 + "word " * 40 + "\n" + "- more\n" * 5
    points = update.changes(notes)
    assert points[0] == "See the changelog x" and points[1].endswith("word ...") and len(points[1]) <= 89
    assert len(points) == 4 and points[-1] == "and 4 more"


def folder(path, **files):
    for name, text in files.items():
        file = path / name.replace("__", "/").replace("_exe", ".exe")
        file.parent.mkdir(parents=True, exist_ok=True)
        file.write_text(text)
    return path


def read(path):
    return {file.relative_to(path).as_posix(): file.read_text() for file in path.rglob("*") if file.is_file()}


def test_new_app_takes_the_place_and_files_of_the_user_stay(tmp_path):
    old = folder(tmp_path / "old é", App_exe="1", lib__gone="1", lib__both="1", notes="mine")
    new = folder(tmp_path / "new", App_exe="2", lib__both="2", lib__added="2")
    assert update.replace(new, old)
    assert read(old) == {"App.exe": "2", "lib/both": "2", "lib/added": "2", "notes": "mine"}


@pytest.mark.skipif(os.name != "nt", reason="Windows locks open files")
def test_file_in_use_brings_the_old_app_back(tmp_path):
    old = folder(tmp_path / "old", App_exe="1", lib__both="1", notes="mine")
    new = folder(tmp_path / "new", App_exe="2", lib__both="2")
    before = read(old)
    with (old / "lib/both").open():
        assert not update.replace(new, old, patience=0.5)
    assert read(old) == before


def test_new_app_waits_for_the_old_one_before_it_replaces_it(tmp_path, monkeypatch):
    old = folder(tmp_path / "old", App_exe="1")
    new = folder(tmp_path / "new", App_exe="2")
    started = []
    monkeypatch.setattr(update, "start", lambda *arguments: started.append(arguments))
    monkeypatch.setattr(sys, "executable", str(new / "App.exe"))
    running = subprocess.Popen([sys._base_executable, "-c", "import time; time.sleep(1)"])
    assert update.finish(str(old), str(running.pid)) == 0
    assert running.wait(5) == 0 and read(old) == {"App.exe": "2"}
    assert started == [(old / update.EXE, "--updated", str(tmp_path))]


def test_read_only_files_and_a_reader_of_the_old_app_do_not_stop_an_update(tmp_path):
    old = folder(tmp_path / "old", App_exe="1", _internal__both="1")
    new = folder(tmp_path / "new", App_exe="2", _internal__both="2")
    for file in (old / "App.exe", old / "_internal/both"):
        file.chmod(0o444)
    assert update.replace(new, old)
    assert read(old) == {"App.exe": "2", "_internal/both": "2"}


@pytest.mark.skipif(os.name != "nt", reason="Windows locks open files")
def test_what_another_window_holds_stops_the_update_before_the_program_changes(tmp_path, monkeypatch):
    old = folder(tmp_path / "old", HybridDocToMarkdown_exe="1", _internal__lib="1", licenses__a="1")
    new = folder(tmp_path / "new", HybridDocToMarkdown_exe="2", _internal__lib="2", licenses__a="2")
    renamed, rename = [], update._rename
    monkeypatch.setattr(update, "_rename", lambda source, *rest: (renamed.append(source.name), rename(source, *rest)))
    assert update.replace(new, old)
    assert renamed[0] == "_internal" and renamed[-1] == update.EXE + ".update"


def test_files_that_the_user_put_into_the_folders_of_the_app_stay(tmp_path):
    old = folder(tmp_path / "old", _internal__lib="1", _internal__gone="1", _internal__mine="mine", licenses__sub__mine="mine")
    (old / "_internal/files.txt").write_text("_internal/lib\n_internal/gone\n_internal/files.txt")
    new = folder(tmp_path / "new", _internal__lib="2", licenses__a="2")
    assert update.replace(new, old)
    assert read(old) == {"_internal/lib": "2", "_internal/mine": "mine", "licenses/a": "2", "licenses/sub/mine": "mine"}


def test_a_renamed_program_keeps_its_name(tmp_path):
    old = folder(tmp_path / "old", Converter_exe="1")
    new = folder(tmp_path / "new", HybridDocToMarkdown_exe="2")
    assert update.replace(new, old, exe="Converter.exe")
    assert read(old) == {"Converter.exe": "2"}


@pytest.mark.skipif(os.name != "nt", reason="a mutex of Windows")
def test_a_second_installer_for_the_same_folder_leaves_it_alone(tmp_path, monkeypatch):
    started = []
    monkeypatch.setattr(update, "start", lambda *arguments: started.append(arguments))
    code = "import sys; from document_converter.services.machine import only_one; print(only_one(sys.argv[1]), flush=True); input()"
    name = f"HybridDocToMarkdown update {os.path.normcase(tmp_path)}"
    with subprocess.Popen([sys.executable, "-c", code, name], stdin=subprocess.PIPE, stdout=subprocess.PIPE, text=True,
                          env={**os.environ, "PYTHONPATH": str(Path(update.__file__).parents[2])}) as first:
        assert first.stdout.readline().strip() == "True"
        assert update.finish(str(tmp_path), "0") == 0 and not started
        first.communicate("\n")


def test_only_the_folder_of_this_update_and_old_ones_are_removed(tmp_path, monkeypatch):
    monkeypatch.setattr(update.tempfile, "gettempdir", lambda: str(tmp_path))
    own, other, left = (folder(tmp_path / f"hybrid-update-{name}", zip="1") for name in ("own", "other", "left"))
    os.utime(left, (0, 0))
    update.clean(str(own))
    assert [path.name for path in tmp_path.iterdir()] == [other.name]


@pytest.fixture
def key(tmp_path, monkeypatch):
    """The updater of a packaged app, with GitHub played by ``answers``."""
    app = QApplication.instance() or QApplication([])
    home, temp = folder(tmp_path / "app", x="1"), tmp_path / "temp"
    temp.mkdir()
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    monkeypatch.setattr(sys, "executable", str(home / update.EXE))
    monkeypatch.setattr(update.tempfile, "tempdir", str(temp))
    monkeypatch.setattr(updater, "__version__", "0.1.0-beta.7")
    answers, asked, started = [], [], []
    monkeypatch.setattr(update, "start", lambda *arguments: started.append(arguments))
    it = updater.Updater(None, lambda *question: asked.append(question) or it.reply)
    it.reply, it.words, it.asked, it.started, it.temp, it.answers = 0, [], asked, started, temp, answers
    it.said.connect(lambda *said: it.words.append(said))
    real = it._run

    class Process:
        def readAllStandardOutput(self):
            return answers[0]

    def run(tool, arguments, then):
        if tool == "tar.exe":
            return real(tool, arguments, then)
        if "update.zip" in arguments:
            (it._folder / "update.zip").write_bytes(answers[1])
        then(bool(answers), Process())

    def wait():
        end = time.monotonic() + 20
        while it._process is not None and time.monotonic() < end:
            app.processEvents()
            time.sleep(0.01)

    it._run, it.real, it.wait = run, real, wait
    return it


def packed(tmp_path):
    with zipfile.ZipFile(tmp_path / "a.zip", "w") as archive:
        archive.writestr("HybridDocToMarkdown/" + update.EXE, "2")
    return (tmp_path / "a.zip").read_bytes()


def releases(*entries):
    return updater.json.dumps(entries).encode()


@pytest.mark.skipif(os.name != "nt", reason="tar.exe of Windows")
def test_one_click_downloads_checks_unpacks_and_hands_over(key, tmp_path):
    data, closed = packed(tmp_path), []
    key.answers += [releases(entry("0.1.0-beta.8", data)), data]
    key.ready.connect(lambda: closed.append(True))
    key.check()
    key.wait()
    (title, text, *_), = key.asked
    assert title == "Update to 0.1.0-beta.8?" and "What is new:\n- Reads more files" in text and "0 MB from GitHub" in text
    assert closed == [True] and not key.started
    key.window_closed()
    (exe, *arguments), = key.started
    assert exe.read_text() == "2" and arguments == ["--finish-update", str(tmp_path / "app"), str(os.getpid()), Path(sys.executable).name]
    update.clean(str(exe.parent.parent))
    assert not list(key.temp.iterdir())


def test_no_update_no_answer_and_not_now_change_nothing(key):
    key.answers.append(releases(entry("0.1.0-beta.7")))
    key.check()
    assert key.words[-1] == ("No update available", "You have the newest version, 0.1.0-beta.7.", False)
    for answer in (b"<html>", b'{"message": "rate limit"}', b"[1]"):
        key.answers[0] = answer
        key.check()
        assert key.words[-1][0] == "Update check failed" and key.words[-1][2]
    key.answers[0], key.reply = releases(entry("0.1.0-beta.8")), 1
    key.check()
    assert key.words[-1][0] == "Not updated" and not list(key.temp.iterdir())


def test_changed_download_is_deleted_and_never_started(key):
    key.answers += [releases(entry("0.1.0-beta.8", b"good")), b"evil"]
    key.check()
    assert key.words[-1][0] == "Update failed" and not list(key.temp.iterdir())
    key.window_closed()
    assert not key.started


@pytest.mark.skipif(os.name != "nt", reason="curl.exe of Windows")
def test_curl_of_windows_without_a_connection_ends_in_a_message(key, monkeypatch):
    monkeypatch.setattr(update, "RELEASES", "https://127.0.0.1:9/")
    key._run = key.real
    key.check()
    key.wait()
    assert key.words[-1][0] == "Update check failed"


def test_window_asks_github_only_after_the_click(key, monkeypatch):
    from document_converter.gui.main_window import MainWindow

    asked = []
    monkeypatch.setattr(updater.Updater, "check", lambda self: asked.append(True))
    window = MainWindow()
    window.show()
    QApplication.processEvents()
    assert not asked
    window.footer.update_key.click()
    assert asked == [True]
    window.close()


@pytest.mark.skipif(os.name != "nt", reason="tar.exe of Windows")
def test_a_new_app_that_windows_does_not_start_does_not_keep_the_window_open(key, tmp_path, monkeypatch):
    data = packed(tmp_path)
    key.answers += [releases(entry("0.1.0-beta.8", data)), data]
    key.check()
    key.wait()
    monkeypatch.setattr(update, "start", lambda *_arguments: (_ for _ in ()).throw(FileNotFoundError(2, "gone")))
    key.window_closed()
    key.window_closed()
    assert not list(key.temp.iterdir())


@pytest.mark.parametrize("answer", [b"[" * 100_000, b'[{"tag_name": "v9.9.9", "assets": [{"size": 1e999}]}]'])
def test_an_odd_answer_of_github_is_told_as_a_failure(key, answer):
    key.answers.append(answer)
    key.check()
    key.wait()
    assert key.words[-1][0] in {"Update check failed", "No update available"}
