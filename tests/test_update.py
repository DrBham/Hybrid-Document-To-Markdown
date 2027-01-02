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

from document_converter.gui import update_button
from document_converter.services import update

VERSIONS = ["0.1.0-beta", "0.1.0-beta.2", "0.1.0-beta.10", "0.1.0-rc.1", "0.1.0", "0.1.1", "0.2.0-beta.1", "1.0.0"]


def entry(version, data=b"", **changed):
    name = f"HybridDocToMarkdown-{version}-windows-x64.zip"
    asset = {"name": name, "size": len(data), "digest": "sha256:" + hashlib.sha256(data).hexdigest(),
             "browser_download_url": f"https://github.com/{update.REPOSITORY}/releases/download/v{version}/{name}"} | changed
    return {"tag_name": "v" + version, "draft": False, "body": "## New\n\n- Reads **more** `files`\n", "assets": [asset]}


def test_versions_stand_in_the_order_of_semver():
    assert sorted(reversed(VERSIONS), key=update.version_sort_key) == VERSIONS
    assert update.version_sort_key("latest") is None


def test_newest_release_wins_and_a_final_version_gets_no_beta():
    releases = [entry("0.1.0-beta.7"), entry("0.1.0-beta.10"), entry("0.1.0-beta.9")]
    assert update.find_newer_release(releases, "0.1.0-beta.7").version == "0.1.0-beta.10"
    assert update.find_newer_release(releases, "0.1.0-beta.10") is None
    assert update.find_newer_release([entry("0.2.0-beta.1")], "0.1.0") is None


@pytest.mark.parametrize("changed", [
    {"digest": None}, {"digest": "md5:1"}, {"name": "other.zip"},
    {"browser_download_url": "https://github.com.evil.example/a.zip"},
    {"browser_download_url": "http://github.com/a.zip"},
])
def test_zip_from_elsewhere_or_without_a_checksum_is_not_offered(changed):
    assert update.find_newer_release([entry("9.0.0", **changed)], "0.1.0") is None


def test_changes_are_short_plain_points():
    notes = "**Hello**\r\n\r\n- See the [changelog](https://a.b/c) `x`\r\n" + "- word " * 1 + "word " * 40 + "\n" + "- more\n" * 5
    points = update.release_highlights(notes)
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


def app(path, version):
    """A folder with the program and the parts of a version, and the list of its files."""
    parts = update.program_files_folder_name(f"0.1.0-beta.{version}")
    folder(path, HybridDocToMarkdown_exe=version, LICENSE=f"DrBham {version}")
    for name in ("lib", "sub/both", f"only{version}"):
        folder(path / parts / Path(name).parent, **{Path(name).name: version})
    folder(path / "licenses", Qt=version, **{f"L{version}": version})
    (path / parts / update.PROGRAM_FILE_LIST).write_text("\n".join([*read(path), f"{parts}/{update.PROGRAM_FILE_LIST}"]))
    return path


def test_new_app_takes_the_place_and_files_of_the_user_stay(tmp_path):
    old, new = app(tmp_path / "old é", "1"), app(tmp_path / "new", "2")
    folder(old, notes="mine", licenses__mine="mine")
    (old / "_0.1.0b1/sub/mine").write_text("mine")
    assert update.replace_app(new, old)
    assert {name: text for name, text in read(old).items() if text != "mine"} == read(new)
    assert (old / "_0.1.0b1/sub/mine").exists() and (old / "licenses/mine").exists() and (old / "notes").exists()
    assert not (old / "_0.1.0b1/lib").exists() and not (old / "licenses/L1").exists()


def test_the_first_version_without_a_list_leaves_only_files_of_the_user(tmp_path):
    old, new = app(tmp_path / "old", "2"), app(tmp_path / "new", "2")
    (old / "_0.1.0b2").rename(old / "_internal")
    (old / "_internal" / update.PROGRAM_FILE_LIST).unlink()
    folder(old / "_internal", ucrtbase="1", assets__branding__logo="1")
    (old / "_internal/assets/branding/logo").rename(old / "_internal" / update.LOGO_FILE)
    folder(new / "_0.1.0b2", assets__branding__logo="1")
    (new / "_0.1.0b2/assets/branding/logo").rename(new / "_0.1.0b2" / update.LOGO_FILE)
    with (new / "_0.1.0b2" / update.PROGRAM_FILE_LIST).open("a") as names:
        names.write(f"\n_0.1.0b2/{update.LOGO_FILE}")
    (old / "_internal/ucrtbase").rename(old / "_internal/ucrtbase.dll")
    (old / "LICENSE").write_text("licence of a project of the user")
    (old / "_internal/mine").write_text("mine")
    assert update.replace_app(new, old)
    assert read(old) == read(new) | {"LICENSE": "licence of a project of the user", "_internal/mine": "mine"}


@pytest.mark.parametrize("names", ["../letter", "_0.1.0b1/../../letter", "{tmp}/letter", "", "letters", "letters/mine", "notes", "_0.1.0b1/sub"])
def test_a_list_removes_only_single_files_of_the_app(tmp_path, names):
    old, new = app(tmp_path / "old", "1"), app(tmp_path / "new", "2")
    folder(tmp_path, letter="mine")
    folder(old, letters__mine="mine", notes="mine")
    (old / "_0.1.0b1" / update.PROGRAM_FILE_LIST).write_text(f"\n{names.format(tmp=tmp_path)}\n\n")
    assert update.replace_app(new, old)
    kept = read(tmp_path)
    assert kept["letter"] == kept["old/letters/mine"] == kept["old/notes"] == "mine" and kept["old/_0.1.0b1/sub/both"] == "1"


@pytest.mark.parametrize("name", ["_internal", "_internal docs", "_internal-1", "_old", "_0.1.0 copy"])
def test_folders_of_others_with_such_a_name_stay(tmp_path, name):
    old, new = app(tmp_path / "old", "1"), app(tmp_path / "new", "2")
    folder(old / name, lib="other", **{"files.txt" if name != "_internal" else "python": f"{name}/lib"})
    (old / name / "empty").mkdir()
    before = read(old / name)
    assert update.replace_app(new, old)
    assert read(old / name) == before and (old / name / "empty").is_dir()


@pytest.mark.skipif(os.name != "nt", reason="junctions of Windows")
def test_a_linked_folder_is_not_followed(tmp_path):
    old, new = app(tmp_path / "old", "1"), app(tmp_path / "new", "2")
    data = app(tmp_path / "data", "3") / "_0.1.0b3"
    (data / "empty").mkdir()
    import _winapi

    _winapi.CreateJunction(str(data), str(old / "_0.1.0b3"))
    _winapi.CreateJunction(str(data), str(old / "_0.1.0b1/link"))
    before = read(data)
    assert update.replace_app(new, old)
    assert read(data) == before and (data / "empty").is_dir() and (old / "_0.1.0b3").is_junction()


def test_a_damaged_list_does_not_stop_the_app_from_opening(tmp_path, monkeypatch):
    old, new = app(tmp_path / "old", "1"), app(tmp_path / "new", "2")
    (old / "_0.1.0b1" / update.PROGRAM_FILE_LIST).write_bytes(b"\xff\xfe\x00")
    started = []
    monkeypatch.setattr(update, "start_program", lambda *arguments: started.append(arguments[1]))
    monkeypatch.setattr(sys, "executable", str(new / update.PROGRAM_FILE_NAME))
    assert update.finish_update(str(old), "0") == 0 and started == ["--updated"]
    monkeypatch.setattr(update.machine, "claim_single_instance", lambda _name: True)
    monkeypatch.setattr(update, "replace_app", lambda *_a, **_k: 1 / 0)
    assert update.finish_update(str(old), "0") == 0 and started[1:] == ["--update-failed"]


@pytest.mark.parametrize("version", ["0.1.0-beta.9", "0.1.0-beta.10", "0.1.0-alpha.1", "1.0.0-rc.1", "1.0.0", "0.10.12"])
def test_the_folder_of_the_parts_makes_no_path_longer(version):
    name = update.program_files_folder_name(version)
    assert len(name) <= len("_internal") and update.PROGRAM_FILES_FOLDER_PATTERN.fullmatch(name)
    assert len({update.program_files_folder_name(other) for other in VERSIONS}) == len(VERSIONS)


def test_a_second_update_to_the_same_version_leaves_the_running_app_alone(tmp_path, monkeypatch):
    old, new = app(tmp_path / "old", "1"), app(tmp_path / "new", "2")
    assert update.replace_app(new, old)
    monkeypatch.setattr(update.shutil, "copytree", lambda *_a, **_k: pytest.fail("copied again"))
    assert update.replace_app(new, old) and read(old) == read(new)


class Broken(BaseException):
    """The computer stops here."""


def test_wherever_an_update_breaks_off_a_whole_app_is_there_and_the_next_one_works(tmp_path, monkeypatch):
    steps = {update.os: ("fsync", "replace", "rmdir", "unlink"), update.shutil: ("copyfile", "rmtree"), Path: ("replace", "unlink", "rmdir", "chmod")}
    seen = set()
    for stop in range(1000):
        old, new, count = app(tmp_path / str(stop) / "old", "1"), app(tmp_path / str(stop) / "new", "2"), [stop]

        def counted(real):
            def step(*arguments, **named):
                count[0] -= 1
                if count[0] < 0:
                    raise Broken
                return real(*arguments, **named)
            return step

        with monkeypatch.context() as patch:
            for owner, names in steps.items():
                for name in names:
                    patch.setattr(owner, name, counted(getattr(owner, name)))
            try:
                done = update.replace_app(new, old)
            except Broken:
                done = False
        version = (old / update.PROGRAM_FILE_NAME).read_text()
        whole = {name: text for name, text in read(app(tmp_path / str(stop) / "whole", version)).items() if name.startswith("_")}
        assert whole.items() <= read(old).items()
        seen.add(version)
        assert update.replace_app(new, old) and read(old) == read(new)
        if done:
            break
    assert done and seen == {"1", "2"} and stop > 10


@pytest.mark.skipif(os.name != "nt", reason="Windows locks open files")
def test_a_program_in_use_leaves_the_old_app_as_it_was(tmp_path):
    old, new = app(tmp_path / "old", "1"), app(tmp_path / "new", "2")
    before = read(old)
    with (old / update.PROGRAM_FILE_NAME).open():
        assert not update.replace_app(new, old, max_wait_seconds=0.5)
    assert read(old) == before


def test_new_app_waits_for_the_old_one_before_it_replaces_it(tmp_path, monkeypatch):
    old, new = app(tmp_path / "old", "1"), app(tmp_path / "new", "2")
    started = []
    monkeypatch.setattr(update, "start_program", lambda *arguments: started.append(arguments))
    monkeypatch.setattr(sys, "executable", str(new / update.PROGRAM_FILE_NAME))
    running = subprocess.Popen([sys._base_executable, "-c", "import time; time.sleep(1)"])
    assert update.finish_update(str(old), str(running.pid)) == 0
    assert running.wait(5) == 0 and read(old) == read(new)
    assert started == [(old / update.PROGRAM_FILE_NAME, "--updated", str(tmp_path))]


def test_read_only_files_do_not_stop_an_update(tmp_path):
    old, new = app(tmp_path / "old", "1"), app(tmp_path / "new", "2")
    for file in old.rglob("*"):
        file.chmod(0o444 if file.is_file() else 0o777)
    assert update.replace_app(new, old) and read(old) == read(new)


@pytest.mark.parametrize("told", [True, False], ids=["told", "of beta.8, which did not tell"])
def test_a_renamed_program_keeps_its_name(tmp_path, monkeypatch, told):
    old, new = app(tmp_path / "old", "1"), app(tmp_path / "new", "2")
    (old / update.PROGRAM_FILE_NAME).unlink()
    (old / "Converter.exe").write_bytes("InternalName HybridDocToMarkdown".encode("utf-16-le"))
    folder(old, Another_exe="mine", Zip_exe="mine")
    started = []
    monkeypatch.setattr(update, "start_program", lambda *arguments: started.append(arguments[0].name))
    monkeypatch.setattr(sys, "executable", str(new / update.PROGRAM_FILE_NAME))
    assert update.finish_update(str(old), "0", *["Converter.exe"] * told) == 0
    assert started == ["Converter.exe"] and (old / "Converter.exe").read_text() == "2" and not (old / update.PROGRAM_FILE_NAME).exists()
    assert (old / "Another.exe").read_text() == (old / "Zip.exe").read_text() == "mine"


@pytest.mark.skipif(os.name != "nt", reason="a mutex of Windows")
def test_a_second_installer_for_the_same_folder_leaves_it_alone(tmp_path, monkeypatch):
    started = []
    monkeypatch.setattr(update, "start_program", lambda *arguments: started.append(arguments))
    code = "import sys; from document_converter.services.machine import claim_single_instance; print(claim_single_instance(sys.argv[1]), flush=True); input()"
    name = f"HybridDocToMarkdown update {os.path.normcase(tmp_path)}"
    with subprocess.Popen([sys.executable, "-c", code, name], stdin=subprocess.PIPE, stdout=subprocess.PIPE, text=True,
                          env={**os.environ, "PYTHONPATH": str(Path(update.__file__).parents[2])}) as first:
        assert first.stdout.readline().strip() == "True"
        assert update.finish_update(str(tmp_path), "0") == 0 and not started
        first.communicate("\n")


def test_only_the_folder_of_this_update_and_old_ones_are_removed(tmp_path, monkeypatch):
    monkeypatch.setattr(update.tempfile, "gettempdir", lambda: str(tmp_path))
    own, other, left = (folder(tmp_path / f"hybrid-update-{name}", zip="1") for name in ("own", "other", "left"))
    os.utime(left, (0, 0))
    update.remove_update_folders(str(own))
    assert [path.name for path in tmp_path.iterdir()] == [other.name]


@pytest.fixture
def key(tmp_path, monkeypatch):
    """The updater of a packaged app, with GitHub played by ``answers``."""
    app = QApplication.instance() or QApplication([])
    home, temp = folder(tmp_path / "app", x="1"), tmp_path / "temp"
    temp.mkdir()
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    monkeypatch.setattr(sys, "executable", str(home / update.PROGRAM_FILE_NAME))
    monkeypatch.setattr(update.tempfile, "tempdir", str(temp))
    monkeypatch.setattr(update_button, "__version__", "0.1.0-beta.7")
    answers, asked, started = [], [], []
    monkeypatch.setattr(update, "start_program", lambda *arguments: started.append(arguments))
    it = update_button.UpdateController(None, lambda *question: asked.append(question) or it.reply)
    it.reply, it.words, it.asked, it.started, it.temp, it.answers = 0, [], asked, started, temp, answers
    it.message_changed.connect(lambda *said: it.words.append(said))
    real = it._run

    class Process:
        def readAllStandardOutput(self):
            return answers[0]

    def run(tool, arguments, then):
        if tool == "tar.exe":
            return real(tool, arguments, then)
        if "update.zip" in arguments:
            (it._update_folder / "update.zip").write_bytes(answers[1])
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
        archive.writestr("HybridDocToMarkdown/" + update.PROGRAM_FILE_NAME, "2")
    return (tmp_path / "a.zip").read_bytes()


def releases(*entries):
    return update_button.json.dumps(entries).encode()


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
    update.remove_update_folders(str(exe.parent.parent))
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
    monkeypatch.setattr(update, "RELEASES_URL", "https://127.0.0.1:9/")
    key._run = key.real
    key.check()
    key.wait()
    assert key.words[-1][0] == "Update check failed"


def test_window_asks_github_only_after_the_click(key, monkeypatch):
    from document_converter.gui.main_window import MainWindow

    asked = []
    monkeypatch.setattr(update_button.UpdateController, "check", lambda self: asked.append(True))
    window = MainWindow()
    window.show()
    QApplication.processEvents()
    assert not asked
    window.footer.update_button.click()
    assert asked == [True]
    window.close()


@pytest.mark.skipif(os.name != "nt", reason="tar.exe of Windows")
def test_a_new_app_that_windows_does_not_start_does_not_keep_the_window_open(key, tmp_path, monkeypatch):
    data = packed(tmp_path)
    key.answers += [releases(entry("0.1.0-beta.8", data)), data]
    key.check()
    key.wait()
    monkeypatch.setattr(update, "start_program", lambda *_arguments: (_ for _ in ()).throw(FileNotFoundError(2, "gone")))
    key.window_closed()
    key.window_closed()
    assert not list(key.temp.iterdir())


@pytest.mark.parametrize("answer", [b"[" * 100_000, b'[{"tag_name": "v9.9.9", "assets": [{"size": 1e999}]}]'])
def test_an_odd_answer_of_github_is_told_as_a_failure(key, answer):
    key.answers.append(answer)
    key.check()
    key.wait()
    assert key.words[-1][0] in {"Update check failed", "No update available"}
