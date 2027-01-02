"""The engine when the computer, the disk or the user gets in the way."""
import ctypes
import os
from pathlib import Path
import subprocess
import sys
import threading
import time

import pytest

from document_converter.services import machine, process_converter
from document_converter.services.picture_export import export_with_pictures
from document_converter.services.batch_converter import BatchConverter
from document_converter.services.markdown_exporter import MarkdownExporter
from document_converter.services.process_converter import ConversionCancelled, ConversionProcessError, ProcessConverter

SRC = Path(__file__).resolve().parents[1] / "src"
windows_only = pytest.mark.skipif(os.name != "nt", reason="Windows only")


@pytest.fixture
def scratch(tmp_path):
    folder = tmp_path / "scratch"
    folder.mkdir()
    return folder


@pytest.fixture
def service(scratch):
    converter = ProcessConverter(scratch_root=scratch)
    yield converter
    converter.close()


def written(folder, name, content=b"text"):
    path = folder / name
    path.write_bytes(content)
    return path


def runs(converter, tmp_path, body):
    """Let the converter start this script in place of its worker."""
    script = written(tmp_path, "worker.py", body.encode())
    converter._worker_command = lambda request: [sys.executable, str(script), str(request)]


@windows_only
def test_killed_app_takes_its_workers_along_and_the_next_start_tidies_up(tmp_path, scratch):
    pid = tmp_path / "pid"
    script = written(tmp_path, "worker.py", f"import os, pathlib, time\npathlib.Path({str(pid)!r}).write_text(str(os.getpid()))\n"
                                            "time.sleep(30)\n".encode())
    app = subprocess.Popen([sys.executable, "-c", f"""
import pathlib, sys
sys.path.insert(0, {str(SRC)!r})
from document_converter.services.process_converter import ProcessConverter
converter = ProcessConverter(scratch_root={str(scratch)!r})
converter._worker_command = lambda request: [sys.executable, {str(script)!r}]
converter.convert(pathlib.Path({str(written(tmp_path, "a.txt"))!r}))
"""])
    deadline = time.monotonic() + 60
    while not (pid.exists() and pid.read_text()) and time.monotonic() < deadline:
        time.sleep(0.02)
    app.kill()
    app.wait()
    while machine.is_running(int(pid.read_text())) and time.monotonic() < deadline:
        time.sleep(0.02)
    assert not machine.is_running(int(pid.read_text()))
    left, = scratch.iterdir()
    ours = scratch / f"hybrid-worker-{os.getpid()}-{'0' * 12}"
    ours.mkdir()
    while machine.is_running(int(left.name.split("-")[2])) and time.monotonic() < deadline:
        time.sleep(0.02)
    ProcessConverter(scratch_root=scratch)._delete_abandoned_folders()
    assert list(scratch.iterdir()) == [ours]


def test_hours_of_sleep_do_not_count_as_a_hung_parser(tmp_path, service, monkeypatch):
    shift = [0.0]
    monkeypatch.setattr(process_converter, "monotonic", lambda: time.monotonic() + shift[0])
    threading.Timer(0.1, shift.__setitem__, (0, 3600.0)).start()
    assert service.convert(written(tmp_path, "a.txt")).markdown == "text"


@windows_only
def test_result_survives_a_scanner_that_holds_the_temporary_file(tmp_path, scratch, service):
    held, done = [], threading.Event()

    def hold():
        while not done.wait(0.001) and not held:  # the pause leaves a lone processor core to the worker
            for path in scratch.glob("*/document.md"):
                try:
                    held.append(open(path, "rb"))
                except OSError:
                    pass

    scanner = threading.Thread(target=hold)
    scanner.start()
    try:
        assert service.convert(written(tmp_path, "a.txt")).markdown == "text"
    finally:
        done.set()
        scanner.join()
        for file in held:
            file.close()


def test_cancel_leaves_no_folder_although_the_worker_dies_a_moment_later(tmp_path, scratch, service):
    runs(service, tmp_path, """
import pathlib, sys, time
folder = pathlib.Path(sys.argv[1]).parent
files = [open(folder / f"{number}.tmp", "wb") for number in range(300)]
(folder / "progress.txt").write_text("1 2 1 .")
time.sleep(30)
""")
    cancelled = threading.Event()
    with pytest.raises(ConversionCancelled):
        service.convert(written(tmp_path, "a.txt"), cancelled=cancelled, on_progress=lambda *page: cancelled.set())
    assert list(scratch.iterdir()) == []


def test_failed_callback_leaves_no_worker_behind(tmp_path):
    batch = BatchConverter(workers=3)

    def broken(outcome):
        raise RuntimeError("window is gone")

    with pytest.raises(RuntimeError, match="window is gone"):
        batch.convert([written(tmp_path, f"{number}.txt") for number in range(6)], on_outcome=broken)
    assert batch._process_converter._idle_workers == []


def test_waiting_worker_is_given_up_when_memory_gets_short(tmp_path, monkeypatch):
    batch = BatchConverter(workers=2)
    batch._process_converter.prepare(".txt")
    ready, = batch._process_converter._idle_workers
    monkeypatch.setattr(machine, "installed_and_free_memory", lambda: (2048 * machine.MEBIBYTE, 100 * machine.MEBIBYTE))
    batch._running_count = 1  # another file converts
    thread = threading.Thread(target=batch.convert, args=([written(tmp_path, "a.txt")],))
    thread.start()
    try:
        ready.wait(10)
        assert thread.is_alive()
    finally:
        batch.cancel()
        thread.join()


def test_crash_of_a_native_library_is_explained(tmp_path, service):
    runs(service, tmp_path, "import faulthandler\nfaulthandler._read_null()\n")
    with pytest.raises(ConversionProcessError, match="stopped unexpectedly"):
        service.convert(written(tmp_path, "a.txt"))


def test_unreadable_source_says_what_to_do_and_keeps_the_worker(tmp_path, service):
    service.convert(written(tmp_path, "a.txt"))
    worker, = service._idle_workers
    with pytest.raises(ConversionProcessError, match="not there any more"):
        service.convert(tmp_path / "gone.txt")
    if os.name == "nt":
        create = ctypes.WinDLL("kernel32").CreateFileW
        create.restype = ctypes.c_void_p
        handle = create(str(tmp_path / "a.txt"), 0x80000000, 0, None, 3, 0, None)  # shared with nobody
        try:
            with pytest.raises(ConversionProcessError, match="Close it in the program"):
                service.convert(tmp_path / "a.txt")
        finally:
            ctypes.WinDLL("kernel32").CloseHandle(ctypes.c_void_p(handle))
    assert service._idle_workers == [worker] and worker.poll() is None


def test_source_that_changes_meanwhile_is_reported(tmp_path, service):
    source = written(tmp_path, "a.txt")
    runs(service, tmp_path, f"""
import pathlib, sys
sys.path.insert(0, {str(SRC)!r})
from document_converter.core.router import ConverterRouter
convert = ConverterRouter.convert
def slow(self, path):
    result = convert(self, path)
    path.write_text("newer text")
    return result
ConverterRouter.convert = slow
from document_converter.services.conversion_worker import run_worker
run_worker(sys.argv[1])
""")
    result = service.convert(source)
    assert result.markdown == "text" and "changed while it was converted" in result.warnings[0]


def test_missing_temporary_folder_is_made_again(tmp_path):
    service = ProcessConverter(scratch_root=tmp_path / "deleted" / "by a cleaner")
    assert service.convert(written(tmp_path, "a.txt")).markdown == "text"
    service.close()


@windows_only
@pytest.mark.parametrize("export", [MarkdownExporter().export, export_with_pictures])
def test_saving_where_the_user_may_not_write_fails_at_once(tmp_path, export):
    closed = tmp_path / "closed"
    closed.mkdir()
    everyone = "*S-1-1-0"
    subprocess.run(["icacls", str(closed), "/deny", f"{everyone}:(WD,AD)"], check=True, capture_output=True)
    failures = []

    def save():
        try:
            export("text", closed / "a.md")
        except PermissionError as exc:
            failures.append(str(exc))

    thread = threading.Thread(target=save, daemon=True)
    try:
        thread.start()
        thread.join(10)
        assert not thread.is_alive() and "choose a folder of your own" in failures[0]
    finally:
        subprocess.run(["icacls", str(closed), "/remove:d", everyone], check=True, capture_output=True)


def test_saving_needs_no_hard_links_and_reports_a_full_disk(tmp_path, monkeypatch):
    if os.name == "nt":  # USB sticks (FAT, exFAT) and many network folders have none
        monkeypatch.delattr(os, "link")
        MarkdownExporter().export("text", tmp_path / "a.md")
        assert (tmp_path / "a.md").read_text() == "text"

    def full(descriptor):
        raise OSError(28, "No space left on device")

    monkeypatch.setattr(os, "fsync", full)
    with pytest.raises(OSError, match="disk is full"):
        MarkdownExporter().export("text", tmp_path / "b.md")
    assert not (tmp_path / "b.md").exists() and not list(tmp_path.glob(".markdown*"))


@windows_only
def test_paths_beyond_260_characters_work_without_the_windows_setting(tmp_path):
    # The process flag that LongPathsEnabled sets is taken away, as on a computer with default settings.
    old_computer = """
import ctypes
library = ctypes.WinDLL("ntdll")
library.RtlGetCurrentPeb.restype = ctypes.c_void_p
ctypes.c_ubyte.from_address(library.RtlGetCurrentPeb() + 3).value &= 0x7F
"""
    worker = written(tmp_path, "worker.py", f"""{old_computer}
import sys
sys.path.insert(0, {str(SRC)!r})
from document_converter.services.conversion_worker import run_worker
run_worker(sys.argv[1])
""".encode())
    folder = tmp_path / ("a" * 100) / ("b" * 100)
    os.makedirs("\\\\?\\" + str(folder))
    source = folder / ("c" * 60 + ".txt")
    with open("\\\\?\\" + str(source), "w") as file:
        file.write("deep")
    done = subprocess.run([sys.executable, "-c", f"""{old_computer}
import pathlib, sys
sys.path.insert(0, {str(SRC)!r})
from document_converter.services.markdown_exporter import MarkdownExporter
from document_converter.services.process_converter import ProcessConverter
converter = ProcessConverter()
converter._worker_command = lambda request: [sys.executable, {str(worker)!r}, str(request)]
source = pathlib.Path({str(source)!r})
assert not source.exists()
result = converter.convert(source)
converter.close()
assert result.source_path == source
MarkdownExporter().export(result.markdown, source.with_suffix(".md"))
"""], capture_output=True, text=True)
    assert done.returncode == 0, done.stderr
    with open("\\\\?\\" + str(source.with_suffix(".md"))) as file:
        assert file.read() == "deep"


@pytest.mark.parametrize("ready", [False, True])
def test_a_password_is_in_no_file_and_no_command_line(tmp_path, monkeypatch, ready):
    source = tmp_path / "a.txt"
    source.write_text("text")
    converter, commands, files = ProcessConverter(scratch_root=tmp_path / "scratch"), [], []
    command, wait = converter._worker_command, converter._wait_for_answer
    monkeypatch.setattr(converter, "_worker_command", lambda request: commands.append(command(request)) or commands[-1])

    def watched(worker, folder, *more):
        files.extend(path.read_bytes() for path in folder.iterdir())
        return wait(worker, folder, *more)

    monkeypatch.setattr(converter, "_wait_for_answer", watched)
    try:
        if ready:
            converter.prepare(".txt")
        assert converter.convert(source, password="s3cret").markdown.strip() == "text"
        assert converter.convert(source).markdown.strip() == "text"
    finally:
        converter.close()
    assert files and "s3cret" not in repr((commands, files))
