"""Parser processes with cancellation, deadline and private scratch files."""
from contextlib import suppress
from dataclasses import asdict
import json
import math
import os
from pathlib import Path
import re
from secrets import token_hex
from shutil import disk_usage, rmtree
import subprocess
import sys
from tempfile import gettempdir
from threading import Event, Lock
from time import monotonic, sleep
from weakref import finalize

from . import machine
from .conversion_worker import DISK_FULL
from ..core.models import ConversionResult, StoredResult
from ..core.options import ConversionOptions

# Larger results stay on disk. As text they take up to four times as much memory: one emoji makes every character wide.
_MAX_MARKDOWN_BYTES_IN_MEMORY = 32 * 1024
_MAX_ANSWER_BYTES = 1024 * 1024
_NO_SPACE_LEFT = 28  # errno.ENOSPC


class ConversionCancelled(RuntimeError):
    """The user stopped the conversion."""


class ConversionTimedOut(TimeoutError):
    """The parser finished nothing for too long; the message is written for the user."""


class ConversionProcessError(RuntimeError):
    """A failed conversion; its message is written for the user."""


class _ReusedWorkerFailed(Exception):
    """A worker that had converted other files before failed: the file deserves another try in a fresh one."""


def _retry_while_locked(action):
    """Try again for a second: Windows and virus scanners hold a new file for a moment."""
    for _ in range(20):
        try:
            return action()
        except PermissionError:
            sleep(0.05)
    return action()


def _delete_folder(folder):
    """Delete a folder within a second; False when a virus scanner or a parser keeps a file in it open."""
    for _ in range(20):
        rmtree(folder, ignore_errors=True)
        if not folder.exists():
            return True
        sleep(0.05)
    return False


class ProcessConverter:
    """Run built-in converters without allowing a hung parser to hold the GUI.

    A worker process converts one file at a time and stays for the next one, because starting
    Python and its parsers takes longer than most files. It is replaced after any failure and
    when it has grown large. The deadline includes startup and starts again whenever the parser
    finishes another page: a long scan may take its time, a hung parser may not. A slow computer
    gets more time. On Windows the worker caps its own memory and runs below normal priority,
    so neither a hostile file nor a huge one can bring the computer down.
    """

    def __init__(self, options=None, *, timeout_seconds=120.0, scratch_root=None, memory_limit_bytes=None):
        if not math.isfinite(timeout_seconds) or timeout_seconds <= 0:
            raise ValueError("timeout_seconds must be finite and positive")
        if memory_limit_bytes is None:
            memory_limit_bytes = machine.worker_memory_limit()
        if memory_limit_bytes <= 0:
            raise ValueError("memory_limit_bytes must be positive")
        self.memory_limit_bytes = memory_limit_bytes
        self.options = options or ConversionOptions()
        self.timeout_seconds = timeout_seconds
        self.scratch_root = scratch_root
        self._idle_workers = []  # workers waiting for a file; append and pop are safe between threads
        self._idle_workers_lock = Lock()
        self._abandoned_folders_deleted = False

    def _worker_command(self, request):
        if getattr(sys, "frozen", False):
            # Packaged app: the executable itself runs the worker (see __main__.run).
            return [sys.executable, "--conversion-worker", str(request)]
        # -P: Python must not load modules from the current folder.
        return [sys.executable, "-P", "-m", "document_converter.services.conversion_worker", str(request)]

    def _start_worker(self, request):
        env = os.environ.copy()
        source_root = str(Path(__file__).resolve().parents[2])
        env["PYTHONPATH"] = source_root + os.pathsep + env.get("PYTHONPATH", "")
        flags = subprocess.CREATE_NO_WINDOW | subprocess.BELOW_NORMAL_PRIORITY_CLASS if os.name == "nt" else 0
        worker = subprocess.Popen(
            self._worker_command(request), env=env, stdin=subprocess.PIPE,
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            creationflags=flags,
        )
        machine.end_with_this_process(worker)
        return worker

    def _create_request_folder(self):
        """A private folder for one request. Its name says which app it belongs to, see
        ``_delete_abandoned_folders``."""
        # Not mkdtemp: in a folder without write permission it tries two billion names.
        folder = Path(self.scratch_root or gettempdir()) / f"hybrid-worker-{os.getpid()}-{token_hex(6)}"
        folder.parent.mkdir(parents=True, exist_ok=True)
        folder.mkdir(mode=0o700)
        return folder

    def _delete_abandoned_folders(self):
        """Delete what an app that was killed or lost power left behind: copies of the user's documents."""
        with suppress(OSError):
            for folder in list(Path(self.scratch_root or gettempdir()).glob("hybrid-worker-*-*")):
                owner = re.fullmatch(r"hybrid-worker-(\d{1,9})-[0-9a-f]{12}", folder.name)
                if owner and not machine.is_running(int(owner[1])):
                    rmtree(folder, ignore_errors=True)

    @staticmethod
    def _send_message(worker, message):
        worker.stdin.write(json.dumps(message).encode("ascii") + b"\n")
        worker.stdin.flush()

    def prepare(self, extension):
        """Start a worker and load the parser of this format before the user presses Convert."""
        with self._idle_workers_lock, suppress(OSError):
            worker = self._idle_workers.pop() if self._idle_workers else self._start_worker("-")
            self._send_message(worker, {"load": extension})
            self._idle_workers.append(worker)
        if not self._abandoned_folders_deleted:
            self._abandoned_folders_deleted = True
            self._delete_abandoned_folders()

    def close(self):
        """End the workers that wait for a file."""
        with self._idle_workers_lock:
            while self._idle_workers:
                self._stop_worker(self._idle_workers.pop())

    @staticmethod
    def _stop_worker(worker):
        if worker.poll() is None:
            worker.terminate()
            try:
                worker.wait(timeout=2)
            except subprocess.TimeoutExpired:
                worker.kill()
                worker.wait()
        with suppress(OSError):
            worker.stdin.close()

    def _hand_over_request(self, request, fresh, password=None):
        """A process that has this request, and whether it is a new one."""
        message = {"request": str(request), **({"password": password} if password else {})}
        while not fresh:
            with self._idle_workers_lock:  # a worker that is just being prepared is worth the wait
                if not self._idle_workers:
                    break
                worker = self._idle_workers.pop()
            with suppress(OSError):  # it ended in the meantime
                if worker.poll() is None:
                    self._send_message(worker, message)
                    return worker, False
            self._stop_worker(worker)
        if not password:
            return self._start_worker(request), True
        worker = self._start_worker("-")  # others can read a command line, and a file outlives a power cut
        try:
            self._send_message(worker, message)
        except OSError:
            self._stop_worker(worker)
            raise
        return worker, True

    @staticmethod
    def _read_progress(root):
        """The worker's latest (done, total, step), or None before its first complete report."""
        try:
            done, total, step, end = (root / "progress.txt").read_text(encoding="ascii").split(" ")
        except (OSError, ValueError):  # not there yet, or half written
            return None
        return (int(done), int(total), int(step)) if end == "." else None

    def _wait_for_answer(self, worker, folder, cancelled, on_progress):
        """The worker's answer to the request in this folder."""
        silence_limit = self.timeout_seconds * machine.slowness_factor()
        response = folder / "response.json"
        # The time is counted in steps of at most a second, so that the hours a computer
        # sleeps in the middle of a file do not count.
        last_check, waited_seconds, silent_seconds, last_progress = monotonic(), 0.0, 0.0, ()
        while True:
            ended = worker.poll() is not None
            if response.exists():
                if response.stat().st_size > _MAX_ANSWER_BYTES:
                    raise ConversionProcessError("The answer of the converter was too large. Split the file into "
                                                 "smaller ones and convert again.")
                return json.loads(_retry_while_locked(response.read_bytes))
            if ended:
                if cancelled.is_set():
                    raise ConversionCancelled("Cancelled during conversion")
                if disk_usage(folder).free < 1024 ** 2:
                    raise ConversionProcessError(DISK_FULL)
                raise ConversionProcessError(
                    "The converter stopped unexpectedly at this file. It may be damaged or need more memory than the "
                    "app may use: open it in its own app, save a new copy or smaller parts, and convert those. "
                    f"(code {worker.returncode & 0xFFFFFFFF:X})")
            # An answer is noticed within 2 % of the time it took, at almost no cost for a long file.
            if cancelled.wait(min(0.25, max(0.005, waited_seconds / 50))):
                raise ConversionCancelled("Cancelled during conversion")
            now = monotonic()
            elapsed, last_check = min(now - last_check, 1.0), now
            waited_seconds += elapsed
            silent_seconds += elapsed
            progress = self._read_progress(folder)
            if progress and progress != last_progress:
                if on_progress is not None and progress[:2] != last_progress[:2]:
                    on_progress(*progress[:2])
                silent_seconds, last_progress = 0.0, progress
            if silent_seconds >= silence_limit:
                raise ConversionTimedOut(
                    f"Stopped, because nothing of this file was finished for {silence_limit:.0f} seconds. Split it "
                    "into smaller files, or open it in its own app, save a new copy and convert that.")

    def convert(self, source: Path, *, cancelled: Event | None = None, on_progress=None, password: str | None = None):
        """Convert one file; ``on_progress(done, total)`` follows its pages, slides or sheets.

        ``password`` opens a locked PDF or Office file. Only the pipe to the worker carries it, never a file
        or a command line.
        """
        cancelled = cancelled if cancelled is not None else Event()
        try:
            return self._convert_once(source, cancelled, on_progress, password)
        except _ReusedWorkerFailed:  # what earlier files left behind may be the reason
            return self._convert_once(source, cancelled, on_progress, password, fresh=True)

    def _write_request(self, source):
        """Describe the work for a worker in a new private folder; returns the request file."""
        folder = None
        try:
            folder = self._create_request_folder()
            request = folder / "request.json"
            request.write_text(json.dumps(
                {"source": str(machine.long_path(source.resolve())), "options": asdict(self.options),
                 "memory_limit_bytes": self.memory_limit_bytes, "stay": True}), encoding="utf-8")
            return request
        except OSError as exc:
            if folder is not None:
                _delete_folder(folder)
            raise ConversionProcessError(DISK_FULL if exc.errno == _NO_SPACE_LEFT else (
                "The app cannot write temporary files. Check that the TEMP folder of your Windows user exists and "
                "that you may write there, and convert again.")) from exc

    def _read_result(self, source, answer, markdown_file):
        """The result that a worker wrote; a large one stays in its file."""
        size = markdown_file.stat().st_size if markdown_file.exists() else self.options.max_output_bytes + 1
        if size > self.options.max_output_bytes:
            raise ConversionProcessError("The Markdown of this file is missing or too large. Split the file into "
                                         "smaller ones and convert again.")
        source_format, warnings = answer["source_format"], tuple(answer["warnings"])
        if size > _MAX_MARKDOWN_BYTES_IN_MEMORY:
            return StoredResult(source, source_format, markdown_file, warnings)
        markdown = _retry_while_locked(markdown_file.read_bytes).decode("utf-8")
        return ConversionResult(source, source_format, markdown, warnings)

    def _convert_once(self, source, cancelled, on_progress, password, fresh=False):
        """Convert in an idle worker, or in a new one when ``fresh`` is set or none is idle."""
        if cancelled.is_set():
            raise ConversionCancelled("Cancelled before conversion")
        request = self._write_request(source)
        folder, worker, answer = request.parent, None, None
        try:
            try:
                worker, fresh = self._hand_over_request(request, fresh, password)
            except OSError as exc:
                raise ConversionProcessError(
                    "The converter could not be started. A virus scanner may block it, or the computer has no memory "
                    "left: close other programs, allow this app in the scanner, or extract the zip again.") from exc
            answer = self._wait_for_answer(worker, folder, cancelled, on_progress)
            if "error" in answer:
                raise ConversionProcessError(answer["error"])
            result = self._read_result(source, answer, folder / "document.md")
            if isinstance(result, StoredResult):
                folder = None  # it is deleted together with the result
            return result
        except ConversionProcessError as exc:
            another_try_may_help = not (answer and answer["final"])
            if worker is not None and not fresh and another_try_may_help:
                raise _ReusedWorkerFailed from exc
            raise
        finally:
            self._clean_up(worker, folder, keep_worker=bool(answer and answer["stays"]))

    def _clean_up(self, worker, folder, keep_worker):
        """Delete the folder of a request, if there still is one, and keep or stop the worker that had it."""
        if worker is not None and not keep_worker:
            self._stop_worker(worker)
            worker = None
        if folder is not None and not _delete_folder(folder):
            if worker is not None:  # perhaps it holds the file itself
                self._stop_worker(worker)
                worker = None
            if not _delete_folder(folder):  # a result is worth more than a tidy disk
                finalize(self, rmtree, folder, ignore_errors=True)
        if worker is not None:
            self._idle_workers.append(worker)
