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

_KEEP_IN_MEMORY = 32 * 1024  # as text four times as much, once there is an emoji in it


class ConversionCancelled(RuntimeError):
    pass


class ConversionTimedOut(TimeoutError):
    pass


class ConversionProcessError(RuntimeError):
    """A failed conversion; its message is written for the user."""


class _UsedWorkerFailed(Exception):
    pass


def _patiently(action):
    """Try again for a second: Windows and virus scanners hold a new file for a moment."""
    for _ in range(20):
        try:
            return action()
        except PermissionError:
            sleep(0.05)
    return action()


def _removed(folder):
    """Delete the folder of a request; False when a scanner or a parser holds a file in it for too long."""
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
        self._idle = []  # workers waiting for a file; append and pop are safe between threads
        self._preparing = Lock()
        self._swept = False

    def _command(self, request):
        if getattr(sys, "frozen", False):
            # Packaged app: the executable itself runs the worker (see __main__.run).
            return [sys.executable, "--conversion-worker", str(request)]
        return [sys.executable, "-P", "-m", "document_converter.services.conversion_worker", str(request)]  # -P: no modules from the current folder

    def _start(self, request):
        env = os.environ.copy()
        source_root = str(Path(__file__).resolve().parents[2])
        env["PYTHONPATH"] = source_root + os.pathsep + env.get("PYTHONPATH", "")
        worker = subprocess.Popen(
            self._command(request), env=env, stdin=subprocess.PIPE,
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            creationflags=subprocess.CREATE_NO_WINDOW | subprocess.BELOW_NORMAL_PRIORITY_CLASS if os.name == "nt" else 0,
        )
        machine.end_with_this_process(worker)
        return worker

    def _new_folder(self):
        """A private folder for one request. Its name says which app it belongs to, see ``_sweep``."""
        # Not mkdtemp: in a folder without write permission it tries two billion names.
        folder = Path(self.scratch_root or gettempdir()) / f"hybrid-worker-{os.getpid()}-{token_hex(6)}"
        folder.parent.mkdir(parents=True, exist_ok=True)
        folder.mkdir(mode=0o700)
        return folder

    def _sweep(self):
        """Delete what an app that was killed or lost power left behind: copies of the user's documents."""
        with suppress(OSError):
            for folder in list(Path(self.scratch_root or gettempdir()).glob("hybrid-worker-*-*")):
                owner = re.fullmatch(r"hybrid-worker-(\d{1,9})-[0-9a-f]{12}", folder.name)
                if owner and not machine.is_running(int(owner[1])):
                    rmtree(folder, ignore_errors=True)

    @staticmethod
    def _tell(worker, message):
        worker.stdin.write(json.dumps(message).encode("ascii") + b"\n")
        worker.stdin.flush()

    def prepare(self, extension):
        """Start a worker and load the parser of this format before the user presses Convert."""
        with self._preparing, suppress(OSError):
            worker = self._idle.pop() if self._idle else self._start("-")
            self._tell(worker, {"load": extension})
            self._idle.append(worker)
        if not self._swept:
            self._swept = True
            self._sweep()

    def close(self):
        """End the workers that wait for a file."""
        with self._preparing:
            while self._idle:
                self._stop(self._idle.pop())

    @staticmethod
    def _stop(worker):
        if worker.poll() is None:
            worker.terminate()
            try:
                worker.wait(timeout=2)
            except subprocess.TimeoutExpired:
                worker.kill()
                worker.wait()
        with suppress(OSError):
            worker.stdin.close()

    def _worker_for(self, request, fresh, password=None):
        """A process that has this request, and whether it is a new one."""
        message = {"request": str(request), **({"password": password} if password else {})}
        while not fresh:
            with self._preparing:  # a worker that is just being prepared is worth the wait
                if not self._idle:
                    break
                worker = self._idle.pop()
            with suppress(OSError):  # it ended in the meantime
                if worker.poll() is None:
                    self._tell(worker, message)
                    return worker, False
            self._stop(worker)
        if not password:
            return self._start(request), True
        worker = self._start("-")  # others can read a command line, and a file outlives a power cut
        try:
            self._tell(worker, message)
        except OSError:
            self._stop(worker)
            raise
        return worker, True

    @staticmethod
    def _progress(root):
        """The worker's latest (done, total, step), or None before its first complete report."""
        try:
            done, total, step, end = (root / "progress.txt").read_text(encoding="ascii").split(" ")
        except (OSError, ValueError):  # not there yet, or half written
            return None
        return (int(done), int(total), int(step)) if end == "." else None

    def _wait(self, worker, folder, cancelled, on_progress):
        """The worker's answer to the request in this folder."""
        limit = self.timeout_seconds * machine.slowness()
        response = folder / "response.json"
        # The time is counted in steps of at most a second, so that the hours a computer
        # sleeps in the middle of a file do not count.
        clock, waited, quiet, progress = monotonic(), 0.0, 0.0, ()
        while True:
            ended = worker.poll() is not None
            if response.exists():
                if response.stat().st_size > 1024 * 1024:
                    raise ConversionProcessError("The answer of the converter was too large. Split the file into "
                                                 "smaller ones and convert again.")
                return json.loads(_patiently(response.read_bytes))
            if ended:
                if cancelled.is_set():
                    raise ConversionCancelled("Cancelled during conversion")
                if disk_usage(folder).free < 1024 ** 2:
                    raise ConversionProcessError(DISK_FULL)
                raise ConversionProcessError(
                    "The converter stopped unexpectedly at this file. It may be damaged or need more memory than the app "
                    "may use: open it in its own app, save a new copy or smaller parts, and convert those. "
                    f"(code {worker.returncode & 0xFFFFFFFF:X})")
            # An answer is noticed within 2 % of the time it took, at almost no cost for a long file.
            if cancelled.wait(min(0.25, max(0.005, waited / 50))):
                raise ConversionCancelled("Cancelled during conversion")
            now = monotonic()
            step, clock = min(now - clock, 1.0), now
            waited, quiet = waited + step, quiet + step
            latest = self._progress(folder)
            if latest and latest != progress:
                if on_progress is not None and latest[:2] != progress[:2]:
                    on_progress(*latest[:2])
                quiet, progress = 0.0, latest
            if quiet >= limit:
                raise ConversionTimedOut(
                    f"Stopped, because nothing of this file was finished for {limit:.0f} seconds. Split it into "
                    "smaller files, or open it in its own app, save a new copy and convert that.")

    def convert(self, source: Path, *, cancelled: Event | None = None, on_progress=None, password: str | None = None):
        """Convert one file; ``on_progress(done, total)`` follows its pages, slides or sheets.

        ``password`` opens a locked PDF or Office file. Only the pipe to the worker carries it, never a file or a command line.
        """
        cancelled = cancelled if cancelled is not None else Event()
        try:
            return self._convert(source, cancelled, on_progress, password)
        except _UsedWorkerFailed:  # what earlier files left behind may be the reason
            return self._convert(source, cancelled, on_progress, password, fresh=True)

    def _convert(self, source, cancelled, on_progress, password, fresh=False):
        if cancelled.is_set():
            raise ConversionCancelled("Cancelled before conversion")
        folder = worker = answer = None
        try:
            try:
                folder = self._new_folder()
                request = folder / "request.json"
                request.write_text(json.dumps(
                    {"source": str(machine.reachable(source.resolve())), "options": asdict(self.options),
                     "memory_limit_bytes": self.memory_limit_bytes, "stay": True}), encoding="utf-8")
            except OSError as exc:
                raise ConversionProcessError(DISK_FULL if exc.errno == 28 else (
                    "The app cannot write temporary files. Check that the TEMP folder of your Windows user exists and "
                    "that you may write there, and convert again.")) from exc
            try:
                worker, fresh = self._worker_for(request, fresh, password)
            except OSError as exc:
                raise ConversionProcessError(
                    "The converter could not be started. A virus scanner may block it, or the computer has no memory "
                    "left: close other programs, allow this app in the scanner, or extract the zip again.") from exc
            answer = self._wait(worker, folder, cancelled, on_progress)
            if "error" in answer:
                raise ConversionProcessError(answer["error"])
            output = folder / "document.md"
            size = output.stat().st_size if output.exists() else self.options.max_output_bytes + 1
            if size > self.options.max_output_bytes:
                raise ConversionProcessError("The Markdown of this file is missing or too large. Split the file into "
                                             "smaller ones and convert again.")
            facts, warnings = (source, answer["source_format"]), tuple(answer["warnings"])
            if size > _KEEP_IN_MEMORY:
                result, folder = StoredResult(*facts, output, warnings), None  # the folder goes with the result
            else:
                result = ConversionResult(*facts, _patiently(output.read_bytes).decode("utf-8"), warnings)
            return result
        except ConversionProcessError as exc:
            if worker is not None and not fresh and not (answer and answer["final"]):
                raise _UsedWorkerFailed from exc
            raise
        finally:
            if worker is not None and not (answer and answer["stays"]):
                worker = self._stop(worker)
            if folder is not None and not _removed(folder):
                if worker is not None:  # perhaps it holds the file itself
                    worker = self._stop(worker)
                if not _removed(folder):  # a result is worth more than a tidy disk
                    finalize(self, rmtree, folder, ignore_errors=True)
            if worker is not None:
                self._idle.append(worker)
