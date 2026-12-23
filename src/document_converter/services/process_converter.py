"""Parser processes with cancellation, deadline and private scratch files."""
from contextlib import suppress
from dataclasses import asdict
import json
import math
import os
from pathlib import Path
from shutil import rmtree
import subprocess
import sys
from tempfile import mkdtemp
from threading import Event, Lock
from time import monotonic, sleep

from . import machine
from ..core.models import ConversionResult, StoredResult
from ..core.options import ConversionOptions

_KEEP_IN_MEMORY = 4 * 1024 ** 2


class ConversionCancelled(RuntimeError):
    pass


class ConversionTimedOut(TimeoutError):
    pass


class ConversionProcessError(RuntimeError):
    pass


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

    def _command(self, request):
        if getattr(sys, "frozen", False):
            # Packaged app: the executable itself runs the worker (see __main__.run).
            return [sys.executable, "--conversion-worker", str(request)]
        return [sys.executable, "-m", "document_converter.services.conversion_worker", str(request)]

    def _start(self, request):
        env = os.environ.copy()
        source_root = str(Path(__file__).resolve().parents[2])
        env["PYTHONPATH"] = source_root + os.pathsep + env.get("PYTHONPATH", "")
        return subprocess.Popen(
            self._command(request), env=env, stdin=subprocess.PIPE,
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            creationflags=subprocess.CREATE_NO_WINDOW | subprocess.BELOW_NORMAL_PRIORITY_CLASS if os.name == "nt" else 0,
        )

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

    def _worker_for(self, request, fresh):
        """A process that has this request, and whether it is a new one."""
        while not fresh:
            with self._preparing:  # a worker that is just being prepared is worth the wait
                if not self._idle:
                    break
                worker = self._idle.pop()
            with suppress(OSError):  # it ended in the meantime
                if worker.poll() is None:
                    self._tell(worker, {"request": str(request)})
                    return worker, False
            self._stop(worker)
        return self._start(request), True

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
        began = start = monotonic()
        progress = ()
        while True:
            ended = worker.poll() is not None
            if response.exists():
                if response.stat().st_size > 1024 * 1024:
                    raise ConversionProcessError("Parser returned missing or oversized metadata")
                return json.loads(_patiently(response.read_bytes))
            if ended:
                if cancelled.is_set():
                    raise ConversionCancelled("Cancelled during conversion")
                if worker.returncode != 0:
                    raise ConversionProcessError(
                        f"Parser process exited with code {worker.returncode}; the file may need more "
                        "memory than the worker is allowed, or it triggered a parser fault.")
                raise ConversionProcessError("Parser returned missing or oversized metadata")
            if cancelled.wait(0.005 if monotonic() - began < 1 else 0.05):
                raise ConversionCancelled("Cancelled during conversion")
            latest = self._progress(folder)
            if latest and latest != progress:
                if on_progress is not None and latest[:2] != progress[:2]:
                    on_progress(*latest[:2])
                start, progress = monotonic(), latest
            if monotonic() - start >= limit:
                raise ConversionTimedOut(f"Conversion made no progress for {limit:.0f} seconds")

    def convert(self, source: Path, *, cancelled: Event | None = None, on_progress=None):
        """Convert one file; ``on_progress(done, total)`` follows its pages, slides or sheets."""
        cancelled = cancelled if cancelled is not None else Event()
        try:
            return self._convert(source, cancelled, on_progress)
        except _UsedWorkerFailed:  # what earlier files left behind may be the reason
            return self._convert(source, cancelled, on_progress, fresh=True)

    def _convert(self, source, cancelled, on_progress, fresh=False):
        if cancelled.is_set():
            raise ConversionCancelled("Cancelled before conversion")
        folder, worker = Path(mkdtemp(prefix="hybrid-worker-", dir=self.scratch_root)), None
        try:
            request = folder / "request.json"
            request.write_text(json.dumps({"source": str(source.resolve()), "options": asdict(self.options),
                                           "memory_limit_bytes": self.memory_limit_bytes, "stay": True}), encoding="utf-8")
            worker, fresh = self._worker_for(request, fresh)
            answer = self._wait(worker, folder, cancelled, on_progress)
            if "error" in answer:
                raise ConversionProcessError(answer["error"])
            output = folder / "document.md"
            size = output.stat().st_size if output.exists() else self.options.max_output_bytes + 1
            if size > self.options.max_output_bytes:
                raise ConversionProcessError("Parser returned missing or oversized Markdown")
            facts = source, answer["source_format"]
            warnings = tuple(answer["warnings"])
            if size > _KEEP_IN_MEMORY:
                result = StoredResult(*facts, output, warnings)
            else:
                result = ConversionResult(*facts, _patiently(output.read_bytes).decode("utf-8"), warnings)
                try:
                    _patiently(lambda: rmtree(folder))
                except OSError:  # the worker still holds a file in it
                    self._stop(worker)
                    rmtree(folder)
            if answer["stays"] and worker.poll() is None:
                self._idle.append(worker)
            else:
                self._stop(worker)
            return result
        except BaseException as exc:
            if worker is not None:
                self._stop(worker)
            rmtree(folder, ignore_errors=True)
            if isinstance(exc, ConversionProcessError) and not fresh:
                raise _UsedWorkerFailed from exc
            raise
