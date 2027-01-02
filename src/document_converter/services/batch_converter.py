"""Converts a list of files, several at a time, and reports the progress of each to the caller."""

from collections.abc import Callable, Iterable
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from queue import SimpleQueue
from threading import Event, Lock, Thread

from ..core.models import (
    BatchConversionResult,
    FileConversionOutcome,
)
from ..core.router import ConverterRouter
from . import machine
from .process_converter import (
    ConversionCancelled, ConversionProcessError, ConversionTimedOut, ProcessConverter,
)


_MIN_FREE_MEMORY = 500 * machine.MEBIBYTE  # below this, a file waits until another one is finished


class BatchConverter:
    """Convert files independently, as many side by side as the computer has room for."""

    def __init__(self, router: ConverterRouter | None = None, *, options=None,
                 timeout_seconds=120.0, workers: int | None = None):
        if router is not None and options is not None:
            raise ValueError("Pass either a custom router or options, not both")
        self._router = router
        self._process_converter = ProcessConverter(options, timeout_seconds=timeout_seconds) if router is None else None
        self._cancelled = Event()
        self._max_parallel = workers
        self._running_count, self._running_count_lock = 0, Lock()
        self._passwords: dict[Path, str] = {}

    def prepare(self, extension: str) -> None:
        """Load the parser of this format in the background, so that the first file starts at once."""
        if self._process_converter is not None:
            Thread(target=self._process_converter.prepare, args=(extension.lower(),), daemon=True).start()

    def unlock(self, path: Path, password: str) -> None:
        """Use this password for the file, in its next conversion only."""
        self._passwords[path] = password

    def close(self) -> None:
        """End the parser processes that wait for a file."""
        if self._process_converter is not None:
            self._process_converter.close()

    def cancel(self) -> None:
        """Stop the active built-in parser process and cancel remaining files.

        Injected custom routers retain cooperative cancellation between files.
        """
        self._cancelled.set()

    def reset_cancellation(self) -> None:
        self._cancelled.clear()

    def convert(
        self,
        file_paths: Iterable[Path],
        on_outcome: Callable[[FileConversionOutcome], None] | None = None,
        on_progress: Callable[[Path, int, int], None] | None = None,
        on_start: Callable[[Path], None] | None = None,
    ) -> BatchConversionResult:
        """Convert a non-empty batch of any supported types.

        ``on_start`` and ``on_outcome`` are called before and after each file so a caller can show
        progress; ``on_progress(path, done, total)`` follows the pages, slides or sheets inside one.
        All are called from the calling thread. The outcomes keep the order of the files.
        """

        paths = tuple(Path(path) for path in file_paths)

        if not paths:
            raise ValueError("Batch must contain at least one file")

        extensions = ", ".join(sorted({path.suffix.lower() for path in paths}))
        outcomes: list[FileConversionOutcome | None] = [None] * len(paths)
        events: SimpleQueue = SimpleQueue()
        parallel_count = 1  # a router that the caller gave converts in this process, one file after the other
        if self._process_converter is not None:
            parallel_count = min(len(paths), self._max_parallel or machine.parallel_conversions())
        try:
            with ThreadPoolExecutor(parallel_count) as pool:
                try:
                    for index, path in enumerate(paths):
                        pool.submit(self._convert_when_memory_allows, index, path, events)
                    unfinished_count = len(paths)
                    while unfinished_count:
                        event_name, *details = events.get()
                        if event_name == "done":
                            index, outcome = details
                            outcomes[index] = outcome
                            unfinished_count -= 1
                            if on_outcome is not None:
                                on_outcome(outcome)
                        elif event_name == "start" and on_start is not None:
                            on_start(*details)
                        elif event_name == "progress" and on_progress is not None:
                            on_progress(*details)
                except BaseException:
                    self.cancel()  # nobody waits for the other files any more
                    raise
        finally:
            self.close()  # after the last thread has given its worker back

        return BatchConversionResult(
            extension=extensions,
            outcomes=tuple(outcomes),
        )

    def _convert_when_memory_allows(self, index: int, path: Path, events: SimpleQueue) -> None:
        """Convert one file in a thread of the pool; its start, progress and outcome go to ``events``."""
        # The number of parallel files was a guess before the batch: when they turn out to need
        # more memory than that, the next one waits for the others.
        while not self._cancelled.is_set():
            with self._running_count_lock:
                if not self._running_count or machine.installed_and_free_memory()[1] > _MIN_FREE_MEMORY:
                    self._running_count += 1
                    break
            self.close()  # a worker without a file holds memory that the others need
            self._cancelled.wait(0.2)
        else:
            events.put(("done", index, FileConversionOutcome(source_path=path, error="Cancelled before conversion")))
            return
        try:
            events.put(("start", path))
            outcome = self._convert_one(path, lambda done, total: events.put(("progress", path, done, total)))
        finally:
            with self._running_count_lock:
                self._running_count -= 1
        events.put(("done", index, outcome))

    def _convert_one(self, path: Path, on_progress=None) -> FileConversionOutcome:
        password = self._passwords.pop(path, None)
        try:
            if self._process_converter is None:
                result = self._router.convert(path)
            else:
                password_argument = {"password": password} if password else {}
                result = self._process_converter.convert(path, cancelled=self._cancelled, on_progress=on_progress,
                                                         **password_argument)
        except (ConversionCancelled, ConversionProcessError, ConversionTimedOut) as exc:  # written for the user
            return FileConversionOutcome(source_path=path, error=str(exc))
        except Exception as exc:
            return FileConversionOutcome(source_path=path, error=f"{type(exc).__name__}: {exc}")
        return FileConversionOutcome(source_path=path, result=result)
