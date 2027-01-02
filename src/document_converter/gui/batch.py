"""What a batch does away from the window: converting in its own thread, and naming the saved files."""

from __future__ import annotations

import os
from collections.abc import Iterable
from pathlib import Path

from PySide6.QtCore import QObject, Signal, Slot

from ..services.batch_converter import BatchConverter


class ConversionWorker(QObject):
    """Run a batch conversion outside the GUI thread."""

    finished = Signal(object)
    failed = Signal(str)
    file_started = Signal(object)
    file_done = Signal(object)
    file_progress = Signal(object, int, int)

    def __init__(self, service: BatchConverter, paths: tuple[Path, ...]):
        super().__init__()
        self._service = service
        self._paths = paths

    @Slot()
    def run(self) -> None:
        try:
            result = self._service.convert(
                self._paths, on_outcome=self.file_done.emit, on_progress=self.file_progress.emit,
                on_start=self.file_started.emit)
        except Exception as exc:
            self.failed.emit(f"{type(exc).__name__}: {exc}")
        else:
            self.finished.emit(result)


def choose_output_paths(sources: Iterable[Path], folder: Path, saved: dict[str, Path]) -> dict[str, Path]:
    """One name for each file: "report.md", "report (pdf).md" beside another type, else "report (2).md"."""
    sources = [(source, os.path.normcase(source)) for source in sources]
    types: dict[str, set[str]] = {}
    targets: dict[str, Path] = {}
    for source, key in sources:
        types.setdefault(source.stem.lower(), set()).add(source.suffix.lower())
        if key in saved and saved[key].parent == folder:
            targets[key] = saved[key]  # its name is taken, by itself
    reserved = {target.name.lower() for target in targets.values()}

    for source, key in sources:
        if key in targets:
            continue
        name, number = source.stem, 1
        if name.lower() + ".md" in reserved and len(types[source.stem.lower()]) > 1:
            name = f"{source.stem[:240]} ({source.suffix.lower()[1:]})"
        stem = name
        while name.lower() + ".md" in reserved:
            number += 1
            name = f"{stem[:240]} ({number})"  # Windows takes 255 letters
        reserved.add(name.lower() + ".md")
        targets[key] = folder / f"{name}.md"
    return targets
