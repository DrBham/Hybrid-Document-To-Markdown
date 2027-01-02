"""The parts of a batch that need no window: converting in a thread of its own, and naming the Markdown files."""

from __future__ import annotations

import os
from collections.abc import Iterable
from pathlib import Path

from PySide6.QtCore import QObject, Signal, Slot

from ..services.batch_converter import BatchConverter

MAX_STEM_LETTERS = 240  # Windows takes 255 letters for a file name; the rest is for " (2).md"


class ConversionWorker(QObject):
    """Run a batch conversion outside the GUI thread."""

    finished = Signal(object)  # the BatchConversionResult
    failed = Signal(str)  # the error that ended the whole batch
    file_started = Signal(object)  # path
    file_done = Signal(object)  # the FileConversionOutcome
    file_progress = Signal(object, int, int)  # path, parts done, all parts

    def __init__(self, batch_converter: BatchConverter, paths: tuple[Path, ...]):
        super().__init__()
        self._batch_converter = batch_converter
        self._paths = paths

    @Slot()
    def run(self) -> None:
        try:
            result = self._batch_converter.convert(
                self._paths, on_outcome=self.file_done.emit, on_progress=self.file_progress.emit,
                on_start=self.file_started.emit)
        except Exception as exc:
            self.failed.emit(f"{type(exc).__name__}: {exc}")
        else:
            self.finished.emit(result)


def choose_output_paths(sources: Iterable[Path], folder: Path, saved_path_by_key: dict[str, Path]) -> dict[str, Path]:
    """The Markdown file for each source, by the key of the source (its path as ``os.path.normcase`` gives it).

    The name is "report.md", "report (pdf).md" beside a "report" of another type, else "report (2).md". A file that
    was saved in this folder before keeps its name.
    """
    sources_and_keys = [(source, os.path.normcase(source)) for source in sources]
    extensions_by_stem: dict[str, set[str]] = {}
    target_by_key: dict[str, Path] = {}
    for source, key in sources_and_keys:
        extensions_by_stem.setdefault(source.stem.lower(), set()).add(source.suffix.lower())
        if key in saved_path_by_key and saved_path_by_key[key].parent == folder:
            target_by_key[key] = saved_path_by_key[key]
    taken_names = {target.name.lower() for target in target_by_key.values()}

    for source, key in sources_and_keys:
        if key in target_by_key:
            continue
        name = source.stem
        has_other_types = len(extensions_by_stem[source.stem.lower()]) > 1
        if has_other_types and name.lower() + ".md" in taken_names:
            name = f"{source.stem[:MAX_STEM_LETTERS]} ({source.suffix.lower()[1:]})"
        unnumbered_name, number = name, 1
        while name.lower() + ".md" in taken_names:
            number += 1
            name = f"{unnumbered_name[:MAX_STEM_LETTERS]} ({number})"
        taken_names.add(name.lower() + ".md")
        target_by_key[key] = folder / f"{name}.md"
    return target_by_key
