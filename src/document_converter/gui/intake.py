"""Find the documents in what the user drops or chooses, and say what was left out."""

import os
from collections import Counter
from collections.abc import Iterable, Iterator
from pathlib import Path

from ..core.validator import SUPPORTED_FORMATS
from .wording import count

MISSING, LISTED = "not found", "already in the list"
OFFICE_LOCK, HIDDEN, LOCKED = "temporary Office file", "hidden folder", "folder without access"


def documents_in(paths: Iterable[Path], left_out: Counter) -> Iterator[Path | None]:
    """Yield the supported files and those in subfolders; None at every folder, so the window can breathe.

    ``left_out`` counts the rest: files of other types by their extension, everything else by reason.
    """
    for path in paths:
        if not path.is_dir():
            yield from _supported(path, left_out)
            continue
        for folder, inside, names in os.walk(path, onerror=lambda _error: left_out.update([LOCKED])):
            yield None
            hidden = [name for name in inside if name.startswith((".", "$"))]
            left_out[HIDDEN] += len(hidden)
            inside[:] = sorted(set(inside) - set(hidden), key=str.lower)
            for name in sorted(names, key=str.lower):
                yield from _supported(Path(folder, name), left_out)


def _supported(path: Path, left_out: Counter) -> Iterator[Path]:
    if path.name.startswith("~$"):  # Word, Excel and PowerPoint put it beside a file that is open
        left_out[OFFICE_LOCK] += 1
    elif path.suffix.lower() not in SUPPORTED_FORMATS:
        left_out[path.suffix.lower() or "."] += 1
    elif not path.is_file():
        left_out[MISSING] += 1
    else:
        yield path


def summary(left_out: Counter) -> str:
    """ "Left out 5: 3 of other types (.exe, .zip), 2 already in the list", or nothing."""
    others = Counter({key: number for key, number in left_out.items() if key.startswith(".") and number})
    parts = []
    if others:
        names = [key for key, _ in others.most_common() if key != "."]
        listed = ", ".join(names[:4]) + (", …" if len(names) > 4 else "")
        parts.append(f"{others.total():,} of other types" + (f" ({listed})" if listed else ""))
    parts += [f"{left_out[reason]:,} {reason}" for reason in (LISTED, MISSING) if left_out[reason]]
    parts += [count(left_out[reason], reason) for reason in (OFFICE_LOCK, HIDDEN) if left_out[reason]]
    if left_out[LOCKED]:
        parts.append(count(left_out[LOCKED], "folder") + " without access")
    return f"Left out {left_out.total():,}: {', '.join(parts)}" if parts else ""
