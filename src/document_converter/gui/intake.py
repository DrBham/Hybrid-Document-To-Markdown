"""Find the documents in what the user drops or chooses, and say what was left out."""

import os
from collections import Counter
from collections.abc import Iterable, Iterator
from pathlib import Path

from ..core.validator import SUPPORTED_FORMATS
from ..services.machine import reachable
from .wording import count

MISSING, LISTED = "not found", "already in the list"
# What the window calls the kinds, with the picture of each and the extensions it stands for.
_KINDS = (
    ("docx", "Word", (".docx", ".docm", ".dotx", ".dotm", ".doc", ".dot")),
    ("pdf", "PDF", (".pdf",)),
    ("pptx", "PowerPoint", (".pptx", ".pptm", ".ppsx", ".ppsm", ".potx", ".potm", ".ppt", ".pps", ".pot")),
    ("xlsx", "Excel", (".xlsx", ".xlsm", ".xltx", ".xltm", ".xlsb", ".xls", ".xlt")),
    ("html", "Web page", (".html", ".htm", ".xhtml", ".mht", ".mhtml")),
    ("eml", "E-mail", (".eml", ".msg")),
    ("epub", "E-book", (".epub", ".fb2")),
    ("png", "Picture or scan", (".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp", ".gif")),
    ("ipynb", "Notebook", (".ipynb",)),
    ("txt", "Text", (".txt",)),
    ("rtf", "Rich text", (".rtf",)),
    ("csv", "CSV table", (".csv", ".tsv")),
    ("odt", "OpenDocument text", (".odt",)),
    ("ods", "OpenDocument sheet", (".ods",)),
    ("odp", "OpenDocument slides", (".odp",)),
    ("json", "JSON", (".json",)),
    ("xml", "XML", (".xml",)),
)
KINDS = tuple((picture, name, readable) for picture, name, extensions in _KINDS
              if (readable := tuple(extension for extension in extensions if extension in SUPPORTED_FORMATS)))
KIND_OF = {extension: picture for picture, _name, extensions in _KINDS for extension in extensions}

OFFICE_LOCK, HIDDEN, PICTURES, LOCKED = "temporary Office file", "hidden folder", "picture folder", "folder without access"


def file_filters() -> list[str]:
    """One entry for all documents and one for each kind, for the list in the file picker."""
    kinds = [("All supported files", tuple(extension for *_, extensions in KINDS for extension in extensions)),
             *((name, extensions) for _picture, name, extensions in KINDS)]
    return [f"{name} ({' '.join(f'*{extension}' for extension in extensions)})" for name, extensions in kinds]


def documents_in(paths: Iterable[Path], left_out: Counter) -> Iterator[Path | None]:
    """Yield the supported files and those in subfolders; None at every folder, so the window can breathe.

    ``left_out`` counts the rest: files of other types by their extension, everything else by reason.
    """
    for path in paths:
        if not path.is_dir():
            yield from _supported(path, left_out)
            continue
        seen = {os.path.realpath(path)}
        for folder, inside, names in os.walk(path, onerror=lambda _error: left_out.update([LOCKED])):
            yield None
            hidden = [name for name in inside if name.startswith((".", "$"))]
            left_out[HIDDEN] += len(hidden)
            beside = {name.lower() for name in names}  # report_files holds the pictures of report.md or report.html
            pictures = [name for name in inside if name.lower().endswith("_files")
                        and beside & {name[:-6].lower() + ending for ending in (".md", ".html", ".htm")}]
            left_out[PICTURES] += len(pictures)
            inside[:] = [name for name in sorted(set(inside) - set(hidden) - set(pictures), key=str.lower)
                         if not os.path.isjunction(place := os.path.join(folder, name))  # it may lead back here, again and again
                         or (real := os.path.realpath(place)) not in seen and not seen.add(real)]
            for name in sorted(names, key=str.lower):
                yield from _supported(Path(folder, name), left_out)


def _supported(path: Path, left_out: Counter) -> Iterator[Path]:
    if path.name.startswith("~$"):  # Word, Excel and PowerPoint put it beside a file that is open
        left_out[OFFICE_LOCK] += 1
    elif path.suffix.lower() not in SUPPORTED_FORMATS:
        left_out[path.suffix.lower() or "."] += 1
    elif not reachable(path).is_file():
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
    parts += [count(left_out[reason], reason) for reason in (OFFICE_LOCK, HIDDEN, PICTURES) if left_out[reason]]
    if left_out[LOCKED]:
        parts.append(count(left_out[LOCKED], "folder") + " without access")
    return f"Left out {left_out.total():,}: {', '.join(parts)}" if parts else ""
