"""Find the documents in what the user drops or chooses, and say what was left out. Used by the main window."""

import os
from collections import Counter
from collections.abc import Iterable, Iterator
from pathlib import Path

from ..core.validator import SUPPORTED_FORMATS
from ..services.machine import long_path
from .messages import count_text

# Why something was left out; the summary shows these words.
NOT_FOUND, ALREADY_LISTED = "not found", "already in the list"
OFFICE_LOCK_FILE, HIDDEN_FOLDER, PICTURE_FOLDER = "temporary Office file", "hidden folder", "picture folder"
LOCKED_FOLDER = "folder without access"

# The kinds of files: the name of the picture, the name that the window shows, and the extensions.
_KINDS = (
    ("docx", "Word", (".docx", ".docm", ".doc")),
    ("pdf", "PDF", (".pdf",)),
    ("pptx", "PowerPoint", (".pptx", ".pptm", ".ppsx", ".ppsm", ".ppt", ".pps")),
    ("xlsx", "Excel", (".xlsx", ".xlsm", ".xls")),
    ("html", "Web page", (".html", ".htm", ".xhtml", ".mht", ".mhtml")),
    ("eml", "E-mail", (".eml", ".msg")),
    ("epub", "E-book", (".epub",)),
    ("png", "Picture or scan", (".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp", ".gif")),
    ("txt", "Text", (".txt",)),
    ("rtf", "Rich text", (".rtf",)),
    ("csv", "CSV table", (".csv", ".tsv")),
    ("json", "JSON", (".json",)),
    ("xml", "XML", (".xml",)),
)
# The same, with only those extensions that this copy of the app can read.
FILE_KINDS = tuple(
    (picture, name, supported) for picture, name, extensions in _KINDS
    if (supported := tuple(extension for extension in extensions if extension in SUPPORTED_FORMATS)))
KIND_BY_EXTENSION = {extension: picture for picture, _name, extensions in _KINDS for extension in extensions}


def file_filters() -> list[str]:
    """One entry for all documents and one for each kind, for the list in the file dialog."""
    all_extensions = tuple(extension for _picture, _name, extensions in FILE_KINDS for extension in extensions)
    kinds = [("All supported files", all_extensions)]
    kinds += [(name, extensions) for _picture, name, extensions in FILE_KINDS]
    return [f"{name} ({' '.join(f'*{extension}' for extension in extensions)})" for name, extensions in kinds]


def find_documents(paths: Iterable[Path], left_out: Counter) -> Iterator[Path | None]:
    """Yield the supported files and those in subfolders; None at every folder, so that the window can stay alive.

    ``left_out`` counts the rest: files of other types by their extension, everything else by reason.
    """
    for path in paths:
        if not path.is_dir():
            yield from _yield_supported(path, left_out)
            continue
        visited_folders = {os.path.realpath(path)}
        for folder, subfolders, file_names in os.walk(path, onerror=lambda _error: left_out.update([LOCKED_FOLDER])):
            yield None
            hidden_folders = [name for name in subfolders if name.startswith((".", "$"))]
            left_out[HIDDEN_FOLDER] += len(hidden_folders)
            picture_folders = _find_picture_folders(subfolders, file_names)
            left_out[PICTURE_FOLDER] += len(picture_folders)
            folders_to_read = sorted(set(subfolders) - set(hidden_folders) - set(picture_folders), key=str.lower)
            # os.walk goes on with what stays in its list.
            subfolders[:] = [name for name in folders_to_read
                             if not _is_visited_junction(os.path.join(folder, name), visited_folders)]
            for name in sorted(file_names, key=str.lower):
                yield from _yield_supported(Path(folder, name), left_out)


def _find_picture_folders(subfolders: list[str], file_names: list[str]) -> list[str]:
    """The folders that only hold the pictures of a file beside them: report_files of report.md or report.html."""
    lower_file_names = {name.lower() for name in file_names}
    picture_folders = []
    for name in subfolders:
        if name.lower().endswith("_files"):
            stem = name[:-len("_files")].lower()
            if lower_file_names & {stem + extension for extension in (".md", ".html", ".htm")}:
                picture_folders.append(name)
    return picture_folders


def _is_visited_junction(folder: str, visited_folders: set[str]) -> bool:
    """Whether this is a junction to a folder that was read already: it could lead in a circle. Remembers a new one."""
    if not os.path.isjunction(folder):
        return False
    real_folder = os.path.realpath(folder)
    if real_folder in visited_folders:
        return True
    visited_folders.add(real_folder)
    return False


def _yield_supported(path: Path, left_out: Counter) -> Iterator[Path]:
    """Yield this one file, or count why it is left out."""
    extension = path.suffix.lower()
    if path.name.startswith("~$"):  # Word, Excel and PowerPoint put it beside a file that is open
        left_out[OFFICE_LOCK_FILE] += 1
    elif extension not in SUPPORTED_FORMATS:
        left_out[extension or "."] += 1
    elif not long_path(path).is_file():
        left_out[NOT_FOUND] += 1
    else:
        yield path


def left_out_summary(left_out: Counter) -> str:
    """ "Left out 5: 3 of other types (.exe, .zip), 2 already in the list", or nothing."""
    other_types = Counter({key: count for key, count in left_out.items() if key.startswith(".") and count})
    parts = []
    if other_types:
        extensions = [extension for extension, _count in other_types.most_common() if extension != "."]
        examples = ", ".join(extensions[:4]) + (", …" if len(extensions) > 4 else "")
        parts.append(f"{other_types.total():,} of other types" + (f" ({examples})" if examples else ""))
    parts += [f"{left_out[reason]:,} {reason}" for reason in (ALREADY_LISTED, NOT_FOUND) if left_out[reason]]
    parts += [count_text(left_out[reason], reason)
              for reason in (OFFICE_LOCK_FILE, HIDDEN_FOLDER, PICTURE_FOLDER) if left_out[reason]]
    if left_out[LOCKED_FOLDER]:
        parts.append(count_text(left_out[LOCKED_FOLDER], "folder") + " without access")
    return f"Left out {left_out.total():,}: {', '.join(parts)}" if parts else ""
