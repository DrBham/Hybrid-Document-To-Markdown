"""Every sentence of the window: the messages of the status strip, why a file failed, and small helpers for text.

A message is a pair: the headline and the sentence below it.
"""

import re
from collections.abc import Iterable, Sequence
from html import escape
from pathlib import Path
from typing import NamedTuple
from unicodedata import category

MAX_NAME_LETTERS = 47  # in a line of the strip when the window is 1280 wide; 49 at 1366, 35 in the small layout
FILE_KIND_EXTENSIONS = {
    "PDF": (".pdf",),
    "Word": (".docx", ".docm", ".doc"),
    "Excel": (".xlsx", ".xlsm", ".xls"),
    "PowerPoint": (".pptx", ".pptm", ".ppsx", ".ppsm", ".ppt", ".pps"),
    "Web pages": (".html", ".htm", ".xhtml", ".mht", ".mhtml"),
    "E-mail": (".eml", ".msg"),
    "E-books": (".epub",),
    "Pictures": (".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".gif", ".webp"),
    "Text": (".txt",),
    "Rich text": (".rtf",),
    "Tables (CSV)": (".csv", ".tsv"),
    "Data": (".json", ".xml"),
}
_KIND_BY_EXTENSION = {extension: kind for kind, extensions in FILE_KIND_EXTENSIONS.items() for extension in extensions}
_PART_NAME_BY_KIND = {"PDF": "page", "PowerPoint": "slide", "Excel": "sheet"}


# ---- small helpers


def count_text(number: int, noun: str) -> str:
    """ "1 file" or "2,000 files"."""
    return f"{number:,} {noun}{'' if number == 1 else 's'}"


def with_break_points(text: str) -> str:
    """Let a word longer than a line wrap: a name without spaces made the whole window wider."""
    return re.sub(r"([^\s\\]{0,23}\\|\S{24})(?=\S)", "\\1\u200b", text)


def tooltip_html(text: str) -> str:
    """A tool tip that wraps, stays on the screen, and never reads a document's text as HTML."""
    lines = text.split("\n")
    if len(text) < 80 and "<" not in text and all(line.isprintable() for line in lines):
        return text
    if len(lines) > 12:
        lines[11:] = [f"… and {len(lines) - 11:,} more"]
    return f"<qt>{'<br>'.join(escape(with_break_points(one_line(line))) for line in lines)}</qt>"


def one_line(name: str) -> str:
    """A file name as one line: Windows allows line breaks and direction marks that would break or reverse a sentence.

    Other spaces become a plain one. The two joiners that Persian and Indian scripts need stay.
    """
    return "".join(
        char if char.isprintable() or char in "\u200c\u200d" else " " if category(char) == "Zs" else "\ufffd"
        for char in name)


def shorten_middle(text: str, letters: int) -> str:
    """The text with its middle left out when it is too long: the end of a file name says what it is."""
    text = one_line(text)
    if len(text) <= letters:
        return text
    end_letters = min(10, letters // 2)
    start = text[:max(1, letters - end_letters - 1)]
    end = text[-end_letters:] if end_letters > 0 else ""
    return f"{start}…{end}"


def part_name(name: str) -> str:
    """What the progress of this file counts: page, slide, sheet, or part."""
    kind = _KIND_BY_EXTENSION.get(Path(name).suffix.lower(), "")
    return _PART_NAME_BY_KIND.get(kind, "part")


def progress_text(name: str, done: int, total: int) -> str:
    """ "Page 24 of 48" for the part that is read now, or "Reading the file" when there is nothing to count."""
    return f"{part_name(name).capitalize()} {min(total, done + 1):,} of {total:,}" if total else "Reading the file"


def file_kinds_text(paths: Iterable[str | Path]) -> str:
    """ "PDF, Word, Excel and 4 other kinds", the most frequent first."""
    count_by_kind: dict[str, int] = {}
    for path in paths:
        kind = _KIND_BY_EXTENSION.get(Path(path).suffix.lower(), "Other files")
        count_by_kind[kind] = count_by_kind.get(kind, 0) + 1
    kinds = sorted(count_by_kind, key=lambda kind: -count_by_kind[kind])
    if len(kinds) > 4:
        return f"{', '.join(kinds[:3])} and {len(kinds) - 3} other kinds"
    return " and ".join(filter(None, [", ".join(kinds[:-1]), kinds[-1] if kinds else ""]))


# ---- messages of the status strip: headline, sentence


def empty_list_message(note: str = "") -> tuple[str, str]:
    return "Documents to Markdown", note or "Add files, convert them, save the text. Nothing leaves this computer."


def nothing_added_message(left_out: str = "") -> tuple[str, str]:
    """Files were chosen or dropped, and none of them is a document."""
    supported = "The app reads Word, PDF, Excel, PowerPoint, web, e-mail, e-book, text and picture files."
    return "No document was added", f"{left_out}." if left_out else supported


def searching_message(found: int) -> tuple[str, str]:
    """A large folder is searched. With an empty list the Stop button ends that, else Clear all."""
    button = "Clear all" if found else "Stop"
    return "Looking for files", f"{count_text(found, 'document')} so far. {button} ends the search."


def ready_message(paths: Sequence[str | Path], added: str = "", left_out: str = "") -> tuple[str, str]:
    """Files wait to be converted.

    ``added`` is a text like "Added 6 files from Thesis", ``left_out`` comes from ``file_intake.left_out_summary``.
    """
    news = " ".join(part if part.endswith(".") else f"{part}." for part in (added, left_out) if part)
    return f"{count_text(len(paths), 'file')} to convert", news or f"{file_kinds_text(paths)}.\nReady to convert."


def list_full_message(files: int) -> tuple[str, str]:
    return f"{count_text(files, 'file')} to convert", "The list is full. Convert and save these, then clear it."


def converting_message(running: list[tuple[str, int, int]], total: int,
                       letters: int = MAX_NAME_LETTERS) -> tuple[str, str]:
    """One line for each of the first two files at work.

    ``running`` holds the name of each file, the parts done and all its parts (0 when nobody knows), ``total`` is the
    number of files in the batch.
    """
    lines = []
    for name, done, parts in running[:2]:
        progress = ", reading"
        if parts:
            unit = f"{part_name(name)} " if letters >= 40 else ""
            progress = f", {unit}{min(parts, done + 1):,} of {parts:,}"
        lines.append(shorten_middle(name, letters - len(progress)) + progress)
    return f"Converting {count_text(total, 'file')}", "\n".join(lines)


def stopping_message() -> tuple[str, str]:
    return "Stopping", "Files that are done stay done."


def stopped_message(done: int, waiting: int) -> tuple[str, str]:
    converted = f"{count_text(done, 'file')} {'is' if done == 1 else 'are'} converted. " if done else ""
    return "Stopped", f"{converted}{waiting:,} still {'waits' if waiting == 1 else 'wait'} and can be converted later."


def finished_message(converted: int, to_check: int, failed: list[tuple[str, str]], letters: int = MAX_NAME_LETTERS,
                     on_disk: bool = False) -> tuple[str, str]:
    """A batch is over.

    ``failed`` holds the name and the error of each file that failed; with ``on_disk`` all converted ones are saved.
    """
    if failed:
        return _failures_message(converted, failed, letters, on_disk)
    headline = f"{count_text(converted, 'file')} converted"
    if to_check:
        places = "1 file has a place" if to_check == 1 else f"{to_check:,} files have places"
        return headline, f"{places} worth a look. Read on the right, or save all now."
    if converted == 1:
        return headline, "Read it on the right, or save it now."
    return headline, "Read them on the right, or save them all now."


def _failures_message(converted: int, failed: list[tuple[str, str]], letters: int, on_disk: bool) -> tuple[str, str]:
    if converted:
        headline = f"{converted:,} {'saved' if on_disk else 'converted'}, {len(failed):,} failed"
    else:
        headline = f"{count_text(len(failed), 'file')} failed"
    if len(failed) > 1:
        return headline, f"{len(failed):,} files could not be read. The list says why and what to do."
    name, error = failed[0]
    # The name gets what " needs a password." and " could not be read." leave of the first line.
    if explain_failure(error, name).password:
        return headline, f"{shorten_middle(name, letters - 18)} needs a password. The list says what to do."
    return headline, f"{shorten_middle(name, letters - 19)} could not be read. The list says why and what to do."


def saved_message(files: int, folder: str | Path, pictures: int = 0,
                  letters: int = MAX_NAME_LETTERS) -> tuple[str, str]:
    """Everything is on the disk. ``pictures`` counts those in folders beside the files."""
    saved = count_text(files, "file") + (f" and {count_text(pictures, 'picture')}" if pictures else "")
    return "Quest complete", f"{saved} saved to {shorten_middle(Path(folder).name or str(folder), letters)}."


def not_saved_message(saved: int, failed: int, reason: str) -> tuple[str, str]:
    """Some files could not be written. ``reason`` is the long sentence of ``save_failure_message``."""
    return f"{saved:,} saved, {failed:,} not saved" if saved else f"{count_text(failed, 'file')} not saved", reason


# ---- why a file failed


class Failure(NamedTuple):
    """Why a file failed, in plain words."""

    row: str  # one short line in the list
    title: str  # above the steps in the panel on the right
    steps: tuple[str, ...]  # what to do, two at most
    password: bool = False  # the file has a password


_TRY_AGAIN_STEP = "Press Try again."
_SAVE_COPY_STEPS = ("Open it in its own program and save a new copy.", "Add that copy.")
_SPLIT_STEPS = ("Split it into smaller files.", "Add those files.")
_UNREADABLE = Failure("Could not be read. It may be damaged.", "This file could not be read", _SAVE_COPY_STEPS)
_FILE_GONE = Failure("The file is not there any more.", "This file is gone", (
    "It was moved, renamed or deleted. Remove it from the list.", "Add it again from where it is now."))
_TOO_LARGE = Failure("Too large for the memory the app may use.", "This file is too large", (
    "Close other programs, then press Try again.", "Still too large? Split the file into smaller parts."))
_TIMED_OUT = Failure("Stopped: no progress for a long time.", "The app stopped this file", _SAVE_COPY_STEPS)
_RESULT_GONE = Failure("The result is gone. Convert this file again.", "This result is gone", (_TRY_AGAIN_STEP,))

_PASSWORD_STEPS = (
    "Type the password in the list and press Enter. It is not kept.", "Or add a copy without the password.")
_CANCELLED = Failure("Stopped before it was finished.", "This file was stopped", ("Press Try again to go on with it.",))
# A part of the error text, in lower case, and the failure that it means; the first one that fits counts.
_FAILURE_BY_ERROR_TEXT: tuple[tuple[str, Failure], ...] = (
    ("result is gone", _RESULT_GONE),
    ("password was not right", Failure("Wrong password", "That password was not right", _PASSWORD_STEPS, True)),
    *((error_text, Failure("Needs a password", "This file needs a password", _PASSWORD_STEPS, True))
      for error_text in ("this pdf is password-protected", "password-protected. remove the password in office")),
    ("password-protected", Failure("Needs a password. Add a copy without one.", "This file needs a password", (
        "Open it in its own program and save a copy without the password.", "Add that copy."), True)),
    ("protected by drm", Failure("Protected by DRM. The app cannot read it.", "This book is protected", (
        "Only the reading app of its shop can open it. Add a copy without DRM, if you have one.",))),
    ("locked to certain accounts", Failure(
        "Locked to an account, not with a password.", "This file is locked to an account", (
            "Open it in Office with that account and save a copy without the protection.", "Add that copy."))),
    ("not there any more", _FILE_GONE), ("filenotfounderror", _FILE_GONE),
    ("in onedrive", Failure("Windows could not read it. Check the drive.", "Windows could not read this file", (
        "Is it in OneDrive, on a network or on a USB drive? Check the connection, then press Try again.",
        "Still nothing? Copy it to this computer and add the copy."))),
    ("the disk is full", Failure("The disk is full. Free some space first.", "The disk is full", (
        "Free some space on the drive of your Windows user folder.", _TRY_AGAIN_STEP))),
    ("cannot write temporary files", Failure(
        "The app cannot write its temporary files.", "The app has no place to work", (
            "Windows must let the app write in the TEMP folder of your user.", _TRY_AGAIN_STEP))),
    ("part of this app is missing", Failure("A part of this app is missing.", "A part of this app is missing", (
        "Extract the downloaded zip again.", "Start the app from the new folder."))),
    ("converter could not be started", Failure("The converter could not be started.", "The converter could not start", (
        "Close other programs, and allow this app in the virus scanner.", _TRY_AGAIN_STEP))),
    ("more memory than the app may use on", _TOO_LARGE), ("memoryerror", _TOO_LARGE),
    ("nothing of this file was finished", _TIMED_OUT), ("conversiontimedout", _TIMED_OUT),
    ("size limit", Failure("Larger than the app takes. Split it.", "This file is too large", _SPLIT_STEPS)),
    ("unpacks to more data", Failure(
        "Unpacks to more data than the app takes.", "This file is too large", _SPLIT_STEPS)),
    ("more text than the app allows", Failure(
        "Holds more text than the app takes. Split it.", "This file is too large", _SPLIT_STEPS)),
    ("answer of the converter was too large", Failure(
        "Its Markdown is too large. Split the file.", "This file is too large", _SPLIT_STEPS)),
    ("missing or too large", Failure(
        "Its Markdown is too large. Split the file.", "This file is too large", _SPLIT_STEPS)),
    ("larger than the app allows", Failure(
        "Holds more than the app takes. Split it.", "This file is too large", _SPLIT_STEPS)),
    ("too many cells", Failure("Has too many cells. Split it.", "This file is too large", (
        "Split it, or delete the rows and columns that are not used.", "Add that copy."))),
    ("picture is too large", Failure("This picture is too large.", "This picture is too large", (
        "Save a smaller copy in a picture program.", "Add that copy."))),
    ("powerpoint 4 or older", Failure("Saved by PowerPoint 4 or older.", "This presentation is too old", (
        "Open it in a newer PowerPoint and save it as .pptx.", "Add that copy."))),
    ("pre-release excel", Failure("Saved in an early test format of Excel.", "This workbook has an old format", (
        "Open it in Excel and save it as Excel Workbook (.xlsx).", "Add that copy."))),
    ("text in pictures", Failure("A picture. This version does not read it.", "This file is a picture", (
        "This version of the app does not read the text in pictures. Remove it from the list.",))),
)
_LIMIT_PATTERN = re.compile(r"has more than ([\d,]+) (table cells|cells|pages)")
_BLOCKED_PATTERN = re.compile(  # Windows errors 5, 32 and 33: no access, open in another program, locked
    r"cannot be opened\. Close it|PermissionError|Permission denied|WinError (?:5|32|33)\b", re.I)
_USUAL_PROGRAM_BY_KIND = {"Excel": "Excel", "Word": "Word", "PowerPoint": "PowerPoint", "PDF": "the PDF reader"}
_DISK_FULL_ERRNOS = (28, 122)  # ENOSPC, and EDQUOT of Linux: the quota of the user is used up
_DISK_FULL_WINDOWS_ERRORS = (39, 112)  # ERROR_HANDLE_DISK_FULL, ERROR_DISK_FULL


def explain_failure(error: str | None, name: str = "") -> Failure:
    """The reason in plain words. An error that nobody foresaw becomes "could not be read"; its text is in Details."""
    error_text = error or ""
    if is_cancelled(error_text):
        return _CANCELLED
    if _BLOCKED_PATTERN.search(error_text):
        return _explain_blocked_file(name)
    if limit := _LIMIT_PATTERN.search(error_text):
        return Failure(f"More than {limit[1]} {limit[2]}. Split it.", "This file is too large", _SPLIT_STEPS)
    lower_error_text = error_text.lower()
    return next((failure for part, failure in _FAILURE_BY_ERROR_TEXT if part in lower_error_text), _UNREADABLE)


def _explain_blocked_file(name: str) -> Failure:
    kind = _KIND_BY_EXTENSION.get(Path(name).suffix.lower(), "")
    usual_program = f", usually {_USUAL_PROGRAM_BY_KIND[kind]}" if kind in _USUAL_PROGRAM_BY_KIND else ""
    return Failure("Windows blocks this file. Close it in other programs.", "Windows blocks this file", (
        f"Close {one_line(Path(name).name) or 'it'} in other programs{usual_program}.",
        "Press Try again. Still blocked? Copy it to another folder."))


def can_take_password(error: str | None) -> bool:
    """Whether the list has a field for the password of this file: the app opens locked PDF and Office files."""
    return explain_failure(error).steps == _PASSWORD_STEPS


def is_cancelled(error: str | None) -> bool:
    """Whether the user stopped this file."""
    return bool(error) and error.startswith(("Cancelled", "ConversionCancelled"))


def plain_error_text(error: str | None, name: str = "") -> str:
    """What happened and what to do next in one paragraph, for a tool tip."""
    failure = explain_failure(error, name)
    return " ".join((failure.row, *failure.steps))


def save_failure_message(error: OSError, folder: str | Path) -> tuple[str, str]:
    """Why a file was not saved: the line for its row, and the sentence for the strip."""
    folder_text = str(folder)
    drive = folder_text[:2] if folder_text[1:2] == ":" else "the drive"
    windows_error = getattr(error, "winerror", None)
    if error.errno in _DISK_FULL_ERRNOS or windows_error in _DISK_FULL_WINDOWS_ERRORS:
        return (f"No room left on {drive}. Choose another folder.",
                f"There is no room left on {drive}. Choose another folder, then save again.")
    if isinstance(error, PermissionError) and error.filename2:
        # An error with two names comes from replacing a file: only the old file is in the way.
        text = "Windows blocks the old file. Close it in other programs"
        return f"{text}.", f"{text}, or choose another folder."
    if isinstance(error, PermissionError):
        return ("Writing there is not allowed. Choose another folder.",
                "Windows does not allow writing there. Choose another folder, then save again.")
    if isinstance(error, FileNotFoundError):
        return ("The folder is not there any more. Choose another one.",
                "The folder is not there any more. Choose another one, then save again.")
    return ("The folder did not take it. Choose another folder.",
            "The folder did not take the files. Choose another one, then save again.")


# ---- questions and the result


def unsaved_text(files: int) -> str:
    """ "6 converted files are not saved yet." """
    return f"{count_text(files, 'converted file')} {'is' if files == 1 else 'are'} not saved yet."


def places_to_check_text(notes: int, name: str = "") -> str:
    """ "Annual report 2025.pdf has 2 places worth a look." """
    return f"{one_line(name) or 'This file'} has {count_text(notes, 'place')} worth a look."
