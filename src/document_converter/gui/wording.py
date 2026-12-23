"""Plain words for counts and for the technical errors of a conversion."""

import re
from html import escape

_ERROR_NAME = re.compile(r"(\w*(?:Error|Exception|UnsupportedSource|TimedOut|Cancelled|BadZipFile)): ")
_REASONS = {
    "FileNotFoundError": "The file is not there any more: it was moved, renamed or deleted. "
                         "Remove it from the list and add it again.",
    "PermissionError": "Windows does not let the app read this file. Close it in other programs, "
                       "or copy it to another folder, then try again.",
    "MemoryError": "This file needs more memory than the app may use. Close other programs and try again, "
                   "or split the file into smaller parts.",
    "ConversionTimedOut": "The app stopped this file because it made no progress for a long time. "
                          "Open it in its own program, save a new copy, then convert that copy.",
}
_UNREADABLE = ("This file could not be read; it may be damaged. Open it in its own program, "
               "save a new copy, then convert that copy.")


def count(number: int, noun: str) -> str:
    return f"{number:,} {noun}{'' if number == 1 else 's'}"


def breakable(text: str) -> str:
    """Let a word longer than a line wrap: a name without spaces made the whole window wider."""
    return re.sub(r"([^\s\\]{0,23}\\|\S{24})(?=\S)", "\\1\u200b", text)


def tip(text: str) -> str:
    """A tool tip that wraps, stays on the screen, and never reads a document's text as HTML."""
    lines = text.split("\n")
    if len(text) < 80 and "<" not in text:
        return text
    if len(lines) > 12:
        lines[11:] = [f"… and {len(lines) - 11:,} more"]
    return f"<qt>{'<br>'.join(escape(breakable(line)) for line in lines)}</qt>"


def was_cancelled(error: str | None) -> bool:
    return bool(error) and error.startswith(("Cancelled", "ConversionCancelled"))


def plain_error(error: str | None) -> str:
    """What happened and what to do next; the technical text stays under Details."""
    text, name = error or "", ""
    while name != "UnsupportedSource" and (match := _ERROR_NAME.match(text)):
        name, text = match[1], text[match.end():]
    if was_cancelled(error):
        return "Stopped before it was finished. Convert again to go on with this file."
    if name in _REASONS:
        return _REASONS[name]
    if not text or text.startswith(("Conversion failed", "Parser process", "Parser returned")):
        return _UNREADABLE
    return text
