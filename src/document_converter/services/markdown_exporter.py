"""Save Markdown files: completely or not at all, and never over a file the user did not agree to lose."""
from contextlib import contextmanager
import os
from pathlib import Path
from secrets import token_hex

from .machine import reachable


@contextmanager
def new_file(output_path, overwrite=False):
    """A binary file that gets its name when it is complete; an OSError says what the user can do."""
    target = reachable(output_path)
    if target.exists() and not overwrite:
        raise FileExistsError(f"Output file already exists: {output_path}")
    # Not tempfile: in a folder without write permission it tries two billion names.
    temporary = target.with_name(f".markdown-{token_hex(6)}.tmp")
    try:
        with open(temporary, "xb") as file:
            yield file
            file.flush()
            os.fsync(file.fileno())
        if overwrite:
            os.replace(temporary, target)
        elif os.name == "nt":
            os.rename(temporary, target)  # fails when the name is taken, and needs no hard links as USB drives lack them
        else:
            os.link(temporary, target)
    except FileExistsError:
        raise
    except OSError as exc:
        if exc.errno == 28:  # ENOSPC
            message = "The disk is full. Free some space there or choose another folder."
        elif isinstance(exc, PermissionError):
            message = ("Windows does not allow to write this file. Close it in other programs, or choose a folder of "
                       "your own, such as Documents.")
        elif isinstance(exc, FileNotFoundError):
            message = "The folder is not there any more. Choose it again."
        else:
            message = f"Windows could not write the file ({exc.strerror}). Choose another folder."
        raise type(exc)(message) from exc
    finally:
        try:
            temporary.unlink(missing_ok=True)
        except OSError:
            pass  # the drive is gone, or a scanner holds the file


class MarkdownExporter:
    """Export Markdown content with overwrite protection."""

    def export(
        self,
        markdown: str,
        output_path: Path,
        overwrite: bool = False,
    ) -> Path:
        if output_path.suffix.lower() != ".md":
            raise ValueError(
                "Output file must have a .md extension"
            )

        with new_file(output_path, overwrite) as file:
            file.write(markdown.encode("utf-8"))

        return output_path
