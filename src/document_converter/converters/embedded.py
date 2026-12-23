"""Convert a file that sits inside another file: a sheet in a Word document, a mail attachment."""
from pathlib import Path
from tempfile import TemporaryDirectory
from uuid import uuid4

from ..core import progress
from ..core.models import UnsupportedSource
from ..core.validator import SUPPORTED_FORMATS

MAX_DEPTH = 3
_depth = 0


def part_token():
    """A block of its own in a page: the router puts the finished Markdown there (see router._reader)."""
    return "EMBEDDEDPART" + uuid4().hex.upper()


def part_markdown(data: bytes, name: str, options) -> tuple[str, tuple[str, ...]]:
    """The Markdown and warnings of one embedded file. No Markdown means it was not converted; the warning says why."""
    global _depth
    from ..core.router import ConverterRouter  # the router imports the converters that call this

    suffix = Path(name).suffix.lower()
    if suffix not in SUPPORTED_FORMATS:
        return "", (f"{name}: files of this type are not converted.",)
    if _depth >= MAX_DEPTH:
        return "", (f"{name}: files nested more than {MAX_DEPTH} deep are not converted.",)
    _depth += 1
    try:
        with TemporaryDirectory(prefix="hybrid-part-") as folder, progress.inside_a_part():
            source = Path(folder) / ("part" + suffix)
            source.write_bytes(data)
            result = ConverterRouter(options=options).convert(source)
    except UnsupportedSource as exc:
        return "", (f"{name}: {exc}",)
    except Exception:  # a broken part must not take the document around it down
        return "", (f"{name}: this embedded file could not be converted.",)
    finally:
        _depth -= 1
    return result.markdown.strip(), tuple(f"{name}: {warning}" for warning in result.warnings)
