
"""What the steps of a conversion hand to each other: results, pictures, outcomes of a batch, and refused files."""
from dataclasses import dataclass
from pathlib import Path
from shutil import rmtree
from weakref import finalize


@dataclass(frozen=True)
class InlineImage:
    """A picture of the document; ``token`` stands in the Markdown where it belongs until it is put there."""

    token: str
    data: bytes
    mime_type: str
    label: str
    html: bool = False


@dataclass(frozen=True)
class PageMediaSlot:
    """A place on a PDF page that waits for the pictures of this page, or of the part of it inside ``bbox``."""

    token: str
    page: int
    bbox: tuple[float, float, float, float] | None = None
    html: bool = False
    # Set for a chart or diagram made of lines: the text that stands nowhere else, "" when the page text has it all.
    drawing_text: str | None = None


@dataclass
class ConversionResult:
    """Represent the result of a document conversion."""

    source_path: Path
    source_format: str
    markdown: str
    warnings: tuple[str, ...] = ()
    inline_images: tuple[InlineImage, ...] = ()
    page_media_slots: tuple[PageMediaSlot, ...] = ()
    replaced_images: frozenset[str] = frozenset()  # SHA-256 of pictures whose content stands in the Markdown instead


class StoredResult:
    """A conversion whose Markdown stays on disk, so that a long batch does not fill the memory."""

    inline_images = page_media_slots = ()

    def __init__(self, source_path: Path, source_format: str, markdown_path: Path, warnings: tuple[str, ...]):
        self.source_path, self.source_format, self.warnings = source_path, source_format, warnings
        self._markdown_path = markdown_path
        # The folder is deleted together with this object, or when the app ends.
        finalize(self, rmtree, markdown_path.parent, ignore_errors=True)

    @property
    def markdown(self) -> str:
        return self._markdown_path.read_bytes().decode("utf-8")


@dataclass(frozen=True)
class FileConversionOutcome:
    """Represent either a successful conversion or a per-file failure."""

    source_path: Path
    result: ConversionResult | StoredResult | None = None
    error: str | None = None

    def __post_init__(self) -> None:
        has_result = self.result is not None
        has_error = self.error is not None

        if has_result == has_error:
            raise ValueError(
                "An outcome must contain either a result or an error"
            )

    @property
    def succeeded(self) -> bool:
        """Return whether this file converted successfully."""

        return self.result is not None


@dataclass(frozen=True)
class BatchConversionResult:
    """Collect independent outcomes from one same-extension batch."""

    extension: str
    outcomes: tuple[FileConversionOutcome, ...]

    @property
    def successful(self) -> tuple[FileConversionOutcome, ...]:
        """Return successful file outcomes."""

        return tuple(outcome for outcome in self.outcomes if outcome.succeeded)

    @property
    def failed(self) -> tuple[FileConversionOutcome, ...]:
        """Return failed file outcomes."""

        return tuple(outcome for outcome in self.outcomes if not outcome.succeeded)


class UnsupportedSource(ValueError):
    """A source the app cannot read; its message never quotes document content, so it can be shown."""


TOO_LARGE_MESSAGE = "The text and pictures of this file are larger than the app allows. Split it into smaller files."
