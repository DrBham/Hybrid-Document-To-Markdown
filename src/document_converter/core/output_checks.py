"""The last step of every conversion: checks and cleans the Markdown and the warnings, whichever reader made them."""

from __future__ import annotations

from dataclasses import replace
from pathlib import Path
import re

from .models import TOO_LARGE_MESSAGE, ConversionResult, UnsupportedSource
from .markdown_escaping import escape_after_bare_addresses, change_outside_code_fences, deactivate_formulas


_INTERNAL_PLACEHOLDER_PATTERN = re.compile(
    r"(?:HYBRIDIMAGE|HYBRIDPAGE|PRESERVEDTABLE|PRESERVED|"
    r"OFFICEBLOCK|OFFICEREFERENCE|EMBEDDEDPART)[A-F0-9]{32}"
)
_CONTROL_CHARACTER_PATTERN = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_MAX_SHOWN_WARNINGS = 200


def _check_source(source: Path, result: ConversionResult) -> None:
    """Refuse a result that belongs to another file or format: that is a mistake of the program."""
    if not isinstance(result, ConversionResult):
        raise TypeError("Converter must return ConversionResult")
    if Path(result.source_path).resolve() != source.resolve():
        raise ValueError("Converter returned a different source_path")
    if result.source_format.lower().lstrip(".") != source.suffix.lower().lstrip("."):
        raise ValueError("Converter returned a mismatched source_format")
    if not isinstance(result.markdown, str):
        raise TypeError("Converter markdown must be text")


def _clean_markdown(markdown: str) -> tuple[str, list[str]]:
    """(the Markdown without what breaks other programs or is unsafe, warnings about what was changed)."""
    warnings = []
    if _CONTROL_CHARACTER_PATTERN.search(markdown):
        # They break Markdown tools; one stray byte must not fail the whole file. Vertical tab and form feed
        # keep words apart. A space keeps "<" and "img" apart, which nobody has escaped as a tag.
        markdown = re.sub(r"[\x0b\x0c]|(?<=[<\]&\\`~!])" + _CONTROL_CHARACTER_PATTERN.pattern + "+", " ", markdown)
        markdown = _CONTROL_CHARACTER_PATTERN.sub("", markdown)
        warnings.append("NUL and other control characters in the source were removed.")
    if _INTERNAL_PLACEHOLDER_PATTERN.search(markdown):  # our mistake, or a document that holds such a word itself
        warnings.append("A long code in capital letters and digits stands in the text. Something of the document may "
                        "be missing there: compare that place with the original.")
    markdown = change_outside_code_fences(deactivate_formulas(markdown), escape_after_bare_addresses)
    try:
        markdown.encode("utf-8")
    except UnicodeEncodeError:  # half of a surrogate pair, from a source that was cut
        markdown = markdown.encode("utf-16-le", "surrogatepass").decode("utf-16-le", "replace")
        warnings.append("Broken characters in the source were replaced by \ufffd.")
    return markdown, warnings


def _unique_warnings(warnings) -> tuple[str, ...]:
    """The warnings in their order, each once and on one line, and not more than a person would read."""
    unique: dict[str, None] = {}  # keeps the order, and finds repetitions at once
    for warning in warnings:
        if not isinstance(warning, str):
            raise TypeError("Converter warnings must be text")
        unique[" ".join(warning.split())] = None
    unique.pop("", None)
    shown = list(unique)[:_MAX_SHOWN_WARNINGS]
    if len(unique) > len(shown):
        shown.append(f"{len(unique) - len(shown)} more notes about this file are not shown.")
    return tuple(shown)


def finalize_result(
    source: Path,
    result: ConversionResult,
    *,
    max_output_bytes: int,
) -> ConversionResult:
    """Check a result, clean it, and give it the path and format of the source.

    Converters use private placeholders while building Markdown; one that is left over costs a warning,
    not the document. Path and format are checked, so that no parser returns the result of another document.
    """
    source = Path(source)
    _check_source(source, result)
    markdown, cleaning_warnings = _clean_markdown(result.markdown)
    if len(markdown.encode("utf-8")) > max_output_bytes:
        raise UnsupportedSource(TOO_LARGE_MESSAGE)
    return replace(
        result,
        markdown=markdown,
        source_path=source,
        source_format=source.suffix.lower().lstrip("."),
        warnings=_unique_warnings((*result.warnings, *cleaning_warnings)),
    )
