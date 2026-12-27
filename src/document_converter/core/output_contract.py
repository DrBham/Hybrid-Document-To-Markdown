"""Shared validation applied to every converter result."""

from __future__ import annotations

from dataclasses import replace
from pathlib import Path
import re

from .models import TOO_LARGE, ConversionResult, UnsupportedSource
from .serialization import escape_behind_addresses, outside_fences, still_formulas


_INTERNAL_PLACEHOLDER = re.compile(
    r"(?:HYBRIDIMAGE|HYBRIDPAGE|PRESERVEDTABLE|PRESERVED|"
    r"OFFICEBLOCK|OFFICEREFERENCE|EMBEDDEDPART)[A-F0-9]{32}"
)
_CONTROL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_MOST_WARNINGS = 200


def finalize_result(
    source: Path,
    result: ConversionResult,
    *,
    max_output_bytes: int,
) -> ConversionResult:
    """Validate and canonicalize the public result contract.

    Converters use private placeholders while building Markdown; one that is
    left over costs a warning, not the document.  Source identity and format are verified so
    a parser cannot silently return a result for a different document type.
    """

    if not isinstance(result, ConversionResult):
        raise TypeError("Converter must return ConversionResult")

    source = Path(source)
    expected_format = source.suffix.lower().lstrip(".")
    if Path(result.source_path).resolve() != source.resolve():
        raise ValueError("Converter returned a different source_path")
    if result.source_format.lower().lstrip(".") != expected_format:
        raise ValueError("Converter returned a mismatched source_format")
    if not isinstance(result.markdown, str):
        raise TypeError("Converter markdown must be text")
    source_warnings = tuple(result.warnings)
    if _CONTROL.search(result.markdown):
        # They break Markdown tools; one stray byte must not fail the whole file.
        # These two keep words apart, and a space keeps "<" and "img" apart, which nobody escaped as a tag.
        text = re.sub(r"[\x0b\x0c]|(?<=[<\]&\\`~!])" + _CONTROL.pattern + "+", " ", result.markdown)
        result = replace(result, markdown=_CONTROL.sub("", text))
        source_warnings += ("NUL and other control characters in the source were removed.",)
    if _INTERNAL_PLACEHOLDER.search(result.markdown):  # our mistake, or a document that holds such a word itself
        source_warnings += ("A long code in capital letters and digits stands in the text. Something of the document may be "
                            "missing there: compare that place with the original.",)
    result = replace(result, markdown=outside_fences(still_formulas(result.markdown), escape_behind_addresses))

    try:
        encoded = result.markdown.encode("utf-8")
    except UnicodeEncodeError:  # half of a surrogate pair, from a source that was cut
        text = result.markdown.encode("utf-16-le", "surrogatepass").decode("utf-16-le", "replace")
        result, encoded = replace(result, markdown=text), text.encode("utf-8")
        source_warnings += ("Broken characters in the source were replaced by \ufffd.",)
    if len(encoded) > max_output_bytes:
        raise UnsupportedSource(TOO_LARGE)

    warnings: dict[str, None] = {}  # keeps the order, finds repetitions at once
    for warning in source_warnings:
        if not isinstance(warning, str):
            raise TypeError("Converter warnings must be text")
        warnings[" ".join(warning.split())] = None
    warnings.pop("", None)
    shown = list(warnings)[:_MOST_WARNINGS]
    if len(warnings) > len(shown):
        shown.append(f"{len(warnings) - len(shown)} more notes about this file are not shown.")

    return replace(
        result,
        source_path=source,
        source_format=expected_format,
        warnings=tuple(shown),
    )
