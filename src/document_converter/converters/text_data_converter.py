"""Reads .txt, .csv, .tsv, .json and .xml files; the words and values stay as they are in the file."""
import csv
import io
import json
import re
from collections import Counter
from pathlib import Path

from ..core import progress
from ..core.encoding import XML_ENCODING_PATTERN, declared_encoding, decode_text
from ..core.models import ConversionResult
from ..core.options import ConversionOptions
from ..core.markdown_escaping import escape_active_content, escape_line_start, code_fence, single_line_text, pipe_table
from . import plain_text


_SAMPLE_LENGTH = 65536


def guess_delimiter(text: str) -> tuple[str, bool]:
    """Return ``(delimiter, certain)``: the one that splits most rows into the same number of cells."""
    sample = text[:_SAMPLE_LENGTH]
    if len(sample) < len(text):
        sample = sample.rpartition("\n")[0] or sample  # without the row that the sample cuts

    def try_delimiter(delimiter, sample):
        """(share of the rows with the most common width, that width, delimiter)"""
        widths = [len(row) for row in csv.reader(io.StringIO(sample, newline=""), delimiter=delimiter) if any(row)]
        most_common = Counter(width for width in widths if width > 1).most_common(1)
        width, count = most_common[0] if most_common else (1, 0)
        return count / max(1, len(widths)), width, delimiter

    results = [try_delimiter(delimiter, sample) for delimiter in ";\t|"]
    if any(share >= 0.9 for share, _, _ in results):
        sample = re.sub(r"(?<=\d),(?=\d)", ".", sample)  # decimal commas are not separators here
    results.append(try_delimiter(",", sample))
    best_share = max(share for share, _, _ in results)
    if best_share < 0.5:
        for delimiter in "^~":  # rare, so every row must have the same three or more cells
            share, width, _ = try_delimiter(delimiter, sample)
            if share == 1 and width > 2 and sample.count(delimiter) >= 2 * (width - 1):
                return delimiter, True
        return ",", best_share == 0  # no separator at all: a single column
    good_results = [(width, delimiter) for share, width, delimiter in results if share >= best_share * 0.9]
    most_columns = max(width for width, _ in good_results)
    delimiters = [delimiter for width, delimiter in good_results if width == most_columns]
    return delimiters[0], len(delimiters) == 1


class _TooManyCells(Exception):
    pass


class TextDataConverter:
    """Writes text as Markdown text, tables as Markdown tables, and data as a code block."""

    def __init__(self, options: ConversionOptions):
        self.options = options

    def convert(self, source: Path) -> ConversionResult:
        suffix = source.suffix.lower()
        if suffix == ".xlsx":
            from .worksheets import workbook_to_markdown
            return workbook_to_markdown(source, self.options)
        data = source.read_bytes()
        declared = declared_encoding(data, XML_ENCODING_PATTERN) if suffix == ".xml" else None
        text, decode_warning = decode_text(data, self.options.encoding, declared)
        if suffix in {".json", ".xml"}:
            markdown, warnings = code_fence(text, suffix[1:]), []
        elif suffix in {".csv", ".tsv"}:
            markdown, warnings = self._convert_table(text, "\t" if suffix == ".tsv" and "\t" in text else None)
        elif self.options.text_mode == "readable" and (delimiter := plain_text.find_table_delimiter(text)):
            markdown, warnings = self._convert_table(text, delimiter)
        else:
            markdown, warnings = self._convert_plain_text(text)
        if decode_warning:
            warnings.append(decode_warning)
        if suffix == ".json":
            warnings += _check_json(text)
        if not text.strip() or not markdown.strip():
            warnings.append("The source file has no text.")
        return ConversionResult(source, suffix[1:], markdown, tuple(warnings))

    def _convert_plain_text(self, text: str) -> tuple[str, list[str]]:
        markdown, warnings = text, []
        # Text is kept exactly; an unclosed fence would render the rest as code.
        if len(re.findall(r"^ {0,3}(?:```|~~~)", text, re.M)) % 2:
            warnings.append("The text has an unclosed ``` or ~~~ line; Markdown viewers show everything after it as "
                            "code.")
        if self.options.text_mode == "readable":
            markdown = plain_text.to_readable_markdown(text)
        elif self.options.text_mode == "prose":
            paragraphs = re.split(r"\n[ \t]*\n", text.replace("\r\n", "\n").replace("\r", "\n"))
            markdown = "\n\n".join(" ".join(line.strip() for line in paragraph.splitlines())
                                   for paragraph in paragraphs if paragraph.strip())
            warnings.append("Explicit prose mode normalizes whitespace; use preserve mode for code, logs and exact "
                            "formatting.")
        escaped = escape_active_content(markdown)
        if escaped != markdown:
            warnings.append("HTML-like tags, unsafe links and pictures in the text were escaped (\\) so Markdown "
                            "viewers do not run or load them.")
        return escaped, warnings

    def _convert_table(self, text: str, delimiter: str | None) -> tuple[str, list[str]]:
        """The Markdown table of a CSV text; the text itself as a code block when it cannot be read as a table."""
        warnings, body = [], text
        delimiter = self.options.csv_delimiter or delimiter
        separator_line = re.match(r"sep=([^\r\n])\r?\n", text, re.I)
        if separator_line:  # an instruction to Excel, not data
            delimiter, body = delimiter or separator_line[1], text[separator_line.end():]
            warnings.append("The Excel separator line (sep=) was used to read the CSV and left out.")
        if delimiter is None:
            delimiter, is_certain = guess_delimiter(body)
            if not is_certain:
                warnings.append(f"CSV delimiter is ambiguous; {'comma' if delimiter == ',' else repr(delimiter)} was "
                                "used. Check the columns.")
        try:
            rows, has_misplaced_quotes = self._read_rows(body, delimiter)
        except _TooManyCells:
            warnings.append(f"The CSV has more than {self.options.max_sheet_cells:,} cells; its text was kept without "
                            "a Markdown table.")
            return code_fence(text, "csv"), warnings
        if rows is None:
            warnings.append("The CSV is malformed (for example an unclosed quote or rows of very different length); "
                            "its text was kept unchanged.")
            return code_fence(text, "csv"), warnings
        if has_misplaced_quotes:
            warnings.append("Some quotes in the CSV are misplaced; check the cells that had them.")
        titles, rows = _split_titles_from_table(rows, delimiter)
        markdown = "".join(escape_line_start(single_line_text(title)) + "\n\n" for title in titles) + pipe_table(rows)
        if self.options.metadata_mode == "embedded":
            # Raw source makes quoting, whitespace, and multiline fields recoverable.
            markdown += "\n## Original CSV\n\n" + code_fence(text, "csv")
        return markdown, warnings

    def _read_rows(self, text: str, delimiter: str) -> tuple[list[list[str]] | None, bool]:
        """(rows, whether some quotes are misplaced); no rows when the text is no proper table."""
        # The default limit of 131072 characters per cell would reject long texts.
        csv.field_size_limit(max(csv.field_size_limit(), len(text)))
        # 'a, "b, c"' needs the space skipped, or the quotes become part of the cells.
        escaped_delimiter = re.escape(delimiter)
        has_space_before_quotes = re.search(
            rf'{escaped_delimiter} +"(?!")[^"\r\n]*"(?:{escaped_delimiter}|\r|\n|$)', text) is not None
        # Some exports write a quote inside a cell as \" and not as "".
        with_doubled_quotes = re.sub(r'\\(["\\])', lambda match: '""' if match[1] == '"' else match[0], text)
        attempts = [(True, text), (False, text)]  # (whether wrong quotes are an error, text)
        if with_doubled_quotes != text:
            attempts.insert(1, (True, with_doubled_quotes))
        has_misplaced_quotes = False
        for is_strict, content in attempts:
            reader = csv.reader(io.StringIO(content, newline=""), delimiter=delimiter, strict=is_strict,
                                skipinitialspace=has_space_before_quotes)
            try:
                rows = self._collect_rows(reader)
            except csv.Error as exc:
                # Text after a closing quote is harmless; an unclosed quote swallows the lines below it.
                has_misplaced_quotes = has_misplaced_quotes or "end of data" not in str(exc)
                continue
            if is_strict:
                return rows, False
            has_swallowed_lines = any("\n" in cell or "\r" in cell for row in rows for cell in row)
            if has_misplaced_quotes and not has_swallowed_lines:
                return rows, True
        return None, False

    def _collect_rows(self, reader) -> list[list[str]]:
        rows, cell_count, widest = [], 0, 0
        for row in reader:
            cell_count += max(1, len(row))
            if cell_count > self.options.max_sheet_cells:
                raise _TooManyCells
            rows.append(row)
            widest = max(widest, len(row))
            if widest * len(rows) > self.options.max_cells * 8:  # one long row makes every other row as wide
                raise csv.Error
            if len(rows) % 20000 == 0:
                progress.still_working()
        return rows


def _split_titles_from_table(rows: list[list[str]], delimiter: str) -> tuple[list[str], list[list[str]]]:
    """(comments and titles above the table, rows of the table without empty rows and columns)."""
    # Exports write ="00123" to keep the zeros.
    rows = [[re.sub(r'^="([^"]*)"$', r"\1", cell.strip()) for cell in row] for row in rows]
    # Rows and trailing columns without any value carry nothing; exports add them by the hundred.
    rows = [row for row in rows if any(row)]
    # Comments of the program that wrote the file; "#" also heads a column of numbers.
    usual_width = Counter(map(len, rows)).most_common(1)[0][0] if rows else 0
    comment_count = 0
    while (comment_count < len(rows) and rows[comment_count][0].startswith("#")
            and len(rows[comment_count]) != usual_width):
        comment_count += 1
    joiner = ", " if delimiter == "," else " "
    comments, rows = [joiner.join(row) for row in rows[:comment_count]], rows[comment_count:]
    width = max((index for row in rows for index, cell in enumerate(row, 1) if cell), default=0)
    rows = [row[:width] for row in rows]
    # Report titles above the real header would otherwise become the header.
    title_count = next((index for index, row in enumerate(rows) if sum(map(bool, row)) > 1), 0)
    if any(len(row) > 1 and width < 3 for row in rows[:title_count]):
        title_count = 0  # "name," above "Ani,12" is a header with a blank cell
    return comments + ["".join(row) for row in rows[:title_count]], rows[title_count:]


def _check_json(text: str) -> list[str]:
    """Warnings about JSON that is not valid."""
    try:
        json.loads(text)
    except ValueError:
        try:
            values = [json.loads(line) for line in text.splitlines() if line.strip()]
        except ValueError:
            values = []
        if len(values) < 2:  # otherwise JSON Lines: one valid value per line
            return ["The JSON is not valid; its text was kept unchanged."]
    except (RecursionError, MemoryError):
        return ["The JSON nests too deeply or is too large to validate; its text was kept unchanged."]
    return []
