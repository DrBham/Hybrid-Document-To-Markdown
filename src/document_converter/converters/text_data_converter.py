"""Source-preserving paths for text and structured data."""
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


def guess_delimiter(text: str) -> tuple[str, bool]:
    """Return ``(delimiter, certain)``: the one that splits most rows into the same number of cells."""
    sample = text[:65536]
    if len(sample) < len(text):
        sample = sample.rpartition("\n")[0] or sample

    def split(delimiter, sample):
        rows = [len(row) for row in csv.reader(io.StringIO(sample, newline=""), delimiter=delimiter) if any(row)]
        width, count = next(iter(Counter(width for width in rows if width > 1).most_common(1)), (1, 0))
        return count / max(1, len(rows)), width, delimiter

    found = [split(delimiter, sample) for delimiter in ";\t|"]
    if any(share >= 0.9 for share, _, _ in found):
        sample = re.sub(r"(?<=\d),(?=\d)", ".", sample)  # decimal commas are not separators here
    found.append(split(",", sample))
    best = max(share for share, _, _ in found)
    if best < 0.5:
        for delimiter in "^~":  # rare, so every row must have the same three or more cells
            share, width, _ = split(delimiter, sample)
            if share == 1 and width > 2 and sample.count(delimiter) >= 2 * (width - 1):
                return delimiter, True
        return ",", best == 0  # no separator at all: a single column
    close = [candidate for candidate in found if candidate[0] >= best * 0.9]
    width = max(candidate[1] for candidate in close)
    widest = [candidate[2] for candidate in close if candidate[1] == width]
    return widest[0], len(widest) == 1


class TextDataConverter:
    def __init__(self, options: ConversionOptions):
        self.options = options

    def convert(self, source: Path) -> ConversionResult:
        suffix = source.suffix.lower()
        if suffix == ".xlsx":
            from .worksheets import workbook_to_markdown
            return workbook_to_markdown(source, self.options)
        data = source.read_bytes()
        text, decode_warning = decode_text(data, self.options.encoding,
                                           declared_encoding(data, XML_ENCODING_PATTERN) if suffix == ".xml" else None)
        warnings = ()
        if suffix in {".json", ".xml"}:
            markdown = code_fence(text, suffix[1:])
        elif suffix in {".csv", ".tsv"}:
            markdown, warnings = self._csv(text, "\t" if suffix == ".tsv" and "\t" in text else None)
        elif self.options.text_mode == "readable" and (delimiter := plain_text.find_table_delimiter(text)):
            markdown, warnings = self._csv(text, delimiter)
        else:
            markdown = text
            # Text is kept exactly; an unclosed fence would render the rest as code.
            if len(re.findall(r"^ {0,3}(?:```|~~~)", text, re.M)) % 2:
                warnings += ("The text has an unclosed ``` or ~~~ line; Markdown viewers show everything after it as code.",)
            if self.options.text_mode == "readable":
                markdown = plain_text.to_readable_markdown(text)
            elif self.options.text_mode == "prose":
                paragraphs = re.split(r"\n[ \t]*\n", text.replace("\r\n", "\n").replace("\r", "\n"))
                markdown = "\n\n".join(" ".join(line.strip() for line in paragraph.splitlines()) for paragraph in paragraphs if paragraph.strip())
                warnings += ("Explicit prose mode normalizes whitespace; use preserve mode for code, logs and exact formatting.",)
            escaped = escape_active_content(markdown)
            if escaped != markdown:
                markdown = escaped
                warnings += ("HTML-like tags, unsafe links and pictures in the text were escaped (\\) so Markdown viewers do not run or load them.",)
        if decode_warning:
            warnings += (decode_warning,)
        if suffix == ".json":
            try:
                json.loads(text)
            except ValueError:
                try:
                    lines = [json.loads(line) for line in text.splitlines() if line.strip()]
                except ValueError:
                    lines = []
                if len(lines) < 2:  # otherwise JSON Lines: one valid value per line
                    warnings += ("The JSON is not valid; its text was kept unchanged.",)
            except (RecursionError, MemoryError):
                warnings += ("The JSON nests too deeply or is too large to validate; its text was kept unchanged.",)
        if not text.strip() or not markdown.strip():
            warnings += ("The source file has no text.",)
        return ConversionResult(source, suffix[1:], markdown, warnings)

    def _csv(self, text, delimiter=None):
        warnings, body = (), text
        delimiter = self.options.csv_delimiter or delimiter
        directive = re.match(r"sep=([^\r\n])\r?\n", text, re.I)
        if directive:  # an instruction to Excel, not data
            delimiter, body = delimiter or directive[1], text[directive.end():]
            warnings += ("The Excel separator line (sep=) was used to read the CSV and left out.",)
        # The default limit of 131072 characters per cell would reject long texts.
        csv.field_size_limit(max(csv.field_size_limit(), len(text)))
        if delimiter is None:
            delimiter, certain = guess_delimiter(body)
            if not certain:
                warnings += (f"CSV delimiter is ambiguous; {'comma' if delimiter == ',' else repr(delimiter)} was used. "
                             "Check the columns.",)
        # 'a, "b, c"' needs the space skipped, or the quotes become part of the cells.
        mark = re.escape(delimiter)
        spaced = re.search(rf'{mark} +"(?!")[^"\r\n]*"(?:{mark}|\r|\n|$)', body) is not None
        misplaced = False
        # Some exports write a quote inside a cell as \" and not as "".
        doubled = re.sub(r'\\(["\\])', lambda match: '""' if match[1] == '"' else match[0], body)
        for strict, content in ((True, body), (True, doubled), (False, body)) if doubled != body else ((True, body), (False, body)):
            rows, count, widest = [], 0, 0
            try:
                for row in csv.reader(io.StringIO(content, newline=""), delimiter=delimiter, strict=strict, skipinitialspace=spaced):
                    count += max(1, len(row))
                    if count > self.options.max_sheet_cells:
                        return code_fence(text, "csv"), warnings + (
                            f"The CSV has more than {self.options.max_sheet_cells:,} cells; its text was kept without a Markdown table.",)
                    rows.append(row)
                    widest = max(widest, len(row))
                    if widest * len(rows) > self.options.max_cells * 8:  # one long row makes every other row as wide
                        raise csv.Error
                    if len(rows) % 20000 == 0:
                        progress.still_working()
            except csv.Error as exc:
                # Text after a closing quote is harmless; an unclosed quote swallows the lines below it.
                misplaced = misplaced or "end of data" not in str(exc)
                continue
            if strict:
                break
            if misplaced and not any("\n" in cell or "\r" in cell for row in rows for cell in row):
                warnings += ("Some quotes in the CSV are misplaced; check the cells that had them.",)
                break
        else:
            return code_fence(text, "csv"), warnings + (
                "The CSV is malformed (for example an unclosed quote or rows of very different length); its text was kept unchanged.",)
        rows = [[re.sub(r'^="([^"]*)"$', r"\1", cell.strip()) for cell in row] for row in rows]  # ="00123" is how exports keep zeros
        # Rows and trailing columns without any value carry nothing; exports add them by the hundred.
        rows = [row for row in rows if any(row)]
        # Comments of the program that wrote the file; "#" also heads a column of numbers.
        usual = Counter(map(len, rows)).most_common(1)[0][0] if rows else 0
        comments = 0
        while comments < len(rows) and rows[comments][0].startswith("#") and len(rows[comments]) != usual:
            comments += 1
        remarks, rows = [(delimiter + " ").join(row) if delimiter == "," else " ".join(row) for row in rows[:comments]], rows[comments:]
        width = max((index for row in rows for index, cell in enumerate(row, 1) if cell), default=0)
        rows = [row[:width] for row in rows]
        # Report titles above the real header would otherwise become the header.
        filled = [sum(map(bool, row)) for row in rows]
        start = next((index for index, cells in enumerate(filled) if cells > 1), 0)
        if any(len(row) > 1 and width < 3 for row in rows[:start]):
            start = 0  # "name," above "Ani,12" is a header with a blank cell
        titles = remarks + ["".join(row) for row in rows[:start]]
        markdown = "".join(escape_line_start(single_line_text(title)) + "\n\n" for title in titles) + pipe_table(rows[start:])
        if self.options.metadata_mode == "embedded":
            # Raw source makes quoting, whitespace, and multiline fields recoverable.
            markdown += "\n## Original CSV\n\n" + code_fence(text, "csv")
        return markdown, warnings
