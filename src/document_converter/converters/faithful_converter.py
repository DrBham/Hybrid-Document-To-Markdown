"""Source-preserving paths for text and structured data."""
import csv
import io
import json
import re
from datetime import date, datetime, time
from pathlib import Path

from ..core.encoding import decode_text
from ..core.models import ConversionResult, UnsupportedSource
from ..core.options import ConversionOptions
from ..core.serialization import TAG_LIKE, escape_inline, escape_tags_outside_fences, fenced, markdown_link, metadata_section, note_lists, table


class FaithfulConverter:
    def __init__(self, options: ConversionOptions):
        self.options = options

    def convert(self, source: Path) -> ConversionResult:
        suffix = source.suffix.lower()
        if suffix == ".xlsx":
            return self._xlsx(source)
        text, decode_warning = decode_text(source.read_bytes(), self.options.encoding)
        warnings = ()
        if suffix in {".json", ".xml"}:
            markdown = fenced(text, suffix[1:])
        elif suffix == ".csv":
            delimiter = self.options.csv_delimiter
            if delimiter is None:
                try:
                    delimiter = csv.Sniffer().sniff(text[:65536], delimiters=",;\t|").delimiter
                except csv.Error:
                    candidates = []
                    for candidate in ",;\t|":
                        try:
                            sample = list(csv.reader(io.StringIO(text[:65536], newline=""), delimiter=candidate, strict=True))
                        except csv.Error:
                            continue
                        if len(sample) > 1 and len(sample[0]) > 1 and all(len(row) == len(sample[0]) for row in sample):
                            candidates.append(candidate)
                    delimiter = candidates[0] if len(candidates) == 1 else ","
                    if len(candidates) != 1:
                        warnings += ("CSV delimiter could not be inferred; comma was used. Set csv_delimiter explicitly if needed.",)
            rows = []
            count = 0
            try:
                for row in csv.reader(io.StringIO(text, newline=""), delimiter=delimiter, strict=True):
                    count += max(1, len(row))
                    if count > self.options.max_cells:
                        raise ValueError("CSV exceeds max_cells")
                    rows.append(row)
            except csv.Error:
                markdown = fenced(text, "csv")
                warnings += ("The CSV is malformed (for example an unclosed quote); its text was kept unchanged.",)
            else:
                markdown = table(rows)
                # Raw source makes quoting, whitespace, and multiline fields recoverable.
                markdown += "\n## Original CSV\n\n" + fenced(text, "csv")
        else:
            markdown = text
            # Text is kept exactly; an unclosed fence would render the rest as code.
            if len(re.findall(r"^ {0,3}(?:```|~~~)", text, re.M)) % 2:
                warnings += ("The text has an unclosed ``` or ~~~ line; Markdown viewers show everything after it as code.",)
            if self.options.text_mode == "prose":
                paragraphs = re.split(r"\n[ \t]*\n", text.replace("\r\n", "\n").replace("\r", "\n"))
                markdown = "\n\n".join(" ".join(line.strip() for line in paragraph.splitlines()) for paragraph in paragraphs if paragraph.strip())
                warnings += ("Explicit prose mode normalizes whitespace; use preserve mode for code, logs and exact formatting.",)
            escaped = escape_tags_outside_fences(markdown)
            if escaped != markdown:
                markdown = escaped
                warnings += ("HTML-like tags in the text were escaped (\\<) so Markdown viewers show them as text.",)
        if decode_warning:
            warnings += (decode_warning,)
        if suffix == ".json":
            try:
                json.loads(text)
            except ValueError:
                warnings += ("The JSON is not valid; its text was kept unchanged.",)
            except RecursionError:
                warnings += ("The JSON nests too deeply to validate; its text was kept unchanged.",)
        if not text.strip():
            warnings += ("The source file has no text.",)
        return ConversionResult(source, suffix[1:], markdown, warnings)

    def _xlsx(self, source):
        from openpyxl import load_workbook
        from .office_structure import parse_xml, worksheet_values, worksheet_images
        from zipfile import ZipFile
        with ZipFile(source) as archive:
            names = archive.namelist()
            root = parse_xml(archive.read("xl/workbook.xml")).tag if "xl/workbook.xml" in names else ""
        if root and root != "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}workbook":
            # openpyxl would read such a workbook as empty sheets, silently.
            raise UnsupportedSource("This workbook uses Strict Open XML or a pre-release Excel format; "
                             "save it in Excel as 'Excel Workbook (.xlsx)' and convert again.")
        raw_values = worksheet_values(source)
        # Real cells are a lower bound of the grid checked below; fail before
        # openpyxl loads the workbook twice, which costs far more memory and time.
        # shortcut: hidden sheets count here too; check sheet state if that rejects real files.
        wanted = [values for name, values in raw_values.items() if not self.options.sheets or name in self.options.sheets]
        if sum(map(len, wanted)) > self.options.max_cells:
            raise ValueError("Workbook exceeds max_cells; narrow the source data range")
        source_images = worksheet_images(source, self.options.sheets)
        from ..embedded_media.placement import ImageCollector
        from ..embedded_media.converter import MIME_TYPES
        images = ImageCollector()
        formulas = load_workbook(source, data_only=False, read_only=False)
        cached = None
        warnings = []
        sections = []
        count = 0
        try:
            cached = load_workbook(source, data_only=True, read_only=True)
            missing = set(self.options.sheets) - set(formulas.sheetnames)
            if missing:
                raise ValueError("Requested worksheet is missing: " + ", ".join(sorted(missing)))
            for sheet in formulas:
                if self.options.sheets and sheet.title not in self.options.sheets:
                    continue
                keep_hidden = self.options.include_hidden or sheet.title in self.options.sheets
                if sheet.sheet_state != "visible" and not keep_hidden:
                    warnings.append(f"Hidden worksheet skipped: {sheet.title}")
                    continue
                hidden_rows = set() if self.options.include_hidden else {
                    index for index, dimension in sheet.row_dimensions.items() if dimension.hidden
                }
                hidden_columns = set() if self.options.include_hidden else {
                    index
                    for dimension in sheet.column_dimensions.values() if dimension.hidden
                    for index in range(dimension.min or 1, (dimension.max or dimension.min or 1) + 1)
                }
                if hidden_rows or hidden_columns:
                    warnings.append(f"Hidden rows or columns skipped in worksheet: {sheet.title}")
                rows, metadata, links, comments = [], [], [], []
                sheet_raw = raw_values.get(sheet.title, {})

                def display(cell, cached_value):
                    value = cell.value
                    if (isinstance(value, datetime) and value.time() == time() and not value.tzinfo
                            and not re.search(r"[hs]", str(cell.number_format).replace("General", ""), re.I)):
                        value = value.date()  # a date-only cell; T00:00:00 is not in the source
                    if cell.hyperlink is not None:
                        target = cell.hyperlink.target or ""
                        label = "" if value is None else str(value)
                        links.append(f"{cell.coordinate}: " + (markdown_link(label, target) if target and markdown_link(label, target)
                                     else escape_inline(" ".join(filter(None, (label, target, cell.hyperlink.location))))))
                    if cell.comment is not None and cell.comment.text.strip():
                        author = f" ({escape_inline(cell.comment.author)})" if cell.comment.author else ""
                        comments.append(f"{cell.coordinate}{author}: {escape_inline(cell.comment.text)}")
                    shown = "" if value is None else (value.isoformat() if isinstance(value, (date, datetime, time)) else str(value))
                    if value is None:
                        return shown
                    record = {"cell": cell.coordinate, "type": cell.data_type, "value": value,
                              "number_format": cell.number_format}
                    record.update(sheet_raw.get(cell.coordinate, {}))
                    if cell.data_type == "n" and record.get("xml_value") is not None:
                        shown = record["xml_value"]
                    if cell.hyperlink:
                        record["hyperlink"] = cell.hyperlink.target
                    if cell.data_type == "f":
                        record["cached_value"] = cached_value
                        cached_text = None if cached_value is None else (
                            cached_value.isoformat() if isinstance(cached_value, (date, datetime, time)) else str(cached_value))
                        if self.options.spreadsheet_view == "cached":
                            shown = "[cache unavailable]" if cached_text is None else cached_text
                        elif cached_text is not None:
                            shown = f"{shown} → {cached_text}"  # keep the result Excel last showed
                        warnings.append("Formula caches may be absent or stale; formulas were not recalculated.")
                    metadata.append(record)
                    return shown

                grid = sheet.max_row * sheet.max_column
                if count + grid <= self.options.max_cells:
                    count += grid
                    # Read the cached worksheet once. Random access on a read-only
                    # sheet reparses XML for every formula and becomes quadratic.
                    cached_rows = cached[sheet.title].iter_rows(
                        min_row=1, max_row=sheet.max_row, min_col=1,
                        max_col=sheet.max_column, values_only=True,
                    )
                    for row in sheet.iter_rows():
                        cached_row = next(cached_rows, ())
                        if row and row[0].row in hidden_rows:
                            continue
                        rows.append([
                            display(cell, cached_row[index] if index < len(cached_row) else None)
                            for index, cell in enumerate(row) if index + 1 not in hidden_columns
                        ])
                else:
                    # A few cells far apart (e.g. A1 and XFD1048576) make an empty grid
                    # too large for a table; list the cells that hold data instead.
                    # shortcut: reads openpyxl's private _cells; switch if openpyxl drops it.
                    cells = sorted(sheet._cells.values(), key=lambda cell: (cell.row, cell.column))
                    count += len(cells)
                    if count > self.options.max_cells:
                        raise ValueError("Workbook exceeds max_cells; narrow the source data range")
                    rows.append(["Cell", "Value"])
                    for cell in cells:
                        if cell.value is None or cell.row in hidden_rows or cell.column in hidden_columns:
                            continue
                        rows.append([cell.coordinate, display(cell, sheet_raw.get(cell.coordinate, {}).get("xml_value"))])
                    warnings.append(f"Worksheet {sheet.title} is sparse over a large range; its cells are listed instead of a grid.")
                sections.append("## " + TAG_LIKE.sub(r"\\<", sheet.title.replace("\n", " ")) + "\n\n" + table(rows))
                notes = note_lists((("Links", links), ("Comments", comments)))
                if notes:
                    sections.append(notes + "\n")
                for part, location, alt, data in source_images.get(sheet.title, []):
                    if data is None:
                        sections.append(f"Chart anchored at {location}" + (f": {escape_inline(alt)}" if alt else "") + "\n")
                        continue
                    mime = MIME_TYPES.get(Path(part).suffix.lower(), "application/octet-stream")
                    sections.append(f"Image anchored at {location}:\n\n" + images.add(data, mime, f"{sheet.title} — {location}" + (f": {alt}" if alt else "")))
                if self.options.metadata_mode == "embedded":
                    sections.append(metadata_section(
                        f"Cell metadata — {sheet.title}",
                        fenced(json.dumps({
                            "sheet": sheet.title,
                            "merged_ranges": [str(r) for r in sheet.merged_cells.ranges],
                            "cells": metadata,
                        }, ensure_ascii=False, indent=2, default=str), "json"),
                        "spreadsheet-cells",
                    ))
        finally:
            formulas.close()
            if cached is not None:
                cached.close()
        return ConversionResult(source, "xlsx", "\n".join(sections), tuple(dict.fromkeys(warnings)), inline_images=tuple(images.images))
