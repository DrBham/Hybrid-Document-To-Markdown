"""Source-preserving paths for text and structured data."""
import csv
import io
import json
import re
from datetime import date, datetime, time
from pathlib import Path

from ..core.encoding import decode_text
from ..core.models import ConversionResult
from ..core.options import ConversionOptions
from ..core.serialization import fenced, metadata_section, table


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
            for row in csv.reader(io.StringIO(text, newline=""), delimiter=delimiter, strict=True):
                count += max(1, len(row))
                if count > self.options.max_cells:
                    raise ValueError("CSV exceeds max_cells")
                rows.append(row)
            markdown = table(rows)
            # Raw source makes quoting, whitespace, and multiline fields recoverable.
            markdown += "\n## Original CSV\n\n" + fenced(text, "csv")
        else:
            markdown = text
            if self.options.text_mode == "prose":
                paragraphs = re.split(r"\n[ \t]*\n", text.replace("\r\n", "\n").replace("\r", "\n"))
                markdown = "\n\n".join(" ".join(line.strip() for line in paragraph.splitlines()) for paragraph in paragraphs if paragraph.strip())
                warnings += ("Explicit prose mode normalizes whitespace; use preserve mode for code, logs and exact formatting.",)
        if decode_warning:
            warnings += (decode_warning,)
        if suffix == ".json":
            try:
                json.loads(text)
            except ValueError:
                warnings += ("The JSON is not valid; its text was kept unchanged.",)
        if not text.strip():
            warnings += ("The source file has no text.",)
        return ConversionResult(source, suffix[1:], markdown, warnings)

    def _xlsx(self, source):
        from openpyxl import load_workbook
        from .office_structure import worksheet_values, worksheet_images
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
                count += sheet.max_row * sheet.max_column
                if count > self.options.max_cells:
                    raise ValueError("Workbook exceeds max_cells; narrow the source data range")
                rows, metadata = [], []
                # Read the cached worksheet once. Random access on a read-only
                # sheet reparses XML for every formula and becomes quadratic.
                cached_rows = cached[sheet.title].iter_rows(
                    min_row=1, max_row=sheet.max_row, min_col=1,
                    max_col=sheet.max_column, values_only=True,
                )
                for row in sheet.iter_rows():
                    cached_row = next(cached_rows, ())
                    values = []
                    if row and row[0].row in hidden_rows:
                        continue
                    for column_index, cell in enumerate(row):
                        if column_index + 1 in hidden_columns:
                            continue
                        value = cell.value
                        display = "" if value is None else (value.isoformat() if isinstance(value, (date, datetime, time)) else str(value))
                        values.append(display)
                        if value is not None:
                            record = {"cell": cell.coordinate, "type": cell.data_type, "value": value,
                                      "number_format": cell.number_format}
                            record.update(raw_values.get(sheet.title, {}).get(cell.coordinate, {}))
                            if cell.data_type == "n" and record.get("xml_value") is not None:
                                values[-1] = record["xml_value"]
                            if cell.hyperlink:
                                record["hyperlink"] = cell.hyperlink.target
                            if cell.data_type == "f":
                                record["cached_value"] = cached_row[column_index] if column_index < len(cached_row) else None
                                if self.options.spreadsheet_view == "cached":
                                    cached_value = record["cached_value"]
                                    values[-1] = "[cache unavailable]" if cached_value is None else str(cached_value)
                                warnings.append("Formula caches may be absent or stale; formulas were not recalculated.")
                            metadata.append(record)
                    rows.append(values)
                sections.append("## " + sheet.title.replace("\n", " ") + "\n\n" + table(rows))
                for part, location, alt, data in source_images.get(sheet.title, []):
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
