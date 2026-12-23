"""Source-preserving paths for text and structured data."""
import csv
import io
import json
import re
from collections import Counter
from datetime import date, datetime, time
from pathlib import Path

from ..core import progress
from ..core.encoding import declared_encoding, decode_text
from ..core.models import ConversionResult, UnsupportedSource
from ..core.options import ConversionOptions
from ..core.serialization import escape_active, escape_inline, fenced, markdown_link, metadata_section, note_lists, table, without_path
from . import plain_text

XML_ENCODING = re.compile(rb"^(?:\xef\xbb\xbf)?<\?xml[^>]*?encoding\s*=\s*[\"']([A-Za-z0-9_.:-]+)")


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
        return ",", best == 0  # no separator at all: a single column
    close = [candidate for candidate in found if candidate[0] >= best * 0.9]
    width = max(candidate[1] for candidate in close)
    widest = [candidate[2] for candidate in close if candidate[1] == width]
    return widest[0], len(widest) == 1


def trim_grid(rows):
    """Drop empty rows and columns around the data; formatting alone often stretches a sheet."""
    filled = [index for index, row in enumerate(rows) if any(row)]
    if not filled:
        return []
    rows = rows[filled[0]:filled[-1] + 1]
    columns = {index for row in rows for index, value in enumerate(row) if value}
    first, last = min(columns), max(columns) + 1
    return [row[first:last] for row in rows]


class FaithfulConverter:
    def __init__(self, options: ConversionOptions):
        self.options = options

    def convert(self, source: Path) -> ConversionResult:
        suffix = source.suffix.lower()
        if suffix == ".xlsx":
            return self._xlsx(source)
        data = source.read_bytes()
        text, decode_warning = decode_text(data, self.options.encoding,
                                           declared_encoding(data, XML_ENCODING) if suffix == ".xml" else None)
        warnings = ()
        if suffix in {".json", ".xml"}:
            markdown = fenced(text, suffix[1:])
        elif suffix in {".csv", ".tsv"}:
            markdown, warnings = self._csv(text, "\t" if suffix == ".tsv" else None)
        elif self.options.text_mode == "readable" and (delimiter := plain_text.delimiter(text)):
            markdown, warnings = self._csv(text, delimiter)
        else:
            markdown = text
            # Text is kept exactly; an unclosed fence would render the rest as code.
            if len(re.findall(r"^ {0,3}(?:```|~~~)", text, re.M)) % 2:
                warnings += ("The text has an unclosed ``` or ~~~ line; Markdown viewers show everything after it as code.",)
            if self.options.text_mode == "readable":
                markdown = plain_text.readable(text)
            elif self.options.text_mode == "prose":
                paragraphs = re.split(r"\n[ \t]*\n", text.replace("\r\n", "\n").replace("\r", "\n"))
                markdown = "\n\n".join(" ".join(line.strip() for line in paragraph.splitlines()) for paragraph in paragraphs if paragraph.strip())
                warnings += ("Explicit prose mode normalizes whitespace; use preserve mode for code, logs and exact formatting.",)
            escaped = escape_active(markdown)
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
        if not text.strip():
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
        # '"a", "b"' needs the space skipped, or the quotes become part of the cell.
        spaced = re.search(r'(?<!")"' + re.escape(delimiter) + r' +"(?!")', body) is not None
        rows, count, widest = [], 0, 0
        try:
            for row in csv.reader(io.StringIO(body, newline=""), delimiter=delimiter, strict=True, skipinitialspace=spaced):
                count += max(1, len(row))
                if count > self.options.max_cells:
                    return fenced(text, "csv"), warnings + (
                        f"The CSV has more than {self.options.max_cells:,} cells; its text was kept without a Markdown table.",)
                rows.append(row)
                widest = max(widest, len(row))
                if widest * len(rows) > self.options.max_cells * 8:  # one long row makes every other row as wide
                    raise csv.Error
                if len(rows) % 20000 == 0:
                    progress.alive()
        except csv.Error:
            return fenced(text, "csv"), warnings + (
                "The CSV is malformed (for example an unclosed quote or rows of very different length); its text was kept unchanged.",)
        # Rows and trailing columns without any value carry nothing; exports add them by the hundred.
        rows = [row for row in rows if any(cell.strip() for cell in row)]
        width = max((index for row in rows for index, cell in enumerate(row, 1) if cell.strip()), default=0)
        rows = [row[:width] for row in rows]
        # Report titles above the real header would otherwise become the header.
        filled = [sum(bool(cell.strip()) for cell in row) for row in rows]
        start = next((index for index, cells in enumerate(filled) if cells > 1), 0)
        if any(len(row) > 1 and width < 3 for row in rows[:start]):
            start = 0  # "name," above "Ani,12" is a header with a blank cell
        titles = [escape_inline("".join(row)) for row in rows[:start]]
        markdown = "".join(title + "\n\n" for title in titles) + table(rows[start:])
        if self.options.metadata_mode == "embedded":
            # Raw source makes quoting, whitespace, and multiline fields recoverable.
            markdown += "\n## Original CSV\n\n" + fenced(text, "csv")
        return markdown, warnings

    def _xlsx(self, source):
        from openpyxl import load_workbook
        from openpyxl.utils import get_column_letter
        from .office_structure import number_text, parse_xml, remember_merges, worksheet_values, worksheet_images, worksheet_objects
        from .embedded import Objects, linked_name
        from zipfile import ZipFile
        with ZipFile(source) as archive:
            names = archive.namelist()
            root = parse_xml(archive.read("xl/workbook.xml")).tag if "xl/workbook.xml" in names else ""
        if root and root != "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}workbook":
            # openpyxl would read such a workbook as empty sheets, silently.
            raise UnsupportedSource("This workbook uses a pre-release Excel format; "
                             "save it in Excel as 'Excel Workbook (.xlsx)' and convert again.")
        raw_values = worksheet_values(source, self.options.max_cells, self.options.sheets)
        # Real cells are a lower bound of the grid checked below; fail before
        # openpyxl loads the workbook twice, which costs far more memory and time.
        # shortcut: hidden sheets count here too; check sheet state if that rejects real files.
        wanted = [values for name, values in raw_values.items() if not self.options.sheets or name in self.options.sheets]
        if sum(map(len, wanted)) > self.options.max_cells:
            raise UnsupportedSource(f"This workbook has more than {self.options.max_cells:,} cells. Split it, or delete unused rows and columns.")
        source_images = worksheet_images(source, self.options.sheets)
        from ..embedded_media.placement import ImageCollector
        from ..embedded_media.converter import MIME_TYPES
        from .local_html_converter import REMOTE_PICTURE, url_scheme
        from openpyxl.worksheet._reader import WorksheetReader
        WorksheetReader.bind_merged_cells = remember_merges
        images = ImageCollector()
        objects, sheet_objects = Objects(self.options), worksheet_objects(source, self.options.sheets)
        formulas = load_workbook(source, data_only=False, read_only=False)
        cached = None
        warnings = []
        sections = []
        count = grids = 0
        try:
            cached = load_workbook(source, data_only=True, read_only=True)
            missing = set(self.options.sheets) - set(formulas.sheetnames)
            if missing:
                raise ValueError("Requested worksheet is missing: " + ", ".join(sorted(missing)))
            for number, sheet in enumerate(formulas._sheets):  # shortcut: private; a lookup by name is slow with thousands of sheets
                progress.report(number, len(formulas._sheets))
                if self.options.sheets and sheet.title not in self.options.sheets:
                    continue
                keep_hidden = self.options.include_hidden or sheet.title in self.options.sheets
                if sheet.sheet_state != "visible" and not keep_hidden:
                    warnings.append(f"Hidden worksheet skipped: {sheet.title}")
                    continue
                if not hasattr(sheet, "iter_rows"):  # a chart on a sheet of its own
                    names = "; ".join(alt for _, _, alt, _ in source_images.get(sheet.title, []) if alt)
                    sections.append("## " + escape_inline(sheet.title) + "\n\nChart sheet" + (f": {escape_inline(names)}" if names else "") + "\n")
                    continue
                hidden_rows = set() if self.options.include_hidden else {
                    index for index, dimension in sheet.row_dimensions.items() if dimension.hidden
                }
                hidden_columns = set() if self.options.include_hidden else {
                    index
                    for dimension in sheet.column_dimensions.values() if dimension.hidden
                    for index in range(dimension.min or 1, min(dimension.max or dimension.min or 1, 16384) + 1)
                }
                if hidden_rows or hidden_columns:
                    warnings.append(f"Hidden rows or columns skipped in worksheet: {sheet.title}")
                rows, metadata, links, comments, used, rows_note = [], [], [], [], [], ""
                sheet_raw = raw_values.get(sheet.title, {})

                def display(cell, cached_value):
                    value = cell.value
                    if cell.data_type == "f" and not isinstance(value, str):  # an array formula or data table is an object
                        value = "{" + value.text + "}" if getattr(value, "text", None) else "{=TABLE()}"
                    if cell.data_type == "f":
                        value = re.sub(r"\b_xl(?:fn|ws|udf|pm)\.", "", value)  # marks functions newer than the file format; Excel hides it
                    if not re.search(r"[hs]", str(cell.number_format).replace("General", ""), re.I):
                        # A date-only cell; T00:00:00 is not in the source.
                        value, cached_value = (moment.date() if isinstance(moment, datetime) and moment.time() == time() and not moment.tzinfo
                                               else moment for moment in (value, cached_value))
                    if cell.hyperlink is not None:
                        target = cell.hyperlink.target or ""
                        label = "" if value is None else str(value)
                        links.append(f"{cell.coordinate}: " + (markdown_link(label, target) if target and markdown_link(label, target)
                                     else escape_inline(" ".join(filter(None, (label, target, cell.hyperlink.location))))))
                    if cell.comment is not None and cell.comment.text.strip():  # openpyxl calls a missing author "None"
                        author = f" ({escape_inline(cell.comment.author)})" if cell.comment.author not in {None, "", "None"} else ""
                        comments.append(f"{cell.coordinate}{author}: {escape_inline(cell.comment.text)}")
                    shown = "" if value is None else (value.isoformat() if isinstance(value, (date, datetime, time)) else str(value))
                    if value is None:
                        return shown
                    used.append((cell.row, cell.column))
                    record = {"cell": cell.coordinate, "type": cell.data_type, "value": value,
                              "number_format": cell.number_format}
                    record.update(sheet_raw.get(cell.coordinate, {}))
                    if cell.data_type == "n" and record.get("xml_value") is not None:
                        shown = number_text(record["xml_value"], cell.number_format)
                    if cell.hyperlink:
                        record["hyperlink"] = cell.hyperlink.target
                    if cell.data_type == "f":
                        record["cached_value"] = cached_value
                        cached_text = None if cached_value is None else (
                            cached_value.isoformat() if isinstance(cached_value, (date, datetime, time)) else
                            number_text(cached_value, cell.number_format) if type(cached_value) in (int, float) else str(cached_value))
                        if self.options.spreadsheet_view == "cached":
                            shown = "[cache unavailable]" if cached_text is None else cached_text
                        elif cached_text is not None:
                            shown = f"{shown} → {cached_text}"  # keep the result Excel last showed
                        warnings.append("Formula caches may be absent or stale; formulas were not recalculated.")
                    metadata.append(record)
                    return shown

                grid = sheet.max_row * sheet.max_column
                count += len(sheet._cells)  # shortcut: private, as below
                if count > self.options.max_cells:
                    raise UnsupportedSource(f"This workbook has more than {self.options.max_cells:,} cells. Split it, or delete unused rows and columns.")
                # Empty cells inside the tables cost little: they may take four times the room of the others.
                if grid <= self.options.max_cells and grids + grid <= 4 * self.options.max_cells:
                    grids += grid
                    # Read the cached worksheet once. Random access on a read-only
                    # sheet reparses XML for every formula and becomes quadratic.
                    cached_rows = cached[sheet.title].iter_rows(
                        min_row=1, max_row=sheet.max_row, min_col=1,
                        max_col=sheet.max_column, values_only=True,
                    )
                    for row in sheet.iter_rows():
                        cached_row = next(cached_rows, ())
                        if row and row[0].row % 2000 == 0:
                            progress.report(number, len(formulas._sheets))
                        if row and row[0].row in hidden_rows:
                            continue
                        rows.append([
                            display(cell, cached_row[index] if index < len(cached_row) else None)
                            for index, cell in enumerate(row) if index + 1 not in hidden_columns
                        ])
                    cached_rows.close()  # it holds the file open
                else:
                    # A few cells far apart (e.g. A1 and XFD1048576) make an empty grid
                    # too large for a table; list the cells that hold data instead.
                    # shortcut: reads openpyxl's private _cells; switch if openpyxl drops it.
                    cells = sorted(sheet._cells.values(), key=lambda cell: (cell.row, cell.column))
                    rows.append(["Cell", "Value"])
                    for cell in cells:
                        if cell.value is None or cell.row in hidden_rows or cell.column in hidden_columns:
                            continue
                        rows.append([cell.coordinate, display(cell, sheet_raw.get(cell.coordinate, {}).get("xml_value"))])
                    warnings.append(f"Worksheet {sheet.title} is sparse over a large range; its cells are listed instead of a grid.")
                if used and rows[0] != ["Cell", "Value"]:
                    start = f"{get_column_letter(min(column for _, column in used))}{min(row for row, _ in used)}"
                    rows = trim_grid(rows)
                    if start != "A1":  # formulas and notes below name cells
                        rows_note = f"Table starts at cell {start}.\n\n"
                sections.append("## " + escape_inline(sheet.title) + "\n\n" + rows_note + table(rows))
                boxes = [f"{location}: {escape_inline(text)}" for part, location, text, _ in source_images.get(sheet.title, []) if part is None]
                notes = note_lists((("Links", links), ("Comments", comments), ("Text boxes", boxes)))
                if notes:
                    sections.append(notes + "\n")
                for part, location, alt, data in source_images.get(sheet.title, []):
                    if part is None:
                        continue
                    if data is None:
                        sections.append(f"Chart anchored at {location}" + (f": {escape_inline(alt)}" if alt else "") + "\n")
                        continue
                    if isinstance(data, str):
                        name = " ".join(without_path(alt or "").split())
                        shown = markdown_link(f"Picture: {name}" if name else "Picture", data) if url_scheme(data) in {"http", "https"} else None
                        warnings += [REMOTE_PICTURE] if shown else []
                        sections.append(f"Image anchored at {location}: " + (shown or escape_inline(f"[Picture not included: {name or 'no description'}]")) + "\n")
                        continue
                    mime = MIME_TYPES.get(Path(part).suffix.lower(), "application/octet-stream")
                    sections.append(f"Image anchored at {location}:\n\n" + images.add(data, mime, f"{sheet.title} — {location}" + (f": {alt}" if alt else "")))
                for location, program, icon, link, data, (preview, name) in sheet_objects.get(sheet.title, []):
                    where = f" anchored at {location}" if location else ""
                    found = None if link else objects.add(data, program, icon)
                    if found and found[1]:
                        sections.append(f"*{found[0][:-1]}{where}:*\n\n{found[1]}\n")
                    elif found or link:
                        label = found[0][1:-1] if found else f"Linked file: {linked_name(link)}"
                        sections.append(f"[{escape_inline(label)}]{where}\n")
                    else:
                        sections.append(f"Object{where}: {escape_inline(program or 'unknown')}\n")
                    if preview and (found is None or "Chart" in program or not (found[2] or icon)):
                        mime = MIME_TYPES.get(Path(name).suffix.lower(), "image/x-" + Path(name).suffix[1:].lower())
                        sections.append(images.add(preview, mime, f"{sheet.title} — {location or 'object'}") + "\n")
                    elif preview:
                        objects.replace_picture(preview)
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
        if objects.files:
            sections.append(objects.file_list())
        return ConversionResult(source, "xlsx", objects.place("\n".join(sections)), tuple(dict.fromkeys(warnings + objects.warnings)),
                                inline_images=tuple(images.images), replaced_images=frozenset(objects.replaced))
