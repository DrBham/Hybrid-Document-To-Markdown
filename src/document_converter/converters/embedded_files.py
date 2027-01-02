"""Converts files that sit inside another file: a sheet in a Word document, an attachment of a mail."""
import re
import struct
from base64 import b64encode
from contextlib import suppress
from dataclasses import replace
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.parse import unquote
from uuid import uuid4
from zipfile import ZipFile

from lxml import etree

from ..core import progress
from ..core.models import UnsupportedSource
from ..core.markdown_escaping import escape_pattern, escape_inline_text
from ..core.validator import SUPPORTED_FORMATS
from .office_package import open_compound_file

# The "]" of a Markdown link that leads to something else than the web, a mail address or a heading.
_LOCAL_LINK_PATTERN = re.compile(
    r"(?:\](?=\()|^ {0,3}\[[^\]\n]+\](?=:))(?![(:]\s*<?(?:https?:|mailto:|#))", re.I | re.M)
MAX_NESTING_DEPTH = 3
MAX_EMBEDDED_FILES = 50
NOT_CONVERTED_WARNING = "Embedded objects such as Excel sheets were not converted."
# By the first three letters of the file name ending.
_KIND_NAMES = {"xls": "Excel sheet", "ods": "Excel sheet", "doc": "Word document", "odt": "Word document",
               "rtf": "Word document", "ppt": "PowerPoint presentation", "odp": "PowerPoint presentation",
               "pdf": "PDF document", "htm": "chart"}
# The preview picture is all that a reader sees of the objects of these programs.
PICTURE_PROGRAM_PATTERN = re.compile(r"Equation|MathType|Paint\.Picture|PBrush|MSPhotoEd|MSImager|MS_ClipArt", re.I)
_SPREADSHEET = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_RELATIONSHIP_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
_XLS_END_OF_PART, _XLS_ACTIVE_SHEET, _XLS_SHEET = 0x0A, 0x3D, 0x85  # records of an old Excel file
_XLS_CELLS_WITH_VALUE = {0x06, 0xBD, 0xD6, 0xFD, 0x203, 0x204, 0x205, 0x27E}
_PLACEHOLDER_PATTERN = re.compile(r"EMBEDDEDPART[0-9A-F]{32}")
nesting_depth = 0  # how many files the one being converted now is inside of


def new_placeholder_block():
    """A block of its own in a page: the router puts the finished Markdown there (see router._find_rewriter)."""
    return "EMBEDDEDPART" + uuid4().hex.upper()


def _close_last_fence(markdown):
    """End the last code fence: an open one would swallow what follows, the pictures of the document too."""
    open_fence = text_before_fence = ""
    for text_before, fence, text_behind in re.findall(
            r"^([ \t]*(?:(?:[-*+]|\d{1,9}[.)])[ \t]+)*)(`{3,}(?=[^`\n]*$)|~{3,})(.*)$", markdown, re.M):
        if not open_fence:
            open_fence, text_before_fence = fence, text_before
        elif fence[0] == open_fence[0] and len(fence) >= len(open_fence) and not text_behind.strip(" \t\r"):
            open_fence = ""
    is_in_list = bool(text_before_fence)  # then it ends with its item
    return f"{markdown.rstrip()}\n{open_fence}" if open_fence and not is_in_list else markdown


def convert_embedded_file(data: bytes | Path, name: str, options) -> tuple[str, tuple[str, ...]]:
    """The Markdown and warnings of one embedded file. No Markdown means it was not converted; the warning says why.

    A file of ours that holds the data is used up.
    """
    global nesting_depth
    from ..core.router import ConverterRouter  # the router imports the converters that call this

    suffix = Path(name).suffix.lower()
    if suffix not in SUPPORTED_FORMATS:
        return "", (f"{name}: files of this type are not converted.",)
    if nesting_depth >= MAX_NESTING_DEPTH:
        return "", (f"{name}: files nested more than {MAX_NESTING_DEPTH} deep are not converted.",)
    if not nesting_depth:
        EmbeddedFiles.total = 0
    nesting_depth += 1
    try:
        with TemporaryDirectory(prefix="hybrid-part-") as folder, progress.inside_embedded_file():
            source = Path(folder) / ("part" + suffix)
            if isinstance(data, Path):
                data.replace(source)
            else:
                source.write_bytes(data)
            result = ConverterRouter(options=options).convert(source)
    except UnsupportedSource as exc:
        return "", (f"{name}: {exc}",)
    except Exception:  # a broken part must not take the document around it down
        return "", (f"{name}: this embedded file could not be converted.",)
    finally:
        nesting_depth -= 1
    # The addresses of its pictures are not shown: inside another document they need no heading.
    markdown = result.markdown.replace("\n---\n\n# Embedded document images\n\n[hybrid-media-", "\n[hybrid-media-")
    if suffix == ".txt":  # its text may be Markdown, which must not change the document around it
        markdown = _close_last_fence(_LOCAL_LINK_PATTERN.sub(r"\g<0>\\", markdown))
        # The name of one of our pictures would be shown as that picture; viewers ignore case and spaces.
        markdown = escape_pattern(r"\[(?=\s*(?i:hybrid-media-))", markdown)
    return markdown.strip(), tuple(f"{name}: {warning}" for warning in result.warnings)


def unwrap_embedded_object(data: bytes):
    """(name, bytes) of the file in an embedded part, whatever wraps it, or None.

    A file without a name of its own is called "object.xlsx".
    """
    try:
        if data.startswith(b"PK\3\4"):
            suffix = _package_suffix(data)
            return ("object" + suffix, data) if suffix else None
        if data.startswith(b"%PDF"):
            return "object.pdf", data
        if data.startswith(b"{\\rtf"):
            return "object.doc", data
        import olefile
        if data.startswith(olefile.MAGIC):
            return _unwrap_compound_file(data)
    except Exception:  # olefile and zipfile have no common error for damaged files
        pass
    return None


def _unwrap_compound_file(data):
    with open_compound_file(BytesIO(data)) as container:
        stream_names = {"/".join(path) for path in container.listdir()}
        if "\x01Ole10Native" in stream_names:
            return _read_dropped_file(container.openstream("\x01Ole10Native").read())
        for name in ("Package", "package_stream", "EmbeddedOdf", "CONTENTS"):
            content = container.openstream(name).read() if name in stream_names else b""
            if content.startswith((b"PK\3\4", b"%PDF")):
                return unwrap_embedded_object(content)
        for name, suffix in (("Workbook", ".xls"), ("Book", ".xls"), ("WordDocument", ".doc"),
                             ("PowerPoint Document", ".ppt")):
            if name not in stream_names:
                continue
            workbook = container.openstream(name).read() if suffix == ".xls" else b""
            is_microsoft_graph = workbook[4:8] in {b"\x80\6\5\0", b"\x80\5\5\0"}
            if is_microsoft_graph:
                from .legacy_powerpoint import graph_chart_to_html
                page = graph_chart_to_html(workbook)
                return ("object.html", b"<meta charset='utf-8'>" + page.encode()) if page else None
            return "object" + suffix, data
    return None


def _package_suffix(data):
    """The file name ending of a zip file of Office or LibreOffice; "" for any other."""
    suffix_by_type = {"opendocument.text": ".odt", "opendocument.spreadsheet": ".ods",
                      "opendocument.presentation": ".odp"}
    suffix_by_part = {"word/document.xml": ".docx", "ppt/presentation.xml": ".pptx", "xl/workbook.xml": ".xlsx",
                      "xl/workbook.bin": ".xlsb"}
    with ZipFile(BytesIO(data)) as archive:
        names = set(archive.namelist())
        if "mimetype" in names:
            mime_type = archive.read("mimetype")[:80].decode("ascii", "replace")
            return next((suffix for name, suffix in suffix_by_type.items() if name in mime_type), "")
    names = {re.sub(r"^word/document\d+\.xml$", "word/document.xml", name) for name in names}  # of Word on the web
    return next((suffix for name, suffix in suffix_by_part.items() if name in names), "")


def _read_dropped_file(data):
    """(name, bytes) of any file that was dropped into a document (the stream "Ole10Native")."""
    header = re.match(rb"....\x02\0([^\0]{0,1000})\0([^\0]{0,1000})\0\0\0\x03\0(....)", data, re.S)
    if header is None:
        return None

    def read_number(position):
        return int.from_bytes(data[position:position + 4], "little")

    label, source_path, temporary_path_size = header[1], header[2], int.from_bytes(header[3], "little")
    position = header.end() + temporary_path_size
    size = read_number(position)
    content = data[position + 4:position + 4 + size]
    position += 4 + size
    unicode_names = []
    for _ in range(3):  # newer versions repeat path, label and source in Unicode
        length = 2 * read_number(position)
        name = data[position + 4:position + 4 + length].decode("utf-16-le", "replace") if length <= 2000 else ""
        unicode_names.append(name)
        position += 4 + length
    name = unicode_names[1] or (label or source_path).decode("cp1252", "replace")
    return safe_file_name(name) or "file", content


def safe_file_name(path):
    """The last part of a path or address, on one line, without the signs that show "afdp.exe" as "aexe.pdf"."""
    name = re.sub("[\u200e\u200f\u202a-\u202e\u2066-\u2069]", "", re.split(r"[\\/]", path[-1000:])[-1])
    return " ".join(re.sub(r"[\0-\x1f\x7f]", " ", name).split())[:255]


def linked_file_name(target):
    """The file a linked object points to: "file:///C:\\Data\\Budget.xlsx!Sheet1!R1C1" is Budget.xlsx."""
    return re.sub(r"(\.\w{2,5})!.*", r"\1", safe_file_name(unquote(target))) or "unknown"


def _parse_xml(data):
    return etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True))


def _find_shown_sheets(suffix, data):
    """(sheets to convert, other visible ones with content, whether a chart is shown) of a workbook inside a document.

    The document shows the sheet that was active when it was saved.
    """
    try:
        if suffix == ".xlsx":
            sheets, active_index = _list_xlsx_sheets(data)
        elif suffix == ".xls":
            sheets, active_index = _list_xls_sheets(data)
        else:
            return (), [], False
        shown_name, _, is_chart = sheets.pop(active_index)
    except Exception:  # then all sheets are converted
        return (), [], False
    other_names = [name for name, is_visible_with_content, _ in sheets if is_visible_with_content]
    if is_chart:  # it is shown with its numbers, which are in the other sheets
        return tuple(other_names), [], True
    return (shown_name,), other_names, False


def _list_xlsx_sheets(data):
    """([(name, whether it is visible and has content, whether it is a chart)], index of the active one)"""
    sheets = []
    with ZipFile(BytesIO(data)) as archive:
        workbook = _parse_xml(archive.read("xl/workbook.xml"))
        part_by_id = {entry.get("Id"): entry.get("Target", "").removeprefix("/xl/")
                      for entry in _parse_xml(archive.read("xl/_rels/workbook.xml.rels"))}
        for sheet in workbook.iter(_SPREADSHEET + "sheet"):
            part = part_by_id.get(sheet.get(_RELATIONSHIP_ID), "")
            is_visible = sheet.get("state", "visible") == "visible"
            sheets.append((sheet.get("name"), is_visible and _has_content(archive, "xl/" + part),
                           part.startswith("chartsheets/")))
    view = workbook.find(f"{_SPREADSHEET}bookViews/{_SPREADSHEET}workbookView")
    return sheets, 0 if view is None else int(view.get("activeTab", "0"))


def _has_content(archive, sheet_part):
    if sheet_part not in archive.namelist():
        return True  # nobody knows
    return re.search(rb"<(?:\w+:)?(?:v|f|is|drawing)\b", archive.read(sheet_part)) is not None


def _list_xls_sheets(data):
    """The same of an old Excel file."""
    sheets, active_index = [], 0
    with open_compound_file(BytesIO(data)) as container:
        stream = container.openstream("Workbook").read() if container.exists("Workbook") else b""
    for kind, content in _read_xls_records(stream, 0):
        if kind == _XLS_ACTIVE_SHEET:
            active_index = int.from_bytes(content[10:12], "little")
        elif kind == _XLS_SHEET:
            sheet_position = int.from_bytes(content[:4], "little")
            has_content = any(cell_kind in _XLS_CELLS_WITH_VALUE
                              for cell_kind, _ in _read_xls_records(stream, sheet_position))
            is_hidden, is_chart, is_unicode = content[4] & 3, content[5] == 2, content[7] & 1
            name = content[8:].decode("utf-16-le" if is_unicode else "latin-1", "replace")
            sheets.append((name, not is_hidden and has_content, is_chart))
    return sheets, active_index


def _read_xls_records(stream, position):
    """The (kind, content) records of one part of an old Excel file."""
    while position + 4 <= len(stream):
        kind, size = struct.unpack_from("<HH", stream, position)
        if kind == _XLS_END_OF_PART:
            return
        yield kind, stream[position + 4:position + 4 + size]
        position += 4 + size


class EmbeddedFiles:
    """The files inside one document: their Markdown goes where they stand, or to a list at the end."""

    total = 0  # with those inside embedded files: 50 in each of 50 in each of 50 would never end

    def __init__(self, options):
        if not nesting_depth:
            EmbeddedFiles.total = 0
        self.options = replace(options, sheets=())
        self.parts = {}  # the Markdown by its token
        self.files = []  # (name, Markdown) of the list at the end
        self.warnings = []
        self.count = self.size = 0
        self.chunks = set()  # tokens of parts whose headings are those of the document
        self.replaced = set()  # digests of preview pictures whose content was converted

    def warn(self, message):
        if message not in self.warnings:
            self.warnings.append(message)

    def full(self):
        """Whether no more files are converted; else one more is counted."""
        if EmbeddedFiles.total >= MAX_EMBEDDED_FILES or self.size > self.options.max_output_bytes // 4:
            return True
        EmbeddedFiles.total += 1
        progress.report(EmbeddedFiles.total, EmbeddedFiles.total + 1)
        return False

    def convert(self, data, name, options):
        total_before = EmbeddedFiles.total
        # One of them alone must not make the whole result larger than it may be.
        options = replace(options, max_output_bytes=options.max_output_bytes // 2)
        markdown, warnings = convert_embedded_file(data, name, options)
        if not nesting_depth:  # convert_embedded_file started to count from zero
            EmbeddedFiles.total += total_before
        for warning in warnings:
            self.warn(warning)
        return markdown

    def add(self, data, program="", attached=False):
        """(label, token, whether it was converted), or None where nothing but the preview picture can be shown.

        The content stands where the token is put; without a token it is in the list at the end.
        """
        unwrapped = unwrap_embedded_object(data) if data else None
        if unwrapped is None or self.full():
            if unwrapped or not PICTURE_PROGRAM_PATTERN.search(program):
                self.warn(NOT_CONVERTED_WARNING)
            return None
        self.count += 1
        name, data = unwrapped
        suffix = Path(name).suffix.lower()
        kind_name = _KIND_NAMES.get(suffix[1:4], "file")
        has_own_name = name != "object" + suffix
        attached = attached or has_own_name
        options, other_sheets, is_chart = self.options, [], False
        if not attached:
            shown_sheets, other_sheets, is_chart = _find_shown_sheets(suffix, data)
            if shown_sheets:
                options = replace(options, sheets=shown_sheets)
        if not has_own_name:
            name = f"{kind_name} {self.count}"
        markdown = _picture_to_markdown(data, name) if has_own_name else ""
        if not markdown:
            markdown = self.convert(data, name if has_own_name else name + suffix, options)
        if not markdown:
            return (f"[Embedded file: {name}]", "", False) if attached else None
        if other_sheets:
            self.warn(f"{name}: only the sheet shown in the document was converted; other sheets: "
                      f"{', '.join(other_sheets)}.")
        if suffix in {".ppt", ".pptx"} and not attached:
            markdown = re.sub(r"^<!-- (?:Section: .*|Slide number: \d+) -->\n*", "", markdown, flags=re.M)
        token = self._add_part(markdown)
        if attached:
            self.files.append((name, token))
            return f"[Embedded file: {name}]", "", True
        return f"Embedded {kind_name}:", token, not is_chart and suffix != ".html"

    def _add_part(self, markdown):
        token = new_placeholder_block()
        self.parts[token] = markdown
        self.size += len(markdown)
        return token

    def attach(self, name, source, about=""):
        """List a file that belongs to the document but stands nowhere in its text, after the Markdown ``about`` it.

        ``source`` is a file of ours with its content, or None when only its name can be told.
        """
        markdown = ""
        if source is not None:
            file_name = name if name.lower().endswith(source.suffix) else name + source.suffix
            with suppress(OSError):  # a virus scanner can take it away at any time
                if source.stat().st_size < self.options.max_output_bytes // 4:
                    markdown = _picture_to_markdown(source, file_name)
            markdown = markdown or self.convert(source, file_name, self.options)
        token = self._add_part(markdown)
        self.parts[token] = markdown or "[Not converted]"
        self.files.append((name, "\n\n".join(filter(None, (about, token)))))

    def chunk(self, data, name):
        """A token for a file whose content belongs to the document itself, or ""."""
        if self.full():
            self.warn(NOT_CONVERTED_WARNING)
            return ""
        token = self._add_part(self.convert(data, name, self.options))
        self.chunks.add(token)
        return token

    def replace_picture(self, data):
        self.replaced.add(sha256(data).hexdigest())

    def file_list(self):
        files = "".join(f"\n\n### {escape_inline_text(name)}\n\n{token}" for name, token in self.files)
        return files and "## Embedded files" + files

    def place(self, markdown):
        return insert_converted_files(markdown, self.parts, self.chunks)


def insert_converted_files(markdown, parts, chunks):
    """Put the parts where their tokens stand, with headings below the one they stand under."""
    output, end, level = [], 0, 0
    for token in _PLACEHOLDER_PATTERN.finditer(markdown):
        if token[0] in parts:
            text_before = markdown[end:token.start()]
            for heading in _find_headings(text_before):
                level = len(heading[1])
            output += [text_before, lower_headings(parts[token[0]], 0 if token[0] in chunks else level)]
            end = token.end()
    return "".join(output) + markdown[end:]


def _picture_to_markdown(data, name):
    """The Markdown of a picture file that was dropped into a document.

    "" for other files, and for a TIFF, which can hold many pages.
    """
    from ..embedded_media.converter import MIME_TYPES
    from ..embedded_media.picture_formats import convert_to_png, remove_metadata
    suffix = Path(name).suffix.lower()
    mime_type = MIME_TYPES.get(suffix)
    is_windows_drawing = suffix in {".emf", ".wmf"}
    if mime_type == "image/tiff" or mime_type is None and not is_windows_drawing:
        return ""
    if isinstance(data, Path):
        data = data.read_bytes()
    if mime_type:
        data = remove_metadata(data)
    else:
        data, mime_type = convert_to_png(data), "image/png"
    return f"![{escape_inline_text(name)}](data:{mime_type};base64,{b64encode(data).decode()})" if data else ""


def _find_headings(markdown):
    """The "#" signs of every heading outside of code, as group 1 of a match."""
    open_fence = ""
    for line in re.finditer(r"^(?: *(`{3,}|~{3,})(.*)|(#{1,6})(?= ).*)$", markdown, re.M):
        fence, text_behind = line[1], line[2]
        if fence and not open_fence:
            open_fence = fence
        elif fence and fence.startswith(open_fence) and not text_behind.strip():
            open_fence = ""
        elif not fence and not open_fence:
            yield re.compile("(#+)").match(markdown, line.start())


def lower_headings(markdown, level):
    """Lower the headings of a part so that its highest one stands below ``level``."""
    headings = list(_find_headings(markdown))
    highest_level = min((len(heading[1]) for heading in headings), default=level + 1)
    added_levels = level + 1 - highest_level
    if added_levels <= 0:
        return markdown
    output, end = [], 0
    for heading in headings:
        output += [markdown[end:heading.start()], "#" * min(6, len(heading[1]) + added_levels)]
        end = heading.end()
    return "".join(output) + markdown[end:]
