"""Convert a file that sits inside another file: a sheet in a Word document, a mail attachment."""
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

_FOREIGN_LINK = re.compile(r"(?:\](?=\()|^ {0,3}\[[^\]\n]+\](?=:))(?![(:]\s*<?(?:https?:|mailto:|#))", re.I | re.M)
MAX_DEPTH = 3
MAX_EMBEDDED_FILES = 50
NOT_CONVERTED_WARNING = "Embedded objects such as Excel sheets were not converted."
KINDS = {"xls": "Excel sheet", "ods": "Excel sheet", "doc": "Word document", "odt": "Word document", "rtf": "Word document",
         "ppt": "PowerPoint presentation", "odp": "PowerPoint presentation", "pdf": "PDF document", "htm": "chart"}
# Their preview picture is all a reader sees of them.
PICTURE_PROGRAM_PATTERN = re.compile(r"Equation|MathType|Paint\.Picture|PBrush|MSPhotoEd|MSImager|MS_ClipArt", re.I)
MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RELATION = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
CELLS = {0x06, 0xBD, 0xD6, 0xFD, 0x203, 0x204, 0x205, 0x27E}  # cells with a value in an old Excel file
TOKEN = re.compile(r"EMBEDDEDPART[0-9A-F]{32}")
nesting_depth = 0


def new_placeholder_block():
    """A block of its own in a page: the router puts the finished Markdown there (see router._find_rewriter)."""
    return "EMBEDDEDPART" + uuid4().hex.upper()


def _closed(markdown):
    """The text with an end for its last fence: an open one would swallow what follows, the pictures of the document too."""
    fence = inside = ""
    for before, mark, rest in re.findall(r"^([ \t]*(?:(?:[-*+]|\d{1,9}[.)])[ \t]+)*)(`{3,}(?=[^`\n]*$)|~{3,})(.*)$", markdown, re.M):
        if not fence:
            fence, inside = mark, before
        elif mark[0] == fence[0] and len(mark) >= len(fence) and not rest.strip(" \t\r"):
            fence = ""
    return f"{markdown.rstrip()}\n{fence}" if fence and not inside else markdown  # one in a list ends with its item


def convert_embedded_file(data: bytes | Path, name: str, options) -> tuple[str, tuple[str, ...]]:
    """The Markdown and warnings of one embedded file. No Markdown means it was not converted; the warning says why.

    A file of ours that holds the data is used up.
    """
    global nesting_depth
    from ..core.router import ConverterRouter  # the router imports the converters that call this

    suffix = Path(name).suffix.lower()
    if suffix not in SUPPORTED_FORMATS:
        return "", (f"{name}: files of this type are not converted.",)
    if nesting_depth >= MAX_DEPTH:
        return "", (f"{name}: files nested more than {MAX_DEPTH} deep are not converted.",)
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
    if suffix == ".txt":  # its text may be Markdown; inside another document only links to the web stay links ("<" is escaped)
        # The name of a picture of ours in it would show another address in the picture's place; viewers ignore case and spaces.
        markdown = escape_pattern(r"\[(?=\s*(?i:hybrid-media-))", _closed(_FOREIGN_LINK.sub(r"\g<0>\\", markdown)))
    return markdown.strip(), tuple(f"{name}: {warning}" for warning in result.warnings)


def unwrap_embedded_object(data: bytes):
    """(name, bytes) of the file in an embedded part, whatever wraps it, or None. Without a name of its own it is "object.xlsx"."""
    try:
        if data.startswith(b"PK\3\4"):
            suffix = _package_suffix(data)
            return ("object" + suffix, data) if suffix else None
        if data.startswith((b"%PDF", b"{\\rtf")):
            return "object" + (".pdf" if data.startswith(b"%PDF") else ".rtf"), data
        import olefile
        if not data.startswith(olefile.MAGIC):
            return None
        with open_compound_file(BytesIO(data)) as container:
            names = {"/".join(entry) for entry in container.listdir()}
            if "\x01Ole10Native" in names:
                return _dropped_file(container.openstream("\x01Ole10Native").read())
            for name in ("Package", "package_stream", "EmbeddedOdf", "CONTENTS"):
                inside = container.openstream(name).read() if name in names else b""
                if inside.startswith((b"PK\3\4", b"%PDF")):
                    return unwrap_embedded_object(inside)
            for name, suffix in (("Workbook", ".xls"), ("Book", ".xls"), ("WordDocument", ".doc"), ("PowerPoint Document", ".ppt")):
                if name in names:
                    book = container.openstream(name).read() if suffix == ".xls" else b""
                    if book[4:8] in {b"\x80\6\5\0", b"\x80\5\5\0"}:  # Microsoft Graph
                        from .legacy_powerpoint import _graph
                        page = _graph(book)
                        return ("object.html", b"<meta charset='utf-8'>" + page.encode()) if page else None
                    return "object" + suffix, data
    except Exception:  # olefile and zipfile have no common error for damaged files
        pass
    return None


def _package_suffix(data):
    with ZipFile(BytesIO(data)) as archive:
        names = {re.sub(r"^word/document\d+\.xml$", "word/document.xml", name) for name in archive.namelist()}  # of Word on the web
        if "mimetype" in names:
            kind = archive.read("mimetype")[:80].decode("ascii", "replace")
            return next((suffix for word, suffix in (("opendocument.text", ".odt"), ("opendocument.spreadsheet", ".ods"),
                                                     ("opendocument.presentation", ".odp")) if word in kind), "")
    return next((suffix for name, suffix in (("word/document.xml", ".docx"), ("ppt/presentation.xml", ".pptx"),
                                             ("xl/workbook.xml", ".xlsx"), ("xl/workbook.bin", ".xlsb")) if name in names), "")


def _dropped_file(data):
    """Any file that was dropped into a document, with the name it had."""
    head = re.match(rb"....\x02\0([^\0]{0,1000})\0([^\0]{0,1000})\0\0\0\x03\0(....)", data, re.S)
    if head is None:
        return None
    position = head.end() + int.from_bytes(head[3], "little")
    size = int.from_bytes(data[position:position + 4], "little")
    content = data[position + 4:position + 4 + size]
    name, position = (head[1] or head[2]).decode("cp1252", "replace"), position + 4 + size
    names = []
    for _ in range(3):  # newer versions repeat path, label and source in Unicode
        length = 2 * int.from_bytes(data[position:position + 4], "little")
        names.append(data[position + 4:position + 4 + length].decode("utf-16-le", "replace") if length <= 2000 else "")
        position += 4 + length
    return safe_file_name(names[1] or name) or "file", content


def safe_file_name(path):
    """The last part of a path or address, on one line, without the signs that show "afdp.exe" as "aexe.pdf"."""
    name = re.sub("[\u200e\u200f\u202a-\u202e\u2066-\u2069]", "", re.split(r"[\\/]", path[-1000:])[-1])
    return " ".join(re.sub(r"[\0-\x1f\x7f]", " ", name).split())[:255]


def linked_file_name(target):
    """The file a linked object points to: "file:///C:\\Data\\Budget.xlsx!Sheet1!R1C1" is Budget.xlsx."""
    return re.sub(r"(\.\w{2,5})!.*", r"\1", safe_file_name(unquote(target))) or "unknown"


def _xml(data):
    return etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True))


def _records(stream, position):
    """The (kind, content) records of one part of an old Excel file."""
    while position + 4 <= len(stream):
        kind, size = struct.unpack_from("<HH", stream, position)
        if kind == 0x0A:  # its end
            return
        yield kind, stream[position + 4:position + 4 + size]
        position += 4 + size


def _shown_sheets(suffix, data):
    """(sheets to convert, other visible ones with content, whether a chart is shown) of a workbook inside a document."""
    sheets, active = [], 0
    try:
        if suffix == ".xlsx":
            with ZipFile(BytesIO(data)) as archive:
                root = _xml(archive.read("xl/workbook.xml"))
                targets = {entry.get("Id"): entry.get("Target", "").removeprefix("/xl/")
                           for entry in _xml(archive.read("xl/_rels/workbook.xml.rels"))}

                def filled(sheet):
                    part = "xl/" + targets.get(sheet.get(RELATION + "id"), "")
                    return part not in archive.namelist() or re.search(rb"<(?:\w+:)?(?:v|f|is|drawing)\b", archive.read(part)) is not None

                sheets = [(sheet.get("name"), sheet.get("state", "visible") == "visible" and filled(sheet),
                           targets.get(sheet.get(RELATION + "id"), "").startswith("chartsheets/")) for sheet in root.iter(MAIN + "sheet")]
            view = root.find(f"{MAIN}bookViews/{MAIN}workbookView")
            active = 0 if view is None else int(view.get("activeTab", "0"))
        elif suffix == ".xls":
            with open_compound_file(BytesIO(data)) as container:
                stream = container.openstream("Workbook").read() if container.exists("Workbook") else b""
            for kind, body in _records(stream, 0):
                if kind == 0x3D:
                    active = int.from_bytes(body[10:12], "little")
                elif kind == 0x85:
                    filled = any(cell in CELLS for cell, _ in _records(stream, int.from_bytes(body[:4], "little")))
                    sheets.append((body[8:].decode("utf-16-le" if body[7] & 1 else "latin-1", "replace"), not body[4] & 3 and filled, body[5] == 2))
        title, _, chart = sheets.pop(active)
        others = [name for name, visible, _ in sheets if visible]
        return (tuple(others), [], True) if chart else ((title,), others, False)  # a chart is shown with its numbers
    except Exception:  # then all sheets are converted
        return (), [], False


class EmbeddedFiles:
    """The files inside one document: their Markdown goes where they stand, or to a list at the end."""

    total = 0  # with those inside embedded files: 50 in each of 50 in each of 50 would never end

    def __init__(self, options):
        if not nesting_depth:
            EmbeddedFiles.total = 0
        self.options, self.parts, self.files, self.warnings = replace(options, sheets=()), {}, [], []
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
        before = EmbeddedFiles.total
        # One of them alone must not make the whole result larger than it may be.
        markdown, warnings = convert_embedded_file(data, name, replace(options, max_output_bytes=options.max_output_bytes // 2))
        if not nesting_depth:  # each part starts from nothing there, as an attachment of a mail does
            EmbeddedFiles.total += before
        for warning in warnings:
            self.warn(warning)
        return markdown

    def add(self, data, program="", attached=False):
        """(label, token, whether it was converted), or None where nothing but the preview picture can be shown.

        The content stands where the token is put; without a token it is in the list at the end.
        """
        found = unwrap_embedded_object(data) if data else None
        if found is None or self.full():
            if found or not PICTURE_PROGRAM_PATTERN.search(program):
                self.warn(NOT_CONVERTED_WARNING)
            return None
        self.count += 1
        name, data = found
        suffix = Path(name).suffix.lower()
        kind = KINDS.get(suffix[1:4], "file")
        own_name = name != "object" + suffix
        attached = attached or own_name
        options = self.options
        shown, others, chart = ((), [], False) if attached else _shown_sheets(suffix, data)
        if shown:
            options = replace(options, sheets=shown)
        if not own_name:
            name = f"{kind} {self.count}"
        markdown = _picture(data, name) if own_name else ""
        if not markdown:
            markdown = self.convert(data, name if own_name else name + suffix, options)
        if not markdown:
            return (f"[Embedded file: {name}]", "", False) if attached else None
        if others:
            self.warn(f"{name}: only the sheet shown in the document was converted; other sheets: {', '.join(others)}.")
        if suffix in {".ppt", ".pptx"} and not attached:
            markdown = re.sub(r"^<!-- (?:Section: .*|Slide number: \d+) -->\n*", "", markdown, flags=re.M)
        token = new_placeholder_block()
        self.parts[token] = markdown
        self.size += len(markdown)
        if attached:
            self.files.append((name, token))
            return f"[Embedded file: {name}]", "", True
        return f"Embedded {kind}:", token, not chart and suffix != ".html"

    def attach(self, name, source, about=""):
        """List a file that belongs to the document but stands nowhere in its text, after the Markdown ``about`` it.

        ``source`` is a file of ours with its content, or None when only its name can be told.
        """
        markdown = ""
        if source is not None:
            ending = "" if name.lower().endswith(source.suffix) else source.suffix
            with suppress(OSError):  # a virus scanner can take it away at any time
                markdown = _picture(source, name + ending) if source.stat().st_size < self.options.max_output_bytes // 4 else ""
            markdown = markdown or self.convert(source, name + ending, self.options)
        token = new_placeholder_block()
        self.parts[token] = markdown or "[Not converted]"
        self.size += len(markdown)
        self.files.append((name, "\n\n".join(filter(None, (about, token)))))

    def chunk(self, data, name):
        """A token for a file whose content belongs to the document itself, or ""."""
        if self.full():
            self.warn(NOT_CONVERTED_WARNING)
            return ""
        markdown = self.convert(data, name, self.options)
        self.size += len(markdown)
        token = new_placeholder_block()
        self.parts[token] = markdown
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
    for match in TOKEN.finditer(markdown):
        if match[0] in parts:
            before = markdown[end:match.start()]
            level = ([len(heading[1]) for heading in _headings(before)] or [level])[-1]
            output += [before, lower_headings(parts[match[0]], 0 if match[0] in chunks else level)]
            end = match.end()
    return "".join(output) + markdown[end:]


def _picture(data, name):
    """The Markdown of a picture file that was dropped into a document; "" for a TIFF, which can hold many pages, and for other files."""
    from ..embedded_media.converter import MIME_TYPES
    from ..embedded_media.picture_formats import convert_to_png, remove_metadata
    suffix = Path(name).suffix.lower()
    mime = MIME_TYPES.get(suffix)
    if mime == "image/tiff" or mime is None and suffix not in {".emf", ".wmf"}:
        return ""
    data = data.read_bytes() if isinstance(data, Path) else data
    data, mime = (remove_metadata(data), mime) if mime else (convert_to_png(data), "image/png")
    return f"![{escape_inline_text(name)}](data:{mime};base64,{b64encode(data).decode()})" if data else ""


def _headings(markdown):
    fence = ""
    for line in re.finditer(r"^(?: *(`{3,}|~{3,})(.*)|(#{1,6})(?= ).*)$", markdown, re.M):
        if line[1]:
            if not fence:
                fence = line[1]
            elif line[1].startswith(fence) and not line[2].strip():
                fence = ""
        elif not fence:
            yield re.compile("(#+)").match(markdown, line.start())


def lower_headings(markdown, level):
    """Lower the headings of a part so that its highest one stands below ``level``."""
    found = list(_headings(markdown))
    more = level + 1 - min((len(heading[1]) for heading in found), default=level + 1)
    if more <= 0:
        return markdown
    output, end = [], 0
    for heading in found:
        output += [markdown[end:heading.start()], "#" * min(6, len(heading[1]) + more)]
        end = heading.end()
    return "".join(output) + markdown[end:]
