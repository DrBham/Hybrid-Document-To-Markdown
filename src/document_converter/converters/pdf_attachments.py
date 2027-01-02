"""The files attached to a PDF: in the list that PDF readers show, at a place on a page, or only named as belonging to it."""
from contextlib import closing, suppress
from dataclasses import replace
from errno import ENOSPC
from itertools import islice
from pathlib import Path
import re
from tempfile import TemporaryDirectory
import zlib

from .fast_pdf_objects import open_readable_pdf  # first: it stands in for a library that pdfminer wants
from pdfminer.pdfdocument import PDFDocument
from pdfminer.pdfpage import PDFPage
from pdfminer.pdfparser import PDFParser
from pdfminer.pdftypes import PDFStream, resolve1

from .embedded_files import MAX_EMBEDDED_FILES, EmbeddedFiles, safe_file_name
from .pdf_text import decode_pdf_string
from ..core import progress
from ..core.markdown_escaping import escape_inline_text, description_without_path
from ..core.validator import MAX_FILE_SIZE_BYTES, SUPPORTED_FORMATS
from ..embedded_media.converter import PDF_DRAWINGS_WARNING, MIME_TYPES

MAX_LISTED, MAX_DESCRIPTION = 1000, 10_000
MAX_NOTES = 1_000_000  # on all pages: a small PDF can give each of its pages the same long list
_READ = {*SUPPORTED_FORMATS, *MIME_TYPES, ".emf", ".wmf"}
_KEYS = ("UF", "F", "Unix", "Mac", "DOS")
NO_TEXT_MESSAGE = "No text was found in this file."
_FULL = "Some files attached to this PDF are too large, or too many: they are only named."
_LOST = "this attached file is damaged, or locked with a password. Save it from a PDF reader and convert that copy."
_CUT = "this attached file is damaged: a part of it may be missing."


def append_attached_files(result, source, options):
    """The result with the files attached to its PDF at the end, like the files inside a Word document."""
    objects, left = EmbeddedFiles(options), []
    # Saved first and converted when the PDF is closed: neither it nor another file is in the memory then.
    with TemporaryDirectory(prefix="hybrid-attached-", ignore_cleanup_errors=True) as folder, progress.inside_embedded_file():
        files = _saved(source, Path(folder), options)
        for name, about, path, note in files[:MAX_LISTED]:
            if path is not None and objects.full():
                path, note = None, _FULL
            objects.attach(name, path, about and f"Description: {escape_inline_text(about)}")
            if note:
                objects.warn(note if note == _FULL else f"{name}: {note}")
            if path is None and note != _LOST:
                left.append(name[:100])
    if not files:
        return result
    if left:
        more = f" and {len(left) - 10} more" if len(left) > 10 else ""
        objects.warn(f"Files attached to this PDF were not converted: {', '.join(left[:10])}{more}.")
    if len(files) > MAX_LISTED:
        objects.warn(f"This PDF has more than {MAX_LISTED:,} attached files: the others are left out.")
    above = f"{result.markdown.rstrip()}\n\n---\n\n" if result.markdown.strip() else ""
    return replace(result, markdown=above + objects.place(objects.file_list()), warnings=(
        *(note if note != NO_TEXT_MESSAGE else "No text was found on the pages of this PDF." for note in result.warnings),
        *(note for note in objects.warnings if not note.endswith(PDF_DRAWINGS_WARNING))))  # the PDF around them has that note


def _saved(source, folder, options):
    """(name, description, path of its content or None, what is wrong with that) of every attached file."""
    import pypdfium2
    files, seen, saved = [], set(), 0
    with closing(pypdfium2.PdfDocument(str(source))) as pdf:
        file = open_readable_pdf(source, pdf)
        with source.open("rb") if file is source else file as stream:
            for name, about, content in _found(stream, pdf):
                progress.still_working()
                place = getattr(content, "objid", name)
                # The settings of the program that printed the PDF are no part of the document.
                if place in seen or not name and content is None or name.lower().endswith(".joboptions"):
                    continue
                seen |= {place, name}
                path, note = None, ""
                try:
                    suffix = _suffix(name, content)
                    if content is not None and suffix in _READ:
                        path = folder / f"{len(files)}{suffix}"
                        room = options.max_uncompressed_bytes - progress.shared_usage["attached bytes"]  # shared with PDFs inside this one
                        note = _save(stream, resolve1(content), path, min(room, MAX_FILE_SIZE_BYTES)) if room > 0 and saved < MAX_EMBEDDED_FILES else _FULL
                        saved += 1
                        progress.shared_usage["attached bytes"] += path.stat().st_size if path.exists() else 0  # also of one that is too large: fifty of them cost time
                except Exception as error:  # pdfminer has no common error for damaged files
                    if getattr(error, "errno", None) == ENOSPC:  # the disk is full
                        raise
                    note = _LOST
                files.append((name or "unnamed", _description(about, name), None if note in {_FULL, _LOST} else path, note))
                if len(files) > MAX_LISTED:
                    break
    return files


class _Parser(PDFParser):
    """Tells where the content of a stream starts instead of reading it: one file can be most of the PDF."""

    def do_keyword(self, pos, token):
        settings = self.curstack[-1][1] if self.curstack else None
        if token is not self.KEYWORD_STREAM or not isinstance(settings, dict) or "N" in settings or "W" in settings:  # lists of objects
            return super().do_keyword(pos, token)
        self.seek(pos)
        stream = PDFStream(settings, b"")
        stream.start = pos + len(self.nextline()[1])
        self.pop(1)
        self.add_results((pos, stream))


def _save(file, stream, path, room):
    """Write the content of a stream to ``path``, a piece at a time: a few kilobytes can unpack to gigabytes.

    Returns what is wrong with it, or "".
    """
    packed = [resolve1(name).name for name in _items(stream.get("Filter"))]
    predicted = any(resolve1((resolve1(one) or {}).get("Predictor")) not in {None, 1} for one in _items(stream.get("DecodeParms")))
    left = _end(file, stream) - stream.start
    file.seek(stream.start)  # only now: to look up a reference moves the place in the file
    if packed:
        head, left = file.read(2), left - 2
        if packed != ["FlateDecode"] or predicted or head[0] & 15 != 8 or int.from_bytes(head) % 31:
            return _LOST
    reader, size = zlib.decompressobj(-15), 0  # without the checksum, which no PDF reader asks for
    with path.open("wb") as output:
        while left > 0 and not reader.eof and (piece := file.read(min(left, 0x1000))):
            left -= len(piece)
            try:
                piece = reader.decompress(piece) if packed else piece
            except zlib.error:
                break
            size += len(piece)
            output.write(piece)
            if size > room:
                return _FULL
    return "" if reader.eof or not packed else _CUT if size else _LOST


def _end(file, stream):
    """Where the content of a stream ends, also when the PDF tells a wrong length."""
    length = resolve1(stream.get("Length"))
    if isinstance(length, int) and length >= 0:
        file.seek(stream.start + length)
        if file.read(20).lstrip().startswith(b"endstream"):
            return stream.start + length
    file.seek(stream.start)
    position, before = stream.start, b""
    while piece := file.read(0x100000):
        if (found := (before + piece).find(b"endstream")) >= 0:
            return position - len(before) + found
        position, before = position + len(piece), piece[-8:]
    return position


def _found(stream, pdf):
    """(name, what describes it, reference to the content or None) of every attached file; the same one can be in several places."""
    listed = 0
    with suppress(Exception):
        document = PDFDocument(_Parser(stream))
        with suppress(Exception):
            for spec, key in islice(_on_list(document), 10 * MAX_LISTED):
                listed += 1
                yield _parts(spec, key)
        with suppress(Exception):
            for spec in islice(_elsewhere(document), 10 * MAX_LISTED):
                yield _parts(spec)
    if listed < (count := pdf.count_attachments()):  # PDFium reads more of a damaged list: no file goes without a word
        for index in range(min(count, MAX_LISTED)):
            with suppress(RuntimeError):
                yield safe_file_name(pdf.get_attachment(index).get_name()) or "unnamed", None, None


def _on_list(document):
    """(file specification, name) of every file in the list of the document, which is a tree."""
    names = resolve1(document.catalog.get("Names"))
    nodes, seen = [names.get("EmbeddedFiles")] if isinstance(names, dict) else [], {}
    while nodes:
        node = _look(nodes.pop())
        if id(node) in seen:  # a tree that goes in circles
            continue
        seen[id(node)] = node  # kept, so that no other object gets its number
        if isinstance(node, list):
            nodes += node[::-1]
        elif isinstance(node, dict):
            entries = _items(node.get("Names"))
            yield from zip(entries[1::2], entries[::2])
            nodes.append(node.get("Kids"))


def _elsewhere(document):
    """The files that the document, a page or a note names as belonging to it, and those at a place on a page."""
    yield from _items(document.catalog.get("AF"))
    left = MAX_NOTES
    for page in PDFPage.create_pages(document):
        progress.still_working()
        with suppress(Exception):
            yield from _items(page.attrs.get("AF"))
            notes = _items(page.annots)[:left]
            left -= len(notes)
            for note in map(_look, notes):
                if not isinstance(note, dict):
                    continue
                yield from _items(note.get("AF"))
                spec = _look(note.get("FS")) if getattr(_look(note.get("Subtype")), "name", "") == "FileAttachment" else None
                if isinstance(spec, dict) and "EF" in spec:  # else its place on the page says all there is
                    yield spec


def _look(value):
    """What a reference stands for; None when that is damaged, for which pdfminer has no common error."""
    with suppress(Exception):
        return resolve1(value)


def _items(value):
    value = _look(value)
    return value if isinstance(value, list) else [] if value is None else [value]


def _parts(spec, key=b""):
    """(name, what describes it, reference to the content or None) of a file specification."""
    spec = _look(spec)
    spec = spec if isinstance(spec, dict) else {"F": spec}
    name = next(filter(None, (safe_file_name(_text(value, -4000)) for value in (*map(spec.get, _KEYS), key))), "")
    contents = _look(spec.get("EF"))
    content = next((contents[key] for key in _KEYS if key in contents), None) if isinstance(contents, dict) else None
    return name, spec.get("Desc"), content


def _description(value, name):
    text = _text(value)
    text = description_without_path(" ".join(text[:MAX_DESCRIPTION].split())) + "\u2026" * (len(text) > MAX_DESCRIPTION)
    return "" if text == name else text


def _text(value, end=4 * MAX_DESCRIPTION):
    """A string of a PDF; only its start, or its end for a negative number: a thousand files can share one of many megabytes."""
    with suppress(Exception):
        value = resolve1(value)
        mark = value[:2] if end < 0 and value[:2] in {b"\xff\xfe", b"\xfe\xff"} and len(value) > -end else b""
        return decode_pdf_string(value[:end] if end > 0 else mark + value[end:])
    return ""


def _suffix(name, content):
    """The ending that says how to read a file, which its type tells when the name has none."""
    found = re.search(r"\.\w{1,11}$", name)
    if found or content is None:
        return found[0].lower() if found else ""
    from .mail_reader import EXTENSION_BY_MIME_TYPE
    return EXTENSION_BY_MIME_TYPE.get(getattr(resolve1(resolve1(content).get("Subtype")), "name", "").lower(), "")
