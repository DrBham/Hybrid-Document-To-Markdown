"""The files attached to a PDF: those in the list that PDF readers show, at a place on a page, or only named somewhere.

``append_attached_files`` converts them and puts them at the end of the result of ``pdf_converter``.
"""
from contextlib import closing, suppress
from dataclasses import replace
from errno import ENOSPC
from itertools import islice
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from typing import NamedTuple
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

MAX_LISTED_FILES = 1000
MAX_DESCRIPTION_LENGTH = 10_000
MAX_FILE_NAME_BYTES = 4000
MAX_ANNOTATIONS = 1_000_000  # on all pages: a small PDF can give each of its pages the same long list
_CONVERTED_SUFFIXES = {*SUPPORTED_FORMATS, *MIME_TYPES, ".emf", ".wmf"}
_FILE_NAME_KEYS = ("UF", "F", "Unix", "Mac", "DOS")  # of a file specification, the best one first
_READ_SIZE = 0x1000
_SEARCH_SIZE = 0x100000
NO_TEXT_MESSAGE = "No text was found in this file."
_TOO_LARGE_MESSAGE = "Some files attached to this PDF are too large, or too many: they are only named."
_DAMAGED_MESSAGE = ("this attached file is damaged, or locked with a password. "
                    "Save it from a PDF reader and convert that copy.")
_INCOMPLETE_MESSAGE = "this attached file is damaged: a part of it may be missing."


class _AttachedFile(NamedTuple):
    name: str
    description: str
    path: Path | None  # of its content, or None when that is not converted
    problem: str  # what is wrong with the content, or ""


def append_attached_files(result, source, options):
    """The result with the files attached to its PDF at the end, like the files inside a Word document."""
    embedded, unconverted_names = EmbeddedFiles(options), []
    # Saved first and converted when the PDF is closed: neither it nor another file is in the memory then.
    with (TemporaryDirectory(prefix="hybrid-attached-", ignore_cleanup_errors=True) as folder,
          progress.inside_embedded_file()):
        files = _save_attached_files(source, Path(folder), options)
        for name, description, path, problem in files[:MAX_LISTED_FILES]:
            if path is not None and embedded.full():
                path, problem = None, _TOO_LARGE_MESSAGE
            embedded.attach(name, path, description and f"Description: {escape_inline_text(description)}")
            if problem:
                embedded.warn(problem if problem == _TOO_LARGE_MESSAGE else f"{name}: {problem}")
            if path is None and problem != _DAMAGED_MESSAGE:
                unconverted_names.append(name[:100])
    if not files:
        return result
    if unconverted_names:
        more = f" and {len(unconverted_names) - 10} more" if len(unconverted_names) > 10 else ""
        embedded.warn(f"Files attached to this PDF were not converted: {', '.join(unconverted_names[:10])}{more}.")
    if len(files) > MAX_LISTED_FILES:
        embedded.warn(f"This PDF has more than {MAX_LISTED_FILES:,} attached files: the others are left out.")
    markdown = f"{result.markdown.rstrip()}\n\n---\n\n" if result.markdown.strip() else ""
    markdown += embedded.place(embedded.file_list())  # first: this can add warnings
    warnings = [warning if warning != NO_TEXT_MESSAGE else "No text was found on the pages of this PDF."
                for warning in result.warnings]
    # The PDF around the attached files has the note about drawings already.
    warnings += [warning for warning in embedded.warnings if not warning.endswith(PDF_DRAWINGS_WARNING)]
    return replace(result, markdown=markdown, warnings=tuple(warnings))


def _save_attached_files(source, folder, options):
    """Every attached file as an _AttachedFile, its content saved in ``folder`` when the app can convert it."""
    import pypdfium2
    files, seen, saved_count = [], set(), 0
    with closing(pypdfium2.PdfDocument(str(source))) as pdfium_document:
        readable_pdf = open_readable_pdf(source, pdfium_document)
        with source.open("rb") if readable_pdf is source else readable_pdf as pdf_file:
            for name, raw_description, content in _find_attached_files(pdf_file, pdfium_document):
                progress.still_working()
                content_id = getattr(content, "objid", name)
                # The settings of the program that printed the PDF are no part of the document.
                if content_id in seen or not name and content is None or name.lower().endswith(".joboptions"):
                    continue
                seen |= {content_id, name}
                path, problem = None, ""
                try:
                    suffix = _find_suffix(name, content)
                    if content is not None and suffix in _CONVERTED_SUFFIXES:
                        path = folder / f"{len(files)}{suffix}"
                        # The limit is shared with the PDFs inside this one.
                        free_bytes = options.max_uncompressed_bytes - progress.shared_usage["attached bytes"]
                        if free_bytes > 0 and saved_count < MAX_EMBEDDED_FILES:
                            max_bytes = min(free_bytes, MAX_FILE_SIZE_BYTES)
                            problem = _save_stream(pdf_file, resolve1(content), path, max_bytes)
                        else:
                            problem = _TOO_LARGE_MESSAGE
                        saved_count += 1
                        # One that is too large counts too: fifty of them cost time.
                        progress.shared_usage["attached bytes"] += path.stat().st_size if path.exists() else 0
                except Exception as error:  # pdfminer has no common error for damaged files
                    is_disk_full = getattr(error, "errno", None) == ENOSPC
                    if is_disk_full:
                        raise
                    problem = _DAMAGED_MESSAGE
                if problem in {_TOO_LARGE_MESSAGE, _DAMAGED_MESSAGE}:
                    path = None
                files.append(_AttachedFile(name or "unnamed", _read_description(raw_description, name), path, problem))
                if len(files) > MAX_LISTED_FILES:
                    break
    return files


class _StreamPositionParser(PDFParser):
    """Tells where the content of a stream starts instead of reading it: one file can be most of the PDF."""

    def do_keyword(self, pos, token):
        attributes = self.curstack[-1][1] if self.curstack else None
        # Streams with these keys hold objects or the list of objects: pdfminer needs their content.
        if (token is not self.KEYWORD_STREAM or not isinstance(attributes, dict)
                or "N" in attributes or "W" in attributes):
            return super().do_keyword(pos, token)
        self.seek(pos)
        stream = PDFStream(attributes, b"")
        stream.start = pos + len(self.nextline()[1])
        self.pop(1)
        self.add_results((pos, stream))


def _save_stream(pdf_file, stream, path, max_bytes):
    """Write the content of a stream to ``path``, a piece at a time: a few kilobytes can unpack to gigabytes.

    Returns what is wrong with it, or "".
    """
    filters = [resolve1(name).name for name in _as_list(stream.get("Filter"))]
    has_predictor = any(resolve1((resolve1(parameters) or {}).get("Predictor")) not in {None, 1}
                        for parameters in _as_list(stream.get("DecodeParms")))
    remaining_bytes = _find_stream_end(pdf_file, stream) - stream.start
    pdf_file.seek(stream.start)  # only now: to look up a reference moves the place in the file
    if filters:
        zlib_header = pdf_file.read(2)
        remaining_bytes -= 2
        if (filters != ["FlateDecode"] or has_predictor
                or zlib_header[0] & 15 != 8 or int.from_bytes(zlib_header) % 31 != 0):
            return _DAMAGED_MESSAGE
    decompressor = zlib.decompressobj(-15)  # without the checksum, which no PDF reader asks for
    written_bytes = 0
    with path.open("wb") as output:
        while remaining_bytes > 0 and not decompressor.eof and (
                piece := pdf_file.read(min(remaining_bytes, _READ_SIZE))):
            remaining_bytes -= len(piece)
            try:
                piece = decompressor.decompress(piece) if filters else piece
            except zlib.error:
                break
            written_bytes += len(piece)
            output.write(piece)
            if written_bytes > max_bytes:
                return _TOO_LARGE_MESSAGE
    if decompressor.eof or not filters:
        return ""
    return _INCOMPLETE_MESSAGE if written_bytes else _DAMAGED_MESSAGE


def _find_stream_end(pdf_file, stream):
    """The offset at which the content of a stream ends, also when the PDF tells a wrong length."""
    length = resolve1(stream.get("Length"))
    if isinstance(length, int) and length >= 0:
        pdf_file.seek(stream.start + length)
        if pdf_file.read(20).lstrip().startswith(b"endstream"):
            return stream.start + length
    pdf_file.seek(stream.start)
    offset, previous_end = stream.start, b""  # the keyword can lie across two pieces
    while piece := pdf_file.read(_SEARCH_SIZE):
        if (index := (previous_end + piece).find(b"endstream")) >= 0:
            return offset - len(previous_end) + index
        offset, previous_end = offset + len(piece), piece[-8:]
    return offset


def _find_attached_files(pdf_file, pdfium_document):
    """Yield (name, raw description, reference to the content or None) of every attached file.

    The same file can be in several places.
    """
    listed_count = 0
    with suppress(Exception):
        document = PDFDocument(_StreamPositionParser(pdf_file))
        with suppress(Exception):
            for specification, name in islice(_find_listed_files(document), 10 * MAX_LISTED_FILES):
                listed_count += 1
                yield _read_file_specification(specification, name)
        with suppress(Exception):
            for specification in islice(_find_unlisted_files(document), 10 * MAX_LISTED_FILES):
                yield _read_file_specification(specification)
    attachment_count = pdfium_document.count_attachments()
    if listed_count < attachment_count:  # PDFium reads more of a damaged list: no file goes without a word
        for index in range(min(attachment_count, MAX_LISTED_FILES)):
            with suppress(RuntimeError):
                yield safe_file_name(pdfium_document.get_attachment(index).get_name()) or "unnamed", None, None


def _find_listed_files(document):
    """Yield (file specification, name) of every file in the list of the document, which is a tree."""
    names = resolve1(document.catalog.get("Names"))
    nodes = [names.get("EmbeddedFiles")] if isinstance(names, dict) else []
    seen_by_id = {}  # the objects themselves are kept, so that no other one gets the same id
    while nodes:
        node = _resolve_or_none(nodes.pop())
        if id(node) in seen_by_id:  # a tree that goes in circles
            continue
        seen_by_id[id(node)] = node
        if isinstance(node, list):
            nodes += node[::-1]
        elif isinstance(node, dict):
            names_and_files = _as_list(node.get("Names"))
            yield from zip(names_and_files[1::2], names_and_files[::2])
            nodes.append(node.get("Kids"))


def _find_unlisted_files(document):
    """Yield the specifications of files outside the list.

    The document, a page or an annotation can name files as belonging to it, and a file can have a place on a page.
    """
    yield from _as_list(document.catalog.get("AF"))
    remaining_annotations = MAX_ANNOTATIONS
    for page in PDFPage.create_pages(document):
        progress.still_working()
        with suppress(Exception):
            yield from _as_list(page.attrs.get("AF"))
            annotations = _as_list(page.annots)[:remaining_annotations]
            remaining_annotations -= len(annotations)
            for annotation in map(_resolve_or_none, annotations):
                if not isinstance(annotation, dict):
                    continue
                yield from _as_list(annotation.get("AF"))
                if getattr(_resolve_or_none(annotation.get("Subtype")), "name", "") != "FileAttachment":
                    continue
                specification = _resolve_or_none(annotation.get("FS"))
                # Without content its place on the page says all there is.
                if isinstance(specification, dict) and "EF" in specification:
                    yield specification


def _resolve_or_none(value):
    """What a reference stands for; None when that is damaged, for which pdfminer has no common error."""
    with suppress(Exception):
        return resolve1(value)


def _as_list(value):
    """A value of a PDF that can be a list, a single item or missing, as a list."""
    value = _resolve_or_none(value)
    if isinstance(value, list):
        return value
    return [] if value is None else [value]


def _read_file_specification(specification, listed_name=b""):
    """(name, raw description, reference to the content or None) of a file specification."""
    specification = _resolve_or_none(specification)
    if not isinstance(specification, dict):
        specification = {"F": specification}
    raw_names = [*map(specification.get, _FILE_NAME_KEYS), listed_name]
    names = (safe_file_name(_read_string(raw_name, -MAX_FILE_NAME_BYTES)) for raw_name in raw_names)
    name = next(filter(None, names), "")
    contents = _resolve_or_none(specification.get("EF"))
    content = None
    if isinstance(contents, dict):
        content = next((contents[key] for key in _FILE_NAME_KEYS if key in contents), None)
    return name, specification.get("Desc"), content


def _read_description(raw_description, name):
    """The description of a file on one line and without paths; "" when it only repeats the name."""
    text = _read_string(raw_description)
    is_cut = len(text) > MAX_DESCRIPTION_LENGTH
    text = description_without_path(" ".join(text[:MAX_DESCRIPTION_LENGTH].split())) + ("\u2026" if is_cut else "")
    return "" if text == name else text


def _read_string(value, max_bytes=4 * MAX_DESCRIPTION_LENGTH):
    """The start of a string of a PDF, or its end when ``max_bytes`` is negative.

    Not the whole one: a thousand files can share a string of many megabytes.
    """
    with suppress(Exception):
        value = resolve1(value)
        if max_bytes > 0:
            return decode_pdf_string(value[:max_bytes])
        is_cut_utf16 = value[:2] in {b"\xff\xfe", b"\xfe\xff"} and len(value) > -max_bytes
        byte_order_mark = value[:2] if is_cut_utf16 else b""
        return decode_pdf_string(byte_order_mark + value[max_bytes:])
    return ""


def _find_suffix(name, content):
    """The ending that says how to read a file, which its type tells when the name has none."""
    suffix = re.search(r"\.\w{1,11}$", name)
    if suffix or content is None:
        return suffix[0].lower() if suffix else ""
    from .mail_reader import EXTENSION_BY_MIME_TYPE
    mime_type = getattr(resolve1(resolve1(content).get("Subtype")), "name", "").lower()
    return EXTENSION_BY_MIME_TYPE.get(mime_type, "")
