"""Check Office files before parsing and bring their variants to one plain package shape."""
from pathlib import Path
import re
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile

from ..core.models import UnsupportedSource

# Macro-enabled files and templates hold the same document parts; the parsers only
# reject their extension or content type. Macros are never read or run.
VARIANTS = {
    ".docm": ".docx", ".dotx": ".docx", ".dotm": ".docx",
    ".xlsm": ".xlsx", ".xltx": ".xlsx", ".xltm": ".xlsx",
    ".pptm": ".pptx", ".ppsx": ".pptx", ".ppsm": ".pptx", ".potx": ".pptx", ".potm": ".pptx",
}
_MAIN_TYPE = {
    ".docx": b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
    ".xlsx": b"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    ".pptx": b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
}
_VARIANT_TYPE = re.compile(
    rb"application/vnd\.(?:ms-(?:word|excel|powerpoint)\.[A-Za-z.]*macroEnabled"
    rb"|openxmlformats-officedocument\.(?:wordprocessingml\.template|spreadsheetml\.template"
    rb"|presentationml\.(?:template|slideshow)))\.main\+xml")
# Strict Open XML (ISO 29500) is the same schema under other namespace names.
_STRICT = re.compile(rb"http://purl\.oclc\.org/ooxml/(\w+)/")
_OLE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def check_archive(source: Path, options):
    """Refuse locked, legacy, damaged or oversized containers with a reason the user can act on."""
    with source.open("rb") as stream:
        head = stream.read(8)
        if head == _OLE:
            if "EncryptedPackage".encode("utf-16-le") in stream.read():
                raise UnsupportedSource("This file is password-protected. Remove the password in Office, save it, and convert again.")
            raise UnsupportedSource("This is a legacy Office file (.doc, .xls or .ppt) under a newer extension. "
                                    "Open it in Office or LibreOffice, save it in the current format, and convert again.")
    try:
        with ZipFile(source) as archive:
            entries = archive.infolist()
    except (BadZipFile, NotImplementedError) as exc:
        raise UnsupportedSource("This file is damaged or incomplete, or is not the type its extension says. "
                                "Try a fresh copy, or open and save it again in its own app.") from exc
    if len(entries) > options.max_archive_entries or sum(entry.file_size for entry in entries) > options.max_uncompressed_bytes:
        raise UnsupportedSource("This file unpacks to more data than the app allows. Split it into smaller files.")
    if any(entry.flag_bits & 1 for entry in entries):
        raise UnsupportedSource("This file is password-protected. Remove the password and convert again.")


def plain_package(source: Path, folder: Path) -> Path:
    """Return ``source``, or a rewritten copy in ``folder`` when it is a variant or Strict file."""
    suffix = source.suffix.lower()
    target = VARIANTS.get(suffix, suffix)
    with ZipFile(source) as archive:
        strict = "_rels/.rels" in archive.namelist() and _STRICT.search(archive.read("_rels/.rels"))
        if target == suffix and not strict:
            return source
        copy = folder / ("document" + target)
        with ZipFile(copy, "w", ZIP_DEFLATED) as output:
            for entry in archive.infolist():
                data = archive.read(entry)
                if entry.filename == "[Content_Types].xml":
                    data = _VARIANT_TYPE.sub(_MAIN_TYPE[target], data)
                if strict and entry.filename.endswith((".xml", ".rels")):
                    data = _STRICT.sub(rb"http://schemas.openxmlformats.org/\1/2006/", data)
                output.writestr(entry.filename, data)
    return copy
