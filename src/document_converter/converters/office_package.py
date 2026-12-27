"""Tell what an Office file really holds, check it, and bring its variants to one plain package shape."""
from pathlib import Path
import re
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile
import zlib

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
ZIPPED = frozenset({*VARIANTS, ".docx", ".xlsx", ".pptx", ".xlsb", ".odt", ".ods", ".odp", ".epub"})
_SAME_KIND = {**VARIANTS, ".dot": ".doc", ".xlt": ".xls", ".pps": ".ppt", ".pot": ".ppt", ".mhtml": ".mht"}
_SHEETS = frozenset({".xls", ".xlt", ".xlsb", ".xlsx", ".xlsm", ".xltx", ".xltm", ".ods"})
_WORDS = frozenset({".doc", ".dot", ".docx", ".docm", ".dotx", ".dotm", ".rtf", ".odt"})
_STREAMS = (("EncryptedPackage", None), ("WordDocument", ".doc"), ("Workbook", ".xls"), ("Book", ".xls"),
            ("PowerPoint Document", ".ppt"), ("__properties_version1.0", ".msg"))
_PARTS = (("word/", ".docx"), ("ppt/", ".pptx"), ("xl/workbook.bin", ".xlsb"), ("xl/", ".xlsx"))
_MIMETYPES = {b"application/vnd.oasis.opendocument.text": ".odt", b"application/vnd.oasis.opendocument.spreadsheet": ".ods",
              b"application/vnd.oasis.opendocument.presentation": ".odp", b"application/epub+zip": ".epub"}
_PAGE_START = re.compile(r"(?:<\?xml[^>]*>|<!--.*?-->|\s)*+<(?:!doctype\s+html|html|head|meta|title|style|body|table|div|p|font|center|h[1-6])\b",
                         re.I | re.S)
MAX_REPAIRED_XML = 32 * 1024 * 1024  # a larger part is more likely an attack than an accident
REPAIRED = "This file is damaged. What could still be read was converted; compare it with the original."
LOCKED = "This file is password-protected. Remove the password in Office, save it, and convert again."
DAMAGED = ("This file is damaged or incomplete, or is not the type its extension says. "
           "Try a fresh copy, or open and save it again in its own app.")


def _compound_format(source):
    """The format of an OLE compound file, the container of Office 97-2003 and Outlook."""
    import olefile
    try:
        with olefile.OleFileIO(str(source)) as container:
            names = {entry[0].lower() for entry in container.listdir()}
    except Exception as exc:  # olefile fails in many ways on damaged containers
        raise UnsupportedSource(DAMAGED) from exc
    for stream, kind in _STREAMS:
        if stream.lower() in names:
            if kind is None:
                raise UnsupportedSource(LOCKED)
            return kind


def _package_format(source):
    try:
        with ZipFile(source) as archive:
            names = archive.namelist()
            if "mimetype" in names and archive.getinfo("mimetype").file_size < 100:
                return _MIMETYPES.get(_salvaged(archive, "mimetype").strip().removesuffix(b"-template"))
    except Exception as exc:  # zipfile and zlib fail in many ways on damaged packages
        raise UnsupportedSource(DAMAGED) from exc
    return next((kind for prefix, kind in _PARTS if any(name.startswith(prefix) for name in names)), None)


def _text_format(head, extension):
    """Web applications export "Excel" and "Word" files that are web pages, mail archives or plain text."""
    if head[:2] in {b"\xff\xfe", b"\xfe\xff"}:
        text = head.decode("utf-16", "replace")
    elif b"\0" in head:
        return None
    else:
        text = head.removeprefix(b"\xef\xbb\xbf").decode("latin-1")
    if "urn:schemas-microsoft-com:office:spreadsheet" in text and re.search(r"<(?:\w+:)?Workbook\b", text):
        return ".xls"  # XML Spreadsheet 2003
    if extension == ".xml":
        return None
    if re.match(r"\s*(?:mime-version|content-type):", text, re.I):
        return ".mht"
    if _PAGE_START.match(text):
        return ".html"
    if extension in {".xls", ".xlt"} and re.match(r"\s*<\w", text) and re.search(r"<t(?:able|r|d)\b", text, re.I):
        return ".html"  # an export that starts in the middle of a page
    if text.strip() and extension in {".xls", ".xlt"}:
        return ".tsv" if "\t" in text else ".csv"
    return ".txt" if text.strip() and extension in {".doc", ".dot"} else None


def real_format(source: Path, extension: str) -> str:
    """The format the bytes show; Office opens files under a wrong Office extension without a word."""
    with source.open("rb") as stream:
        head = stream.read(8192)
    if head.startswith(_OLE):
        kind = _compound_format(source)
    elif extension == ".xml":
        kind = _text_format(head, extension)
    elif extension not in _SHEETS | _WORDS | {*_SAME_KIND, ".ppt", ".pptx", ".odp", ".epub"}:
        kind = None
    elif head.startswith(b"PK\3\4"):
        kind = _package_format(source)
    elif head.startswith(b"{\\rtf"):
        kind = ".rtf"
    elif head.startswith(b"%PDF"):
        kind = ".pdf"
    elif head[:1] == b"\x09" and head[1:2] in {b"\0", b"\2", b"\4", b"\x08"} and head[3:4] == b"\0":
        kind = ".xls"  # Excel 2 to 4 wrote no container
    elif head[:2] in {b"\x9b\xa5", b"\xdb\xa5", b"\xdc\xa5"}:
        kind = ".doc"  # neither did Word 2
    else:
        kind = _text_format(head, extension)
    return extension if kind is None or kind == _SAME_KIND.get(extension, extension) else kind


def check_archive(source: Path, options):
    """Refuse locked, damaged or oversized packages with a reason the user can act on."""
    try:
        with ZipFile(source) as archive:
            entries = archive.infolist()
    except Exception as exc:
        raise UnsupportedSource(DAMAGED) from exc
    if len(entries) > options.max_archive_entries or sum(entry.file_size for entry in entries) > options.max_uncompressed_bytes:
        raise UnsupportedSource("This file unpacks to more data than the app allows. Split it into smaller files.")
    if any(entry.flag_bits & 1 for entry in entries):
        raise UnsupportedSource("This file is password-protected. Remove the password and convert again.")


def _salvaged(archive, entry):
    """What can still be read of a member with a wrong checksum or a damaged stream."""
    data = bytearray()
    try:
        with archive.open(entry) as stream:
            stream._expected_crc = None  # zipfile would keep the last block to itself
            while block := stream.read(65536):
                data += block
    except (BadZipFile, NotImplementedError, OSError, EOFError, zlib.error):
        pass
    return bytes(data)


_SHAPES = ('<p:%s xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
           'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/>'
           '<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld></p:%s>')
# What stands for a part of a presentation of which nothing can be read.
_EMPTY_PARTS = ((r"^ppt/.*\.rels$", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'),
                *((rf"^ppt/{folder}/[^/]+\.xml$", _SHAPES % (tag, tag)) for folder, tag in (
                    ("slides", "sld"), ("slideLayouts", "sldLayout"), ("slideMasters", "sldMaster"))))


_RELATION = {"Id", "Type", "Target"}  # what every relation has


def _is_sound(data):
    from lxml import etree
    try:
        etree.fromstring(data, etree.XMLParser(resolve_entities=False))
    except etree.XMLSyntaxError:
        return False
    return True


def repaired_package(source: Path, folder: Path) -> Path | None:
    """A copy without the damage that stops the parsers, or None when the package itself is sound."""
    from lxml import etree
    copy, damaged = folder / ("repaired" + source.suffix.lower()), False
    with ZipFile(source) as archive, ZipFile(copy, "w", ZIP_DEFLATED) as output:
        for entry in archive.infolist():
            try:
                data = archive.read(entry)
            except (BadZipFile, NotImplementedError, OSError, EOFError, zlib.error):
                data, damaged = _salvaged(archive, entry), True
            if entry.filename.endswith((".xml", ".rels", ".opf")):
                data = _STRICT.sub(rb"http://schemas.openxmlformats.org/\1/2006/", data)
                empty = next((text for pattern, text in _EMPTY_PARTS if re.search(pattern, entry.filename)), None)
                try:
                    root = etree.fromstring(data, etree.XMLParser(resolve_entities=False))
                    broken = (empty and root.tag != etree.fromstring(empty).tag
                              or entry.filename.endswith(".rels") and any(not _RELATION <= {*node.attrib} for node in root.iterchildren(etree.Element)))
                except etree.XMLSyntaxError:
                    broken = True
                if broken:
                    if len(data) > MAX_REPAIRED_XML:
                        raise UnsupportedSource(DAMAGED) from None
                    damaged = True
                    try:
                        root = etree.fromstring(data, etree.XMLParser(resolve_entities=False, recover=True))
                    except etree.XMLSyntaxError:  # nothing of it is left
                        root = None
                    if root is not None:
                        odd = "//*" if entry.filename.endswith(".rels") else "//*[contains(local-name(), ':') or @*[contains(local-name(), ':')]]"
                        for node in root.xpath(odd):
                            for name in [name for name in node.attrib if ":" in name.rpartition("}")[2]]:
                                del node.attrib[name]
                            lost = entry.filename.endswith(".rels") and not _RELATION <= {*node.attrib}
                            # A name such as "a:b:c" and a relation without its target stop the next parser.
                            if node.getparent() is not None and (lost or ":" in node.tag.rpartition("}")[2]):
                                node.getparent().remove(node)
                    if empty and (root is None or root.tag != etree.fromstring(empty).tag):
                        data = empty.encode()  # one slide is lost, not the deck
                    elif root is None:
                        continue
                    else:
                        data = etree.tostring(root, xml_declaration=True, encoding="UTF-8")
                        root = node = None  # not two trees of a large part at a time
                        if not _is_sound(data):  # the parser repairs less than it reads
                            if not empty:
                                continue
                            data = empty.encode()
            output.writestr(entry.filename, data)
    return copy if damaged else None


def plain_package(source: Path, folder: Path) -> Path:
    """Return ``source``, or a rewritten copy in ``folder`` when it is a variant or Strict file."""
    suffix = source.suffix.lower()
    target = VARIANTS.get(suffix, suffix)
    with ZipFile(source) as archive:
        try:
            strict = "_rels/.rels" in archive.namelist() and _STRICT.search(archive.read("_rels/.rels"))
        except Exception as exc:
            raise UnsupportedSource(DAMAGED) from exc
        if target == suffix and not strict:
            return source
        copy = folder / ("document" + target)
        with ZipFile(copy, "w", ZIP_DEFLATED) as output:
            for entry in archive.infolist():
                try:
                    data = archive.read(entry)
                except Exception as exc:
                    raise UnsupportedSource(DAMAGED) from exc
                if entry.filename == "[Content_Types].xml":
                    data = _VARIANT_TYPE.sub(_MAIN_TYPE[target], data)
                if strict and entry.filename.endswith((".xml", ".rels")):
                    data = _STRICT.sub(rb"http://schemas.openxmlformats.org/\1/2006/", data)
                output.writestr(entry.filename, data)
    return copy
