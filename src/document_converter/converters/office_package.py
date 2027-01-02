"""Finds out what an Office file really holds, checks it, and repairs or rewrites it so that the parsers can read it.

core.router uses it before every conversion of an Office file. The other converters take from it the messages for files
that cannot be read, and open_compound_file for the files of Office 97-2003.
"""
from pathlib import Path
import re
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile
import zlib

from ..core.models import UnsupportedSource

# Macro-enabled files and slide shows hold the same document parts; the parsers only
# reject their extension or content type. Macros are never read or run.
VARIANTS = {
    ".docm": ".docx", ".xlsm": ".xlsx", ".pptm": ".pptx", ".ppsx": ".pptx", ".ppsm": ".pptx",
}
_MAIN_CONTENT_TYPE = {
    ".docx": b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
    ".xlsx": b"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    ".pptx": b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
}
_VARIANT_CONTENT_TYPE_PATTERN = re.compile(
    rb"application/vnd\.(?:ms-(?:word|excel|powerpoint)\.[A-Za-z.]*macroEnabled"
    rb"|openxmlformats-officedocument\.presentationml\.slideshow)\.main\+xml")
# Strict Open XML (ISO 29500) is the same schema under other namespace names.
_STRICT_NAMESPACE_PATTERN = re.compile(rb"http://purl\.oclc\.org/ooxml/(\w+)/")
_TRANSITIONAL_NAMESPACE = rb"http://schemas.openxmlformats.org/\1/2006/"
# What damage in one member of a package raises.
_DAMAGE_ERRORS = BadZipFile, NotImplementedError, OSError, EOFError, UnicodeDecodeError, zlib.error
_OLE_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
ZIP_BASED_EXTENSIONS = frozenset({*VARIANTS, ".docx", ".xlsx", ".pptx", ".epub"})
_SAME_FORMAT = {**VARIANTS, ".pps": ".ppt", ".mhtml": ".mht"}  # {extension: the one that stands for its format}
_SPREADSHEET_EXTENSIONS = frozenset({".xls", ".xlsx", ".xlsm"})
_WORD_EXTENSIONS = frozenset({".doc", ".docx", ".docm", ".rtf"})
ENCRYPTED_FORMAT = ".encrypted"  # a package that is locked with a password
# (stream of a compound file, format that has it); the first match counts.
_FORMAT_BY_STREAM = (
    ("EncryptedPackage", ENCRYPTED_FORMAT),
    ("WordDocument", ".doc"),
    ("Workbook", ".xls"),
    ("Book", ".xls"),
    ("PowerPoint Document", ".ppt"),
    ("__properties_version1.0", ".msg"),
)
# (folder in a package, format that has it)
_FORMAT_BY_FOLDER = (("word/", ".docx"), ("ppt/", ".pptx"), ("xl/", ".xlsx"))
_HTML_START_PATTERN = re.compile(
    r"(?:<\?xml[^>]*>|<!--.*?-->|\s)*+"
    r"<(?:!doctype\s+html|html|head|meta|title|style|body|table|div|p|font|center|h[1-6])\b", re.I | re.S)
MAX_REPAIRED_XML = 32 * 1024 * 1024  # bytes; a larger part is more likely an attack than an accident
REPAIRED_WARNING = "This file is damaged. What could still be read was converted; compare it with the original."
PASSWORD_NEEDED_MESSAGE = "This file is password-protected. Remove the password in Office, save it, and convert again."
WRONG_PASSWORD_MESSAGE = "The password was not right. Type it again."
UNKNOWN_ENCRYPTION_MESSAGE = ("This file is password-protected in a way this app does not know. "
                              "Save a copy without the password and convert again.")
RIGHTS_MANAGED_MESSAGE = ("This file is locked to certain accounts or a certificate (rights management), "
                          "not with a password. "
                          "Open it in Office, save a copy without the protection, and convert that.")
DAMAGED_MESSAGE = ("This file is damaged or incomplete, or is not the type its extension says. "
                   "Try a fresh copy, or open and save it again in its own app.")


# The real format --------------------------------------------------------------------------------------------

def open_compound_file(source):
    """An open OLE compound file. No stream is longer than the file: a hostile one links its sectors in a circle."""
    import olefile
    container = olefile.OleFileIO(source)
    for entry in filter(None, container.direntries):
        entry.size = min(entry.size, container._filesize)
    return container


def _detect_compound_format(source):
    """The format of an OLE compound file, the container of Office 97-2003 and Outlook; None for an unknown one."""
    try:
        with open_compound_file(str(source)) as container:
            names = {path[0].lower() for path in container.listdir()}
    except Exception as exc:  # olefile fails in many ways on damaged containers
        raise UnsupportedSource(DAMAGED_MESSAGE) from exc
    if "\tdrmcontent" in names or "encryptedpackage" in names and "encryptioninfo" not in names:
        raise UnsupportedSource(RIGHTS_MANAGED_MESSAGE)  # the rest of an old file is only a page that says so
    return next((file_format for stream, file_format in _FORMAT_BY_STREAM if stream.lower() in names), None)


def _detect_package_format(source):
    """The format of a ZIP package: EPUB by its mimetype member, Office by its folders; None for an unknown one."""
    try:
        with ZipFile(source) as archive:
            names = archive.namelist()
            if "mimetype" in names and archive.getinfo("mimetype").file_size < 100:
                is_epub = _read_damaged_entry(archive, "mimetype").strip() == b"application/epub+zip"
                return ".epub" if is_epub else None
    except Exception as exc:  # zipfile and zlib fail in many ways on damaged packages
        raise UnsupportedSource(DAMAGED_MESSAGE) from exc
    return next((file_format for folder, file_format in _FORMAT_BY_FOLDER
                 if any(name.startswith(folder) for name in names)), None)


def _detect_text_format(head, extension):
    """The format of a text file with an Office extension, or None.

    Web applications export "Excel" and "Word" files that are web pages, mail archives or plain text.
    """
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
    if _HTML_START_PATTERN.match(text):
        return ".html"
    if extension == ".xls" and re.match(r"\s*<\w", text) and re.search(r"<t(?:able|r|d)\b", text, re.I):
        return ".html"  # an export that starts in the middle of a page
    if text.strip() and extension == ".xls":
        return ".tsv" if "\t" in text else ".csv"
    return ".txt" if text.strip() and extension == ".doc" else None


def detect_real_format(source: Path, extension: str) -> str:
    """The extension of the format that the bytes show, or ``extension`` itself when they show no other one.

    Office opens a file with the extension of another Office format without a warning, so people have such files.
    """
    with source.open("rb") as stream:
        head = stream.read(8192)
    # The first record of Excel 2 to 4, which wrote no container: number 9, a version, and a length below 256.
    is_early_excel = head[:1] == b"\x09" and head[1:2] in {b"\0", b"\2", b"\4", b"\x08"} and head[3:4] == b"\0"
    # The magic numbers of Word 2 and its time, which wrote no container either.
    is_early_word = head[:2] in {b"\x9b\xa5", b"\xdb\xa5", b"\xdc\xa5"}
    if head.startswith(_OLE_SIGNATURE):
        real_format = _detect_compound_format(source)
    elif extension == ".xml":
        real_format = _detect_text_format(head, extension)
    elif extension not in _SPREADSHEET_EXTENSIONS | _WORD_EXTENSIONS | {*_SAME_FORMAT, ".ppt", ".pptx", ".epub"}:
        real_format = None
    elif head.startswith(b"PK\3\4"):
        real_format = _detect_package_format(source)
    elif head.startswith(b"{\\rtf"):
        real_format = ".rtf"
    elif head.startswith(b"%PDF"):
        real_format = ".pdf"
    elif is_early_excel:
        real_format = ".xls"
    elif is_early_word:
        real_format = ".doc"
    else:
        real_format = _detect_text_format(head, extension)
    is_as_named = real_format is None or real_format == _SAME_FORMAT.get(extension, extension)
    return extension if is_as_named else real_format


def check_archive(source: Path, options):
    """Refuse locked, damaged or oversized packages with a reason the user can act on."""
    try:
        with ZipFile(source) as archive:
            entries = archive.infolist()
    except Exception as exc:
        raise UnsupportedSource(DAMAGED_MESSAGE) from exc
    unpacked_size = sum(entry.file_size for entry in entries)
    if len(entries) > options.max_archive_entries or unpacked_size > options.max_uncompressed_bytes:
        raise UnsupportedSource("This file unpacks to more data than the app allows. Split it into smaller files.")
    if any(entry.flag_bits & 1 for entry in entries):
        raise UnsupportedSource("This file is password-protected. Remove the password and convert again.")


# Damaged packages -------------------------------------------------------------------------------------------

def _read_damaged_entry(archive, entry):
    """What can still be read of a member with a wrong checksum or a damaged stream."""
    data = bytearray()
    try:
        with archive.open(entry) as stream:
            stream._expected_crc = None  # a wrong checksum would make zipfile fail in place of the last block
            while block := stream.read(65536):
                data += block
    except _DAMAGE_ERRORS:
        pass
    return bytes(data)


# A slide, layout or master without any shape; the two places are for the name of its root element.
_EMPTY_SLIDE_XML = ('<p:%s xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree>'
                    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
                    '</p:spTree></p:cSld></p:%s>')
# (pattern of its name, XML) that stands for a part of a presentation of which nothing can be read.
_EMPTY_PART_BY_PATTERN = (
    (r"^ppt/.*\.rels$", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'),
    (r"^ppt/slides/[^/]+\.xml$", _EMPTY_SLIDE_XML % ("sld", "sld")),
    (r"^ppt/slideLayouts/[^/]+\.xml$", _EMPTY_SLIDE_XML % ("sldLayout", "sldLayout")),
    (r"^ppt/slideMasters/[^/]+\.xml$", _EMPTY_SLIDE_XML % ("sldMaster", "sldMaster")),
)
_REQUIRED_RELATIONSHIP_ATTRIBUTES = {"Id", "Type", "Target"}


def repair_package(source: Path, folder: Path) -> Path | None:
    """A copy without the damage that stops the parsers, or None when the package itself is sound."""
    repaired_copy = folder / ("repaired" + source.suffix.lower())
    is_damaged = False
    with ZipFile(source) as archive, ZipFile(repaired_copy, "w", ZIP_DEFLATED) as output:
        for entry in archive.infolist():
            name = entry.filename
            try:
                data = archive.read(entry)
            except _DAMAGE_ERRORS:
                data = _read_damaged_entry(archive, entry)
                is_damaged = True
            if name.endswith((".xml", ".rels", ".opf")):
                data = _STRICT_NAMESPACE_PATTERN.sub(_TRANSITIONAL_NAMESPACE, data)
                empty_part = next((xml for pattern, xml in _EMPTY_PART_BY_PATTERN if re.search(pattern, name)), None)
                if _is_broken(data, name, empty_part):
                    is_damaged = True
                    data = _repair_xml(data, name, empty_part)
                    if data is None:
                        continue
            output.writestr(name, data)
    return repaired_copy if is_damaged else None


def _is_broken(data, name, empty_part):
    """Whether a part is no XML, has another root element than its empty form, or lists incomplete relationships."""
    from lxml import etree
    try:
        root = etree.fromstring(data, etree.XMLParser(resolve_entities=False))
    except etree.XMLSyntaxError:
        return True
    if empty_part and root.tag != etree.fromstring(empty_part).tag:
        return True
    return name.endswith(".rels") and any(not _REQUIRED_RELATIONSHIP_ATTRIBUTES <= {*node.attrib}
                                          for node in root.iterchildren(etree.Element))


def _repair_xml(data, name, empty_part):
    """What is readable of a broken part as sound XML, its empty form, or None when it has to be left out."""
    from lxml import etree
    if len(data) > MAX_REPAIRED_XML:
        raise UnsupportedSource(DAMAGED_MESSAGE)
    try:
        root = etree.fromstring(data, etree.XMLParser(resolve_entities=False, recover=True))
    except etree.XMLSyntaxError:  # nothing of it is left
        root = None
    if root is not None:
        _remove_invalid_names(root, is_relationships=name.endswith(".rels"))
    if empty_part and (root is None or root.tag != etree.fromstring(empty_part).tag):
        return empty_part.encode()  # one slide is lost, not the deck
    if root is None:
        return None
    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8")
    root = None  # frees the memory: the check below builds the tree of a large part again
    if _is_well_formed(data):  # lxml can read errors that it does not repair, and writes them again
        return data
    return empty_part.encode() if empty_part else None


def _remove_invalid_names(root, is_relationships):
    """Take out what stops the next parser: names such as "a:b:c", and relationships without their target."""
    has_invalid_name = "//*[contains(local-name(), ':') or @*[contains(local-name(), ':')]]"
    for node in root.xpath("//*" if is_relationships else has_invalid_name):
        for name in [name for name in node.attrib if ":" in name.rpartition("}")[2]]:
            del node.attrib[name]
        is_incomplete = is_relationships and not _REQUIRED_RELATIONSHIP_ATTRIBUTES <= {*node.attrib}
        if node.getparent() is not None and (is_incomplete or ":" in node.tag.rpartition("}")[2]):
            node.getparent().remove(node)


def _is_well_formed(data):
    from lxml import etree
    try:
        etree.fromstring(data, etree.XMLParser(resolve_entities=False))
    except etree.XMLSyntaxError:
        return False
    return True


# Variants ---------------------------------------------------------------------------------------------------

def normalize_package(source: Path, folder: Path) -> Path:
    """Return ``source``, or a rewritten copy in ``folder`` when it is a variant or Strict file."""
    extension = source.suffix.lower()
    plain_extension = VARIANTS.get(extension, extension)
    with ZipFile(source) as archive:
        try:
            is_strict = "_rels/.rels" in archive.namelist() \
                and _STRICT_NAMESPACE_PATTERN.search(archive.read("_rels/.rels"))
        except Exception as exc:
            raise UnsupportedSource(DAMAGED_MESSAGE) from exc
        if plain_extension == extension and not is_strict:
            return source
        rewritten_copy = folder / ("document" + plain_extension)
        with ZipFile(rewritten_copy, "w", ZIP_DEFLATED) as output:
            for entry in archive.infolist():
                try:
                    data = archive.read(entry)
                except Exception as exc:
                    raise UnsupportedSource(DAMAGED_MESSAGE) from exc
                if entry.filename == "[Content_Types].xml":
                    data = _VARIANT_CONTENT_TYPE_PATTERN.sub(_MAIN_CONTENT_TYPE[plain_extension], data)
                if is_strict and entry.filename.endswith((".xml", ".rels")):
                    data = _STRICT_NAMESPACE_PATTERN.sub(_TRANSITIONAL_NAMESPACE, data)
                output.writestr(entry.filename, data)
    return rewritten_copy
