"""The same PDF page objects as pdfplumber, several times faster and with less to load.

pdfminer reads a content stream one token per method call and pdfplumber copies every
character attribute by attribute. Here one regular expression reads the stream and a
character becomes its pdfplumber dictionary directly. The results are the same; see
tests/test_fast_pdf_objects.py.

The module also replaces some functions of pdfminer when it is imported: for symbol fonts, hidden layers, damaged
streams and references that lead back to themselves. PdfConverter reads every page with read_page_objects().
"""
from contextlib import suppress
from io import BytesIO
import os
from pathlib import Path
import re
import sys
import tarfile
import tempfile
from types import ModuleType
import zlib

# pdfminer imports a large cipher library for encrypted files. PDFium decrypts those here,
# see open_readable_pdf(), so an empty stand-in saves memory, start-up time and 5 MB of download.
for _module_name in ("cryptography", "cryptography.hazmat", "cryptography.hazmat.backends",
                     "cryptography.hazmat.primitives", "cryptography.hazmat.primitives.ciphers"):
    sys.modules.setdefault(_module_name, ModuleType(_module_name)).__dict__.setdefault("default_backend", None)
_ciphers = sys.modules["cryptography.hazmat.primitives.ciphers"].__dict__
_ciphers.update({key: _ciphers.get(key) for key in ("Cipher", "algorithms", "modes")})

from pdfminer import pdftypes
from pdfminer.cmapdb import CMapDB
from pdfminer.layout import LTContainer
from pdfminer.encodingdb import EncodingDB
from pdfminer.pdffont import PDFSimpleFont, PDFType1Font, PDFUnicodeNotDefined
from pdfminer.pdfinterp import LITERALS_ASCII85_DECODE, PDFPageInterpreter
from pdfminer.pdftypes import PDFStream, dict_value, list_value, resolve1, stream_value
from pdfminer.utils import decode_text, mult_matrix
from pdfminer.pdfdocument import PDFDocument
from pdfminer.pdfpage import PDFPage
from pdfminer.pdfparser import PDFParser
from pdfminer.psparser import KWD, LIT, PSBaseParser, PSKeyword, literal_name
import pdfplumber
from pdfplumber.page import PDFPageAggregatorWithMarkedContent, fix_fontname_bytes
from pdfplumber.utils import resolve_and_decode
from pdfplumber.utils.exceptions import PdfminerException
from pypdfium2 import raw as pdfium

from ..embedded_media.picture_formats import MAX_UNZIPPED_BYTES

# The release packs pdfminer's character maps into one file a tenth of their size.
PACKED_CMAPS_PATH = Path(getattr(sys, "_MEIPASS", "")) / "assets" / "cmaps.tar.xz"

# One token of a content stream or a font; the number of its group tells its kind.
_TOKEN_PATTERN = re.compile(rb"""[\s\x00]*+(?:
    ((?:[-+]\d*+|\d++)(?!\.))            # 1 integer
  | ([-+]?\d*+\.\d*+)                    # 2 real number
  | ([A-Za-z][^#/%\[\]()<>{}\s]*+)       # 3 operator
  | \(([^()\\]*+)\)                      # 4 plain string
  | (\[) | (\])                          # 5, 6 array
  | /([^/%\[\]()<>{}\s]*+)               # 7 name
  | <(?!<)([\s0-9a-fA-F]*+)              # 8 hexadecimal string
  | (<<) | (>>)                          # 9, 10 dictionary
  | (\()                                 # 11 string with escapes or brackets
  | (%[^\r\n]*+)                         # 12 comment
  | (>)                                  # 13 end of a hexadecimal string
  | ([^\s\x00])                          # 14 anything else is an operator of one character
)""", re.VERBOSE)
# The marks that end a string or change its depth, and the escapes in names and strings.
_STRING_DELIMITER_PATTERN = re.compile(rb"[()\\]")
_NAME_ESCAPE_PATTERN = re.compile(rb"#([0-9a-fA-F]{1,2})?")
_STRING_ESCAPE_PATTERN = re.compile(rb"\\(?:([0-7]{1,3})|\r\n|([\s\S]))")
_BYTE_BY_ESCAPE_LETTER = {
    b"b": b"\b", b"t": b"\t", b"n": b"\n", b"f": b"\f", b"r": b"\r", b"(": b"(", b")": b")", b"\\": b"\\"}
_LAST_NEWLINE_PATTERN = re.compile(rb"(\r\n|[\r\n])$")
_HEX_PAIR_PATTERN = re.compile(rb"[0-9a-fA-F]{2}|.")
_BEGIN_IMAGE, _IMAGE_DATA, _END_IMAGE = KWD(b"BI"), KWD(b"ID"), KWD(b"EI")


def _decode_string_escape(match):
    if match[1]:
        return bytes((int(match[1], 8),))
    return _BYTE_BY_ESCAPE_LETTER.get(match[2], b"") if match[2] else b""


def _decode_hex_string(digits):
    digits = b"".join(digits.split())
    if len(digits) % 2 == 0:
        return bytes.fromhex(digits.decode("ascii"))
    return _HEX_PAIR_PATTERN.sub(lambda pair: bytes((int(pair[0], 16),)), digits)


def _decode_name(raw):
    """The pdfminer literal of a name such as b"F1" or b"A#20B"."""
    if b"#" in raw:
        raw = _NAME_ESCAPE_PATTERN.sub(lambda code: bytes((int(code[1], 16),)) if code[1] else b"", raw)
    try:
        return LIT(raw.decode("utf-8"))
    except UnicodeDecodeError:
        return LIT(raw)


def _build_dictionary(items):
    """The dictionary of a list of keys and values that take turns."""
    pairs = zip(items[::2], items[1::2])
    return {literal_name(key): value for key, value in pairs if value is not None}


def read_content_objects(streams):
    """Operands and operators of the content streams, in the order pdfminer returns them.

    The loop runs once for every token of a page, often millions of times: it calls as few functions as it can.
    """
    streams = iter(streams)
    # Names and operators repeat all over a page: each is built once.
    literal_by_name, value_by_word = {}, {b"true": True, b"false": False}
    # The open "array", "dictionary", "procedure" or "image" and its items so far; those around it, as (kind, items).
    container_kind, items, outer_containers = None, [], []
    data, position = b"", 0

    def read_more(all_streams):
        """Append the next stream, or all of them, to what is left; False at the end."""
        nonlocal data, position
        parts = [data[position:]]
        for stream in streams:
            parts += [stream.get_data(), b"\n"]
            if not all_streams:
                break
        data, position = b"".join(parts), 0
        return len(parts) > 1

    while read_more(False):
        next_match = _TOKEN_PATTERN.scanner(data).match
        while match := next_match():
            token_kind = match.lastindex  # the numbers of the groups in _TOKEN_PATTERN
            if token_kind <= 2:  # integer, real number
                try:
                    value = int(match[1]) if token_kind == 1 else float(match[2])
                except ValueError:  # a sign or a dot on its own
                    continue
            elif token_kind == 3:  # operator
                word = match[3]
                value = value_by_word.get(word)
                if value is None:
                    value = value_by_word[word] = KWD(word)
                if value is _BEGIN_IMAGE:
                    outer_containers.append((container_kind, items))
                    container_kind, items = "image", []
                    continue
                if value is _IMAGE_DATA:
                    if container_kind != "image":
                        continue
                    image_items = items
                    container_kind, items = outer_containers.pop()
                    if len(image_items) % 2:
                        continue
                    attributes = {literal_name(key): resolve1(item)
                                  for key, item in zip(image_items[::2], image_items[1::2])}
                    filters = attributes.get("F")
                    first_filter = filters[0] if isinstance(filters, list) and filters else filters
                    is_ascii85 = first_filter in LITERALS_ASCII85_DECODE
                    position = match.start(3) + 3  # behind "ID" and one white character
                    end_pattern = re.compile(rb"~>\s" if is_ascii85 else rb"EI\s")
                    end = end_pattern.search(data, position)
                    if end is None and (not read_more(True) or (end := end_pattern.search(data)) is None):
                        return
                    image_data = data[position:end.start()]
                    image_data = image_data[:-4] + _LAST_NEWLINE_PATTERN.sub(b"", image_data[-4:])
                    # An image inside an array or a dictionary ends that too, as in pdfminer.
                    container_kind, items, outer_containers = None, [], []
                    yield PDFStream(attributes, image_data + b"~>" if is_ascii85 else image_data)
                    if not is_ascii85:
                        yield _END_IMAGE
                    next_match = _TOKEN_PATTERN.scanner(data, end.end()).match
                    continue
            elif token_kind == 4:  # plain string
                value = match[4]
            elif token_kind == 5:  # start of an array
                outer_containers.append((container_kind, items))
                container_kind, items = "array", []
                continue
            elif token_kind == 6:  # end of an array
                if container_kind != "array":
                    continue
                value = items
                container_kind, items = outer_containers.pop()
            elif token_kind == 7:  # name
                name = match[7]
                value = literal_by_name.get(name)
                if value is None:
                    value = literal_by_name[name] = _decode_name(name)
            elif token_kind == 8:  # hexadecimal string
                value = _decode_hex_string(match[8])
            elif token_kind == 9:  # start of a dictionary
                outer_containers.append((container_kind, items))
                container_kind, items = "dictionary", []
                continue
            elif token_kind == 10:  # end of a dictionary
                if container_kind != "dictionary":
                    continue
                value = _build_dictionary(items)
                container_kind, items = outer_containers.pop()
            elif token_kind == 11:  # string with escapes or brackets: search the bracket that closes it
                position, has_read_all = match.start(11), False
                while True:
                    depth, offset = 0, position
                    while delimiter := _STRING_DELIMITER_PATTERN.search(data, offset):
                        offset = delimiter.end()
                        if delimiter[0] == b"\\":
                            offset += 1
                        else:
                            depth += 1 if delimiter[0] == b"(" else -1
                            if not depth:
                                break
                    if delimiter is not None or has_read_all:
                        break
                    read_more(True)
                    has_read_all = True
                if delimiter is None:  # never closed: the rest of the page is inside it
                    return
                value = _STRING_ESCAPE_PATTERN.sub(_decode_string_escape, data[position + 1:offset - 1])
                next_match = _TOKEN_PATTERN.scanner(data, offset).match
            elif token_kind >= 12:
                if token_kind != 14:  # comment, end of a hexadecimal string
                    continue
                if match[14] == b"{":
                    outer_containers.append((container_kind, items))
                    container_kind, items = "procedure", []
                    continue
                if match[14] == b"}":
                    if container_kind != "procedure":
                        continue
                    value = items
                    container_kind, items = outer_containers.pop()
                else:
                    value = KWD(match[14])
            if outer_containers:
                items.append(value)
            else:
                yield value
        position = len(data)


_original_next_token, _ORIGINAL_PARSE_MAIN = PSBaseParser.nexttoken, PSBaseParser._parse_main


def _read_whole_token(self):
    """PSBaseParser.nexttoken for fonts, CMaps and object streams: one match for a whole token.

    Returns (offset, value) like the original, which still reads the tokens that need care.
    """
    if not self._tokens and not self.eof and self._parse1.__func__ is _ORIGINAL_PARSE_MAIN:
        while match := _TOKEN_PATTERN.match(self.buf, self.charpos):
            token_kind, end = match.lastindex, match.end()
            if end == len(self.buf) or token_kind == 11:  # perhaps cut off, or a string that needs care
                break
            self.charpos = end
            if token_kind == 1 or token_kind == 2:  # integer, real number
                try:
                    value = int(match[1]) if token_kind == 1 else float(match[2])
                except ValueError:
                    continue
            elif token_kind == 4:  # plain string
                value = match[4]
            elif token_kind == 7:  # name
                value = _decode_name(match[7])
            elif token_kind == 8:  # hexadecimal string
                value = _decode_hex_string(match[8])
            elif token_kind == 12 or token_kind == 13:  # comment, end of a hexadecimal string
                continue
            else:
                word = match[token_kind]
                value = True if word == b"true" else False if word == b"false" else KWD(word)
            start = match.start(token_kind)
            # Strings and names start at the bracket or slash in front of them.
            return self.bufpos + (start - 1 if token_kind in (4, 7, 8) else start), value
    return _original_next_token(self)


PSBaseParser.nexttoken = _read_whole_token


_original_load_data = CMapDB._load_data.__func__


def _load_packed_cmap(cls, name):
    """CMapDB._load_data, which finds a character map after it is unpacked to the folder for temporary files."""
    if re.search(r"[\\/:]", name):  # looking for "\\\\server\\share\\x" already signs in to that server
        raise CMapDB.CMapNotFound(name)
    if PACKED_CMAPS_PATH.is_file():
        os.environ["CMAP_PATH"] = folder = tempfile.gettempdir()
        with tarfile.open(PACKED_CMAPS_PATH) as archive:
            for member in archive:
                if member.name == f"{name}.json.gz":
                    archive.extract(member, folder, filter="data")
                    break
    return _original_load_data(cls, name)


CMapDB._load_data = classmethod(_load_packed_cmap)


def open_readable_pdf(source, document):
    """What pdfminer shall read: the file itself, or a copy that PDFium has decrypted and repaired.

    ``document`` is the file open in PDFium, or None. Bytes in front of the file, or wrong offsets of its objects, can
    cost pdfminer every page.
    """
    if document is None:
        return source
    is_encrypted = pdfium.FPDF_GetSecurityHandlerRevision(document) >= 0
    if not is_encrypted and _count_readable_pages(source) >= len(document):
        return source
    copy = BytesIO()
    document.save(copy, flags=pdfium.FPDF_REMOVE_SECURITY)
    return copy


def _count_readable_pages(source):
    """How many pages pdfminer finds; 0 for a file it cannot read."""
    with suppress(Exception), source.open("rb") as file:  # it has no common error for damaged files
        return sum(1 for _ in PDFPage.create_pages(PDFDocument(PDFParser(file))))
    return 0


# Bits of the flags /F of an annotation: Hidden, NoView.
_UNSEEN_ANNOTATION_FLAGS = 0x02 | 0x20
_PUSH_BUTTON_FLAG = 0x10000  # of the flags /Ff of a form field


def _name_text(value):
    """The text of a PDF name; "" for anything else."""
    return getattr(resolve1(value), "name", "")


def _find_visible_appearance(annotation):
    """The stream that draws a form field, stamp or typed note; None for what no reader shows, or shows elsewhere."""
    if _name_text(annotation.get("Subtype")) not in ("Widget", "Stamp", "FreeText", "Watermark"):
        return None
    if int(resolve1(annotation.get("F")) or 0) & _UNSEEN_ANNOTATION_FLAGS:
        return None
    field = annotation if "FT" in annotation else resolve1(annotation.get("Parent")) or {}
    is_button = _name_text(field.get("FT")) == "Btn"
    if is_button and not int(resolve1(field.get("Ff")) or 0) & _PUSH_BUTTON_FLAG:
        return None  # a check mark: it stays in the list of fields
    appearance = resolve1((resolve1(annotation.get("AP")) or {}).get("N"))
    if isinstance(appearance, dict):  # one stream for every state of the field
        appearance = resolve1(appearance.get(_name_text(annotation.get("AS"))))
    return appearance if isinstance(appearance, PDFStream) else None


class _Interpreter(PDFPageInterpreter):
    """Runs the operators of a page; the do_* methods are named after them and called by execute()."""

    def process_page(self, page):
        self.page_to_annotate = page  # until its contents are drawn
        super().process_page(page)

    def render_contents(self, resources, streams, ctm=(1, 0, 0, 1, 0, 0)):
        super().render_contents(resources, streams, ctm=ctm)
        page, self.page_to_annotate = getattr(self, "page_to_annotate", None), None
        if page is not None:
            self._draw_annotations(page, ctm)

    def _draw_annotations(self, page, ctm):
        """Read what form fields, stamps and typed notes show; it is not in the contents of the page."""
        for annotation in resolve1(page.annots) or []:
            try:
                annotation = resolve1(annotation)
                appearance = _find_visible_appearance(annotation)
                if appearance is not None:
                    self._draw_appearance(appearance, annotation, ctm)
            except (KeyError, TypeError, ValueError, ZeroDivisionError, AttributeError):  # damaged
                continue

    def _draw_appearance(self, appearance, annotation, ctm):
        """Draw the appearance of an annotation, scaled to fill its rectangle (PDF specification, 12.5.5)."""
        x0, y0, x1, y1 = [resolve1(value) for value in list_value(appearance["BBox"])]
        # The names of the specification: x' = ax + cy + e, y' = bx + dy + f.
        a, b, c, d, e, f = matrix = tuple(
            resolve1(value) for value in list_value(appearance.get("Matrix", [1, 0, 0, 1, 0, 0])))
        corners_x = [a * x + c * y + e for x in (x0, x1) for y in (y0, y1)]
        corners_y = [b * x + d * y + f for x in (x0, x1) for y in (y0, y1)]
        left, bottom, right, top = [resolve1(value) for value in list_value(annotation["Rect"])]
        left, right, bottom, top = min(left, right), max(left, right), min(bottom, top), max(bottom, top)
        x_scale = (right - left) / (max(corners_x) - min(corners_x))
        y_scale = (top - bottom) / (max(corners_y) - min(corners_y))
        fit_matrix = (x_scale, 0, 0, y_scale, left - min(corners_x) * x_scale, bottom - min(corners_y) * y_scale)
        self.device.begin_figure("appearance", (x0, y0, x1, y1), matrix)
        self.subinterp().render_contents(
            dict_value(appearance.get("Resources", {})), [appearance],
            ctm=mult_matrix(mult_matrix(matrix, fit_matrix), ctm))
        self.device.end_figure("appearance")

    def execute(self, streams):
        """Run the operators of the streams; the loop sees every token of a page."""
        self.stream_ids.clear()
        contents = [stream for stream in map(stream_value, streams)
                    if stream.objid is not None and stream.objid not in self.parent_stream_ids]
        self.stream_ids.update(stream.objid for stream in contents)
        method_by_operator = {}  # {operator: (method or None, number of its operands)}
        for token in read_content_objects(contents):
            if token.__class__ is not PSKeyword:
                self.argstack.append(token)
                continue
            if token not in method_by_operator:
                name = token.name.decode("utf-8", "ignore").replace("*", "_a").replace('"', "_w").replace("'", "_q")
                method = getattr(self, "do_" + name, None)
                method_by_operator[token] = method, method and method.__code__.co_argcount - 1
            method, operand_count = method_by_operator[token]
            if method is None:
                continue
            if operand_count:
                operands = self.argstack[-operand_count:]
                del self.argstack[-operand_count:]
                if len(operands) == operand_count:
                    method(*operands)
            else:
                method()

    def do_BDC(self, tag, props):
        self.device.resources = self.resources
        super().do_BDC(tag, props)

    def do_Do(self, xobjid):
        attributes = getattr(resolve1(self.xobjmap.get(getattr(xobjid, "name", None))), "attrs", {})
        device = self.device
        marks_before, mcids_before, was_in_form = device.hidden_marks[:], device.open_mcids[:], device.is_in_form
        device.hidden_marks.append(_is_layer_hidden(device.page.pdf.doc, attributes.get("OC")))
        device.open_mcids.append(device.cur_mcid)
        device.is_in_form = True
        super().do_Do(xobjid)
        # The drawing may leave marks open, or close one too many.
        device.hidden_marks[:], device.open_mcids[:], device.is_in_form = marks_before, mcids_before, was_in_form
        device.cur_mcid = mcids_before[-1] if mcids_before else None

    def do_TJ(self, seq):
        if self.textstate.font is not None:  # the device reads the colors at once: no copy of the state
            self.device.render_string(self.textstate, seq, self.graphicstate.ncs, self.graphicstate)


def _hidden_layer_ids(document):
    """The object numbers of the layers that are off when the PDF opens; kept in the document."""
    if not hasattr(document, "hidden_layer_ids"):
        document.hidden_layer_ids = set()
        with suppress(AttributeError, KeyError, TypeError):
            properties = resolve1(document.catalog["OCProperties"])
            settings = resolve1(properties["D"])
            document.hidden_layer_ids = {layer.objid for layer in resolve1(settings.get("OFF")) or ()}
            if _name_text(settings.get("BaseState")) == "OFF":  # all but the layers in /ON
                visible_ids = {layer.objid for layer in resolve1(settings.get("ON")) or ()}
                document.hidden_layer_ids |= {layer.objid for layer in resolve1(properties["OCGs"])} - visible_ids
    return document.hidden_layer_ids


def _is_layer_hidden(document, layer):
    """True for a layer that is off, or a membership (OCMD) of nothing but such layers."""
    hidden_ids = _hidden_layer_ids(document)
    with suppress(AttributeError, KeyError, TypeError):
        if getattr(layer, "objid", None) in hidden_ids:
            return True
        membership = resolve1(layer)
        members = membership.get("OCGs")
        members = resolve1(members) if isinstance(resolve1(members), list) else [members]
        are_hidden = [member.objid in hidden_ids for member in members]
        # The policy /P says when the content is visible; "AnyOn" when it is missing.
        is_hidden_by_policy = {
            "AllOn": any(are_hidden), "AnyOff": not any(are_hidden), "AllOff": not all(are_hidden)}
        return bool(are_hidden) and is_hidden_by_policy.get(_name_text(membership.get("P")), all(are_hidden))
    return False


_original_resolve = pdftypes.PDFObjRef.resolve


def _resolve_without_loops(self, default=None):
    """What a reference stands for; ``default`` when it leads back to itself, which pdfminer would follow for ever."""
    value, seen_ids = _original_resolve(self, default), {self.objid}
    while value.__class__ is pdftypes.PDFObjRef:
        if value.objid in seen_ids:
            return default
        seen_ids.add(value.objid)
        value = _original_resolve(value, default)
    return value


pdftypes.PDFObjRef.resolve = _resolve_without_loops


# [Compressed streams of which the end could not be read, since the program started]; a list, so that other modules
# see it change.
damaged_stream_count = [0]


def _decompress_damaged(data):
    """What can be unpacked of a damaged stream; raises zlib.error when that is not nearly all.

    It stands in for a function of pdfminer that says nothing about the loss and takes hours for a few megabytes.
    """
    if not data.strip():
        return b""  # a page without content
    decompressor, content, offset = zlib.decompressobj(), bytearray(), 0
    try:
        for offset in range(len(data)):
            content += decompressor.decompress(data[offset:offset + 1])
            if len(content) > MAX_UNZIPPED_BYTES:
                break
        without_header = zlib.decompressobj(-15)
        without_header.decompress(data[2:], MAX_UNZIPPED_BYTES)
        # Cut off; nothing is lost when only the checksum is missing, or the end mark after a flush.
        is_complete = without_header.eof or data.rstrip(b"\r\n").endswith(b"\0\0\xff\xff")
        damaged_stream_count[0] += not is_complete
    except zlib.error:
        damaged_stream_count[0] += 1
        if offset < len(data) - 3:
            raise
    return bytes(content)


class _LimitedZlib:
    """What pdfminer calls zlib: a page of 1 MB can unpack to 1 GB, more than the computer has."""
    error = zlib.error

    @staticmethod
    def decompress(data):
        decompressor = zlib.decompressobj()
        content = decompressor.decompress(data, MAX_UNZIPPED_BYTES)
        if not decompressor.eof:
            raise zlib.error("cut off, or too large")
        return content


pdftypes.zlib = _LimitedZlib


pdftypes.decompress_corrupted = _decompress_damaged


# Groups: Symbol; Wingdings or Webdings; the number of Wingdings 2 or 3. None of them: Zapf Dingbats.
_SYMBOL_FONT_PATTERN = re.compile(
    r"(?:[A-Z]{6}\+)?(?:(symbol)(?=mt|ps|[-, ]|$)|(wingdings|webdings) ?-?([23])?|(?:itc)?zapfdingbats|monotypesorts)",
    re.I)
# {code in Zapf Dingbats: character}; most follow each other in Unicode as in the font.
_DINGBAT_BY_CODE = {code: chr(code + (0x26E0 if code < 0x7F else 0x26C0))
                    for code in (*range(0x21, 0x7F), *range(0xA1, 0xF0), *range(0xF1, 0xFF))}
_DINGBAT_BY_CODE.update({0x80 + number: chr(0x2768 + number) for number in range(14)})
_DINGBAT_BY_CODE.update(zip(
    b"%*+Hlnstuw\xa8\xa9\xaa\xab\xd5\xd6\xd7",
    "\u260e\u261b\u261e\u2605\u25cf\u25a0\u25b2\u25bc\u25c6\u25d7\u2663\u2666\u2665\u2660\u2192\u2194\u2195"))
_DINGBAT_BY_CODE.update({0xAC + number: chr(0x2460 + number) for number in range(10)})
# The names of these signs, in the order of their codes; other fonts use names such as "a65" for letters.
_DINGBAT_BY_NAME = {"a" + name: _DINGBAT_BY_CODE[code] for code, name in enumerate((
    "1 2 202 3 4 5 119 118 117 11 12 13 14 15 16 105 17 18 19 20 21 22 23 24 25 26 27 28 6 7 8 9 10 29 30 31 32 "
    "33 34 35 36 37 38 39 40 41 42 43 44 45 46 47 48 49 50 51 52 53 54 55 56 57 58 59 60 61 62 63 64 65 66 67 68 "
    "69 70 71 72 73 74 203 75 204 76 77 78 79 81 82 83 84 97 98 99 100").split(), 0x21)}
_DINGBAT_BY_NAME.update({f"a{number}": _DINGBAT_BY_CODE[number + 52] for number in range(120, 161)})
# For str.translate: signs that few fonts hold, and those like them that every computer can show.
_COMMON_LOOKALIKES = str.maketrans(
    "\U0001f5f6\U0001f5f4\U0001f5d9\U0001f5f8\U0001f5f7\U0001f5f5\U0001f5f9\U0001f78e"
    "\U0001f78f\U0001f868\U0001f869\U0001f86a\U0001f86b\U0001f87a\u2b9a\u25fc\u26ab\U0001f53e",
    "\u2717\u2717\u2717\u2713\u2612\u2612\u2611\u2610\u2610\u2190\u2191\u2192\u2193\u2794\u27a2\u25a0\u25cf\u274d")
# The glyphs of the font file of Wingdings in the order of their codes: from each of these codes on, the number of the
# glyph is the code plus the shift.
_WINGDINGS_SHIFT_BY_START = dict(zip(
    (0x20, 0x55, 0x6C, 0x6D, 0x6E, 0x6F, 0x71, 0x72, 0x73, 0x75, 0x76, 0x77, 0x78, 0x7B, 0x7D, 0x80, 0x96, 0x9E, 0xA0,
     0xA1, 0xA7, 0xA8, 0xA9, 0xB4, 0xFB, 0xFF),
    (-29, -25, 14, 20, 22, 23, 24, 22, 25, 22, 35, 19, -25, -38, -42, -30, -63, -38, -30, -38, -36, -35, -27, -26, -195,
     -30)))
# {number of the glyph: code}: a two-byte font counts the glyphs, and few tell their signs.
_WINGDINGS_CODE_BY_GLYPH = {
    code + _WINGDINGS_SHIFT_BY_START[max(start for start in _WINGDINGS_SHIFT_BY_START if start <= code)]: code
    for code in range(0x20, 0x100) if code != 0x7F}
# Math fonts of journals that number their signs as TeX does: a minus without a name would be lost.
_TEX_SYMBOL_FONT_PATTERN = re.compile(r"\+Adv(?:P4C4E74|MacMthSyN)$")
_TEX_SYMBOL_BY_NAME = dict(zip(
    ("C0", "C1", "C2", "C3", "C6", "C14", "C20", "C21", "C24"), "\u2212\u00b7\u00d7*\u00b1\u00b0\u2264\u2265~"))
# Their first sign is the minus, and the table of characters that many journals add begins at the second.
_TEX_MINUS_FONT_PATTERN = re.compile(r"(?:^|\+)(?:TeX_CM_Maths_Symbols|CMSY\d+)$")
_original_simple_font_init = PDFSimpleFont.__init__


def _init_simple_font(self, descriptor, widths, spec):
    """PDFSimpleFont.__init__, which also knows the names that symbol fonts give their signs."""
    _original_simple_font_init(self, descriptor, widths, spec)
    font_name = str(getattr(self, "basefont", ""))
    symbol_font, encoding = _SYMBOL_FONT_PATTERN.match(font_name), resolve1(spec.get("Encoding"))
    is_dingbats = symbol_font and not symbol_font[1] and not symbol_font[2]
    if is_dingbats:
        symbol_by_name = _DINGBAT_BY_NAME
    else:
        symbol_by_name = _TEX_SYMBOL_BY_NAME if _TEX_SYMBOL_FONT_PATTERN.search(font_name) else {}
    if symbol_by_name and isinstance(encoding, dict):
        # /Differences: a code, then the names from that code on, and again.
        code, differences = 0, resolve1(encoding.get("Differences"))
        for item in differences if isinstance(differences, list) else ():
            if isinstance(item, int):
                code = item
                continue
            name = getattr(item, "name", "")
            if is_dingbats or name in symbol_by_name:
                self.cid2unicode[code] = symbol_by_name.get(name, self.cid2unicode.get(code, ""))
            code += 1


PDFSimpleFont.__init__ = _init_simple_font
_original_type1_font_init = PDFType1Font.__init__


def _init_type1_font(self, rsrcmgr, spec):
    """PDFType1Font.__init__, which finds no letters in a font file that only says that it has the usual ones."""
    _original_type1_font_init(self, rsrcmgr, spec)
    if not self.cid2unicode and b"/Encoding StandardEncoding" in self.fontfile.get_data():
        self.cid2unicode = EncodingDB.get_encoding("StandardEncoding")


PDFType1Font.__init__ = _init_type1_font


def _symbol_text(font, cid, text):
    """What a font of symbols draws for a character, else ``text``, which pdfminer gives for it.

    The letters of such a font are only places in it: "m" in Symbol is the Greek one in "\u03bcg".
    """
    font_name = str(getattr(font, "basefont", font.fontname))
    if text == "(cid:0)" and isinstance(font, PDFSimpleFont) and _TEX_MINUS_FONT_PATTERN.search(font_name):
        return "\u2212"
    symbol_font = _SYMBOL_FONT_PATTERN.match(font_name)
    if symbol_font is None or not text.strip():
        return text
    is_symbol, family, version = symbol_font.groups()
    code = _symbol_code(font, cid, text, symbol_font)
    if not is_symbol and not family:
        return _DINGBAT_BY_CODE.get(code, text)
    from mammoth.docx.dingbats import dingbats  # here: few files need it
    key = "Symbol" if is_symbol else family.title() + (" " + version if version else ""), code
    return chr(dingbats[key]).translate(_COMMON_LOOKALIKES) if key in dingbats else text


def _symbol_code(font, cid, text, symbol_font):
    """The code of a character in the encoding of its symbol font; None when its text is known to be right."""
    is_symbol, family, version = symbol_font.groups()
    is_unmapped = text.startswith("(cid:")
    if isinstance(font, PDFSimpleFont):
        # Without an encoding of its own the font gets the letters of a standard one, which are wrong for symbols.
        if is_unmapped or cid not in getattr(font.unicode_map, "cid2unichr", ()) and any(
                font.cid2unicode is letters for letters in EncodingDB.encodings.values()):
            return cid
    elif (family or "").lower() == "wingdings" and not version and (
            is_unmapped or cid > 0x7F and text == chr(cid)):  # a table that only repeats the number of the glyph
        return _WINGDINGS_CODE_BY_GLYPH.get(cid)
    if len(text) != 1:
        return None
    is_private_code = "\uf020" <= text <= "\uf0ff"
    is_ascii_letter = text < "\x80" and text.isalpha()
    is_latin1 = not is_symbol and (text < "\x80" or "\xa0" <= text <= "\xff")
    return ord(text) & 0xFF if is_private_code or is_ascii_letter or is_latin1 else None


class _Device(PDFPageAggregatorWithMarkedContent):
    """Collects what the operators of a page draw; its characters are the dictionaries of pdfplumber from the start."""

    def __init__(self, page):
        super().__init__(page.pdf.rsrcmgr, pageno=page.page_number, laparams=page.pdf.laparams)
        self.page = page
        self.glyphs_by_font = {}  # {font: {character id: (text, width)}}
        self.color_space_names = {}
        self.path_count = 0
        self.hidden_marks = []  # one entry for every open mark: True when it belongs to a layer that is off
        self.open_mcids = []  # one entry for every open mark: the number of it or of the one around it
        self.is_in_form = False  # a form numbers its marks for itself, its text belongs to the mark around the form
        page.invisible_chars = []  # (character, whether a layer that is off hides it)
        self.resources = None  # of the page, or of the form that is drawn
        # Open marks that tell their text: (number of open marks, text, objects drawn so far, their list).
        self.actual_texts = []

    def begin_tag(self, tag, props=None):
        name = getattr(props, "name", None)
        is_hidden = False
        properties = {}
        with suppress(AttributeError, KeyError, TypeError):
            properties = props if name is None else resolve1(resolve1(resolve1(self.resources)["Properties"])[name])
            if "ActualText" in properties:
                drawn = self.cur_item._objs
                text = resolve1(properties["ActualText"])
                self.actual_texts.append((len(self.hidden_marks), text, len(drawn), drawn))
        if name is not None and getattr(tag, "name", "") == "OC":
            with suppress(AttributeError, KeyError, TypeError):
                is_hidden = _is_layer_hidden(
                    self.page.pdf.doc, resolve1(resolve1(self.resources)["Properties"])[name])
        self.hidden_marks.append(is_hidden)
        outer_mcid = self.cur_mcid
        super().begin_tag(tag, props)
        mcid = properties.get("MCID") if isinstance(properties, dict) and not self.is_in_form else None
        self.cur_mcid = outer_mcid if mcid is None else mcid
        self.open_mcids.append(self.cur_mcid)

    def end_tag(self):
        if self.hidden_marks:
            self.hidden_marks.pop()
        while self.actual_texts and self.actual_texts[-1][0] >= len(self.hidden_marks):
            _mark_count, text, start, drawn = self.actual_texts.pop()
            self._apply_actual_text(text, start, drawn)
        super().end_tag()
        if self.open_mcids:
            self.open_mcids.pop()
        self.cur_mcid = self.open_mcids[-1] if self.open_mcids else None

    def _apply_actual_text(self, text, start, drawn):
        """Put the text that a mark tells in the place of the characters drawn inside it, ``drawn[start:]``.

        Only where the font does not name its letters: elsewhere the letters themselves are as good.
        """
        chars = [item for item in drawn[start:] if item.__class__ is dict]
        # A few letters for a glyph are normal; a whole book for one is an attack on the memory.
        text = decode_text(text) if isinstance(text, bytes) and len(text) <= 200 * len(chars) else ""
        if not text.strip():
            return
        has_unnamed_char = any(
            char["text"].startswith("(cid:") or "\ue000" <= char["text"] <= "\uf8ff" for char in chars)
        if has_unnamed_char and all(abs(char["bottom"] - chars[0]["bottom"]) < 0.1 * char["size"] for char in chars):
            chars[0].update(text=text, x0=min(char["x0"] for char in chars), x1=max(char["x1"] for char in chars))
            drawn[start:] = [item for item in drawn[start:] if item.__class__ is not dict] + chars[:1]

    def render_string(self, textstate, seq, ncs, graphicstate):
        drawn = self.cur_item._objs
        start = len(drawn)
        super().render_string(textstate, seq, ncs, graphicstate)
        if textstate.font.is_vertical():
            drawn[start:] = [self._turn_downwards(item) for item in drawn[start:]]
        is_in_hidden_layer = True in self.hidden_marks
        if textstate.render == 3 or is_in_hidden_layer:  # 3: drawn neither filled nor stroked
            self.page.invisible_chars += (
                (char, is_in_hidden_layer) for char in drawn[start:] if char["text"].isalnum())

    def _turn_downwards(self, item):
        """A letter of vertical writing, described like a letter of a line that is turned to read downwards."""
        char = self.page.process_object(item)
        a, b, c, d, e, f = char["matrix"]
        is_upright = b * c < 0 and abs(a) < 0.01 * abs(b)
        return {**char, "matrix": (-c, -d, a, b, e, f), "upright": is_upright,
                "size": char["height"] if is_upright else char["width"]}

    def paint_path(self, gstate, stroke, fill, evenodd, path):
        self.path_count += 1
        if self.path_count <= 20_000:  # more than that is a drawing, not the rules of a table
            super().paint_path(gstate, stroke, fill, evenodd, path)

    def tag_cur_item(self):
        if self.cur_item._objs and self.cur_item._objs[-1].__class__ is dict:
            self.cur_item._objs[-1].update(mcid=self.cur_mcid, tag=self.cur_tag)
        else:
            super().tag_cur_item()

    def render_string_vertical(self, seq, matrix, pos, font, fontsize, scaling, charspace, wordspace, rise,
                               dxscale, ncs, graphicstate):
        return super().render_string_vertical(seq, matrix, pos, font, fontsize, scaling, charspace, wordspace,
                                              rise, dxscale, ncs, graphicstate.copy())

    def _find_glyph(self, font, cid):
        """(text, width) of a character id in a font."""
        try:
            text = font.to_unichr(cid)
        except PDFUnicodeNotDefined:
            text = self.handle_undefined_char(font, cid)
        return _symbol_text(font, cid, text), font.char_width(cid)

    def render_string_horizontal(self, seq, matrix, pos, font, fontsize, scaling, charspace, wordspace, rise,
                                 dxscale, ncs, graphicstate):
        """LTChar and Page.process_object in one step, with the same arithmetic.

        The inner loop runs for every character of the PDF: it calls nothing it can do without.
        """
        page = self.page
        x, y = pos
        a, b, c, d, e, f = matrix  # the names of the PDF specification: x' = ax + cy + e, y' = bx + dy + f
        glyph_by_cid = self.glyphs_by_font.setdefault(font, {})
        fontname = font.fontname
        if isinstance(fontname, bytes):
            fontname = fix_fontname_bytes(fontname)
        if ncs not in self.color_space_names:
            self.color_space_names[ncs] = resolve_and_decode(ncs.name)
        color_space = self.color_space_names[ncs]
        stroke_color, fill_color = graphicstate.scolor, graphicstate.ncolor
        stroke_color = stroke_color if isinstance(stroke_color, tuple) else (stroke_color,)
        fill_color = fill_color if isinstance(fill_color, tuple) else (fill_color,)
        mcid, tag, page_number = resolve1(self.cur_mcid), self.cur_tag, page.page_number
        # Lower and upper edge of a character above the baseline, before the matrix.
        low = font.get_descent() * fontsize + rise
        high = low + fontsize
        upright = a * d * scaling > 0 and b * c <= 0
        page_height, page_doctop = page.height, page.initial_doctop
        left_offset, top_offset = page.mediabox[:2]
        append_char = self.cur_item._objs.append
        needs_charspace = False
        for part in seq:
            if isinstance(part, (int, float)):  # kerning
                x -= part * dxscale
                needs_charspace = True
                continue
            if not isinstance(part, bytes):
                continue
            for cid in font.decode(part):
                if needs_charspace:
                    x += charspace
                glyph = glyph_by_cid.get(cid)
                if glyph is None:
                    glyph = glyph_by_cid[cid] = self._find_glyph(font, cid)
                text, width = glyph
                advance = width * fontsize * scaling
                origin_x, origin_y = x * a + y * c + e, x * b + y * d + f
                if b or c:  # turned or slanted: the box around the four corners
                    xs = (c * low + origin_x, a * advance + c * low + origin_x,
                          a * advance + c * high + origin_x, c * high + origin_x)
                    ys = (d * low + origin_y, b * advance + d * low + origin_y,
                          b * advance + d * high + origin_y, d * high + origin_y)
                    x0, x1, y0, y1 = min(xs), max(xs), min(ys), max(ys)
                else:
                    x0, x1, y0, y1 = origin_x, a * advance + origin_x, d * low + origin_y, d * high + origin_y
                    if x1 < x0:
                        x0, x1 = x1, x0
                    if y1 < y0:
                        y0, y1 = y1, y0
                top = (page_height - y1) + top_offset
                height = y1 - y0
                append_char({
                    "matrix": (a, b, c, d, origin_x, origin_y), "fontname": fontname, "adv": advance,
                    "upright": upright,
                    "x0": x0 + left_offset if left_offset else x0, "y0": y0,
                    "x1": x1 + left_offset if left_offset else x1, "y1": y1,
                    "width": x1 - x0, "height": height, "size": height, "mcid": mcid, "tag": tag,
                    "object_type": "char", "page_number": page_number, "ncs": color_space, "text": text,
                    "stroking_color": stroke_color, "non_stroking_color": fill_color,
                    "top": top, "bottom": (page_height - y0) + top_offset, "doctop": page_doctop + top})
                x += advance
                if cid == 32 and wordspace:
                    x += wordspace
                needs_charspace = True
        return x, y


def read_page_objects(page):
    """``page.objects`` of pdfplumber: characters, lines, rectangles, curves and images."""
    device = _Device(page)
    try:
        _Interpreter(page.pdf.rsrcmgr, device).process_page(page.page_obj)
    except Exception as error:
        raise PdfminerException(error)
    objects = {}  # {type: list of objects}

    def collect(items):
        for item in items:
            if isinstance(item, LTContainer):
                collect(item._objs)
                continue
            if item.__class__ is not dict:
                item = page.process_object(item)
            objects.setdefault(item["object_type"], []).append(item)

    collect(device.get_result()._objs)
    return objects
