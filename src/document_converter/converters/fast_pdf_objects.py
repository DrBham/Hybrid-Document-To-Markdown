"""The same PDF page objects as pdfplumber, several times faster and with less to load.

pdfminer reads a content stream one token per method call and pdfplumber copies every
character attribute by attribute. Here one regular expression reads the stream and a
character becomes its pdfplumber dictionary directly. The results are the same; see
tests/test_fast_pdf_objects.py.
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
for _name in ("cryptography", "cryptography.hazmat", "cryptography.hazmat.backends", "cryptography.hazmat.primitives",
              "cryptography.hazmat.primitives.ciphers"):
    sys.modules.setdefault(_name, ModuleType(_name)).__dict__.setdefault("default_backend", None)
sys.modules[_name].__dict__.update({key: sys.modules[_name].__dict__.get(key) for key in ("Cipher", "algorithms", "modes")})

from pdfminer import pdftypes
from pdfminer.cmapdb import CMapDB
from pdfminer.layout import LTContainer
from pdfminer.encodingdb import EncodingDB
from pdfminer.pdffont import PDFSimpleFont, PDFType1Font, PDFUnicodeNotDefined
from pdfminer.pdfinterp import LITERALS_ASCII85_DECODE, PDFPageInterpreter
from pdfminer.pdftypes import PDFStream, resolve1, stream_value
from pdfminer.utils import decode_text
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
CMAPS = Path(getattr(sys, "_MEIPASS", "")) / "assets" / "cmaps.tar.xz"

_TOKEN = re.compile(rb"""[\s\x00]*+(?:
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
_STRING_MARK = re.compile(rb"[()\\]")
_NAME_HEX = re.compile(rb"#([0-9a-fA-F]{1,2})?")
_ESCAPE = re.compile(rb"\\(?:([0-7]{1,3})|\r\n|([\s\S]))")
_ESCAPED = {b"b": b"\b", b"t": b"\t", b"n": b"\n", b"f": b"\f", b"r": b"\r", b"(": b"(", b")": b")", b"\\": b"\\"}
_LAST_NEWLINE = re.compile(rb"(\r\n|[\r\n])$")
_HEX_PAIR = re.compile(rb"[0-9a-fA-F]{2}|.")
_BI, _ID, _EI = KWD(b"BI"), KWD(b"ID"), KWD(b"EI")


def _unescape(match):
    if match[1]:
        return bytes((int(match[1], 8),))
    return _ESCAPED.get(match[2], b"") if match[2] else b""


def _hex_string(digits):
    digits = b"".join(digits.split())
    if len(digits) % 2 == 0:
        return bytes.fromhex(digits.decode("ascii"))
    return _HEX_PAIR.sub(lambda pair: bytes((int(pair[0], 16),)), digits)


def _name(raw):
    if b"#" in raw:
        raw = _NAME_HEX.sub(lambda code: bytes((int(code[1], 16),)) if code[1] else b"", raw)
    try:
        return LIT(raw.decode("utf-8"))
    except UnicodeDecodeError:
        return LIT(raw)


def _dictionary(objects):
    pairs = zip(objects[::2], objects[1::2])
    return {literal_name(key): value for key, value in pairs if value is not None}


def content_objects(streams):
    """Operands and operators of the content streams, in the order pdfminer returns them."""
    streams = iter(streams)
    names, operators = {}, {b"true": True, b"false": False}
    kind, stack, outer = None, [], []
    data, position = b"", 0

    def extend(everything):
        """Append the next stream, or all of them, to what is left; False at the end."""
        nonlocal data, position
        parts = [data[position:]]
        for stream in streams:
            parts += [stream.get_data(), b"\n"]
            if not everything:
                break
        data, position = b"".join(parts), 0
        return len(parts) > 1

    while extend(False):
        scan = _TOKEN.scanner(data).match
        while match := scan():
            index = match.lastindex
            if index <= 2:
                try:
                    value = int(match[1]) if index == 1 else float(match[2])
                except ValueError:  # a sign or a dot on its own
                    continue
            elif index == 3:
                word = match[3]
                value = operators.get(word)
                if value is None:
                    value = operators[word] = KWD(word)
                if value is _BI:
                    outer.append((kind, stack))
                    kind, stack = "image", []
                    continue
                if value is _ID:
                    if kind != "image":
                        continue
                    objects = stack
                    kind, stack = outer.pop()
                    if len(objects) % 2:
                        continue
                    facts = {literal_name(key): resolve1(item) for key, item in zip(objects[::2], objects[1::2])}
                    filters = facts.get("F")
                    first = filters[0] if isinstance(filters, list) and filters else filters
                    ascii85 = first in LITERALS_ASCII85_DECODE
                    position = match.start(3) + 3
                    ending = re.compile(rb"~>\s" if ascii85 else rb"EI\s")
                    end = ending.search(data, position)
                    if end is None and (not extend(True) or (end := ending.search(data)) is None):
                        return
                    body = data[position:end.start()]
                    body = body[:-4] + _LAST_NEWLINE.sub(b"", body[-4:])
                    # An image inside an array or a dictionary ends that too, as in pdfminer.
                    kind, stack, outer = None, [], []
                    yield PDFStream(facts, body + b"~>" if ascii85 else body)
                    if not ascii85:
                        yield _EI
                    scan = _TOKEN.scanner(data, end.end()).match
                    continue
            elif index == 4:
                value = match[4]
            elif index == 5:
                outer.append((kind, stack))
                kind, stack = "array", []
                continue
            elif index == 6:
                if kind != "array":
                    continue
                value = stack
                kind, stack = outer.pop()
            elif index == 7:
                raw = match[7]
                value = names.get(raw)
                if value is None:
                    value = names[raw] = _name(raw)
            elif index == 8:
                value = _hex_string(match[8])
            elif index == 9:
                outer.append((kind, stack))
                kind, stack = "dictionary", []
                continue
            elif index == 10:
                if kind != "dictionary":
                    continue
                value = _dictionary(stack)
                kind, stack = outer.pop()
            elif index == 11:
                position, everything = match.start(11), False
                while True:
                    depth, at = 0, position
                    while mark := _STRING_MARK.search(data, at):
                        at = mark.end()
                        if mark[0] == b"\\":
                            at += 1
                        else:
                            depth += 1 if mark[0] == b"(" else -1
                            if not depth:
                                break
                    if mark is not None or everything:
                        break
                    extend(True)
                    everything = True
                if mark is None:  # never closed: the rest of the page is inside it
                    return
                value = _ESCAPE.sub(_unescape, data[position + 1:at - 1])
                scan = _TOKEN.scanner(data, at).match
            elif index >= 12:
                if index != 14:
                    continue
                if match[14] == b"{":
                    outer.append((kind, stack))
                    kind, stack = "procedure", []
                    continue
                if match[14] == b"}":
                    if kind != "procedure":
                        continue
                    value = stack
                    kind, stack = outer.pop()
                else:
                    value = KWD(match[14])
            if outer:
                stack.append(value)
            else:
                yield value
        position = len(data)


_nexttoken, _MAIN = PSBaseParser.nexttoken, PSBaseParser._parse_main


def _quick_token(self):
    """PSBaseParser.nexttoken for fonts, CMaps and object streams: one match for a whole token."""
    if not self._tokens and not self.eof and self._parse1.__func__ is _MAIN:
        while match := _TOKEN.match(self.buf, self.charpos):
            index, end = match.lastindex, match.end()
            if end == len(self.buf) or index == 11:  # perhaps cut off, or a string that needs care
                break
            self.charpos = end
            if index == 1 or index == 2:
                try:
                    value = int(match[1]) if index == 1 else float(match[2])
                except ValueError:
                    continue
            elif index == 4:
                value = match[4]
            elif index == 7:
                value = _name(match[7])
            elif index == 8:
                value = _hex_string(match[8])
            elif index == 12 or index == 13:
                continue
            else:
                word = match[index]
                value = True if word == b"true" else False if word == b"false" else KWD(word)
            start = match.start(index)
            return self.bufpos + (start - 1 if index in (4, 7, 8) else start), value
    return _nexttoken(self)


PSBaseParser.nexttoken = _quick_token


_load_data = CMapDB._load_data.__func__


def _load_packed(cls, name):
    """CMapDB._load_data; it finds a map of the packed file in the folder for temporary files."""
    if re.search(r"[\\/:]", name):  # looking for "\\\\server\\share\\x" already signs in to that server
        raise CMapDB.CMapNotFound(name)
    if CMAPS.is_file():
        os.environ["CMAP_PATH"] = folder = tempfile.gettempdir()
        with tarfile.open(CMAPS) as archive:
            for member in archive:
                if member.name == f"{name}.json.gz":
                    archive.extract(member, folder, filter="data")
                    break
    return _load_data(cls, name)


CMapDB._load_data = classmethod(_load_packed)


def open_readable_pdf(source, document):
    """What pdfminer reads: the file, or a copy of ``document``, open in PDFium, that is decrypted and mended.

    Bytes in front of the file, or wrong places of its objects, can cost pdfminer every page.
    """
    if document is None or pdfium.FPDF_GetSecurityHandlerRevision(document) < 0 and _page_count(source) >= len(document):
        return source
    copy = BytesIO()
    document.save(copy, flags=pdfium.FPDF_REMOVE_SECURITY)
    return copy


def _page_count(source):
    """The pages that pdfminer finds."""
    with suppress(Exception), source.open("rb") as file:  # it has no common error for damaged files
        return sum(1 for _ in PDFPage.create_pages(PDFDocument(PDFParser(file))))
    return 0


class _Interpreter(PDFPageInterpreter):
    def process_page(self, page):
        self.sheet = page
        super().process_page(page)

    def render_contents(self, resources, streams, ctm=(1, 0, 0, 1, 0, 0)):
        super().render_contents(resources, streams, ctm=ctm)
        sheet, self.sheet = getattr(self, "sheet", None), None
        if sheet is not None:
            self._appearances(sheet, ctm)

    def _appearances(self, page, ctm):
        """Read what form fields, stamps and typed notes show; it is not in the contents of the page."""
        from pdfminer.pdftypes import PDFStream, dict_value, list_value
        from pdfminer.utils import mult_matrix
        for annot in resolve1(page.annots) or []:
            try:
                annot = resolve1(annot)
                kind = getattr(resolve1(annot.get("Subtype")), "name", "")
                if kind not in ("Widget", "Stamp", "FreeText", "Watermark") or int(resolve1(annot.get("F")) or 0) & 0x22:
                    continue
                field = annot if "FT" in annot else resolve1(annot.get("Parent")) or {}
                if getattr(resolve1(field.get("FT")), "name", "") == "Btn" and not int(resolve1(field.get("Ff")) or 0) & 0x10000:
                    continue  # a check mark: it stays in the list of fields
                look = resolve1((resolve1(annot.get("AP")) or {}).get("N"))
                if isinstance(look, dict):
                    look = resolve1(look.get(getattr(resolve1(annot.get("AS")), "name", "")))
                if not isinstance(look, PDFStream):
                    continue
                x0, y0, x1, y1 = [resolve1(v) for v in list_value(look["BBox"])]
                a, b, c, d, e, f = matrix = tuple(resolve1(v) for v in list_value(look.get("Matrix", [1, 0, 0, 1, 0, 0])))
                xs = [a * x + c * y + e for x in (x0, x1) for y in (y0, y1)]
                ys = [b * x + d * y + f for x in (x0, x1) for y in (y0, y1)]
                left, low, right, high = [resolve1(v) for v in list_value(annot["Rect"])]
                left, right, low, high = min(left, right), max(left, right), min(low, high), max(low, high)
                wide, tall = (right - left) / (max(xs) - min(xs)), (high - low) / (max(ys) - min(ys))
                place = (wide, 0, 0, tall, left - min(xs) * wide, low - min(ys) * tall)
                self.device.begin_figure("look", (x0, y0, x1, y1), matrix)
                self.subinterp().render_contents(dict_value(look.get("Resources", {})), [look], ctm=mult_matrix(mult_matrix(matrix, place), ctm))
                self.device.end_figure("look")
            except (KeyError, TypeError, ValueError, ZeroDivisionError, AttributeError):
                continue

    def execute(self, streams):
        self.stream_ids.clear()
        contents = [stream for stream in map(stream_value, streams)
                    if stream.objid is not None and stream.objid not in self.parent_stream_ids]
        self.stream_ids.update(stream.objid for stream in contents)
        calls = {}
        for item in content_objects(contents):
            if item.__class__ is not PSKeyword:
                self.argstack.append(item)
                continue
            if item not in calls:
                name = item.name.decode("utf-8", "ignore").replace("*", "_a").replace('"', "_w").replace("'", "_q")
                call = getattr(self, "do_" + name, None)
                calls[item] = call, call and call.__code__.co_argcount - 1
            call, count = calls[item]
            if call is None:
                continue
            if count:
                arguments = self.argstack[-count:]
                del self.argstack[-count:]
                if len(arguments) == count:
                    call(*arguments)
            else:
                call()

    def do_BDC(self, tag, props):
        self.device.resources = self.resources
        super().do_BDC(tag, props)

    def do_Do(self, xobjid):
        entries = getattr(resolve1(self.xobjmap.get(getattr(xobjid, "name", None))), "attrs", {})
        layers = self.device.layers
        marks = layers[:]
        layers.append(_is_hidden(self.device.page.pdf.doc, entries.get("OC")))
        super().do_Do(xobjid)
        layers[:] = marks  # the drawing may leave marks open, or close one too many

    def do_TJ(self, seq):
        if self.textstate.font is not None:  # the device reads the colors at once: no copy of the state
            self.device.render_string(self.textstate, seq, self.graphicstate.ncs, self.graphicstate)


def _hidden_layers(document):
    """The object numbers of the layers that are off when the PDF opens."""
    if not hasattr(document, "hidden_layers"):
        document.hidden_layers = set()
        with suppress(AttributeError, KeyError, TypeError):
            settings = resolve1(resolve1(document.catalog["OCProperties"])["D"])
            document.hidden_layers = {layer.objid for layer in resolve1(settings.get("OFF")) or ()}
            if getattr(resolve1(settings.get("BaseState")), "name", "") == "OFF":
                layers = resolve1(resolve1(document.catalog["OCProperties"])["OCGs"])
                document.hidden_layers |= {layer.objid for layer in layers} - {layer.objid for layer in resolve1(settings.get("ON")) or ()}
    return document.hidden_layers


def _is_hidden(document, layer):
    """True for a layer that is off, or a membership (OCMD) of nothing but such layers."""
    off = _hidden_layers(document)
    with suppress(AttributeError, KeyError, TypeError):
        if getattr(layer, "objid", None) in off:
            return True
        membership = resolve1(layer)
        members = membership.get("OCGs")
        members = resolve1(members) if isinstance(resolve1(members), list) else [members]
        states = [member.objid in off for member in members]
        policy = getattr(resolve1(membership.get("P")), "name", "")
        return bool(states) and {"AllOn": any(states), "AnyOff": not any(states), "AllOff": not all(states)}.get(policy, all(states))
    return False


_resolve = pdftypes.PDFObjRef.resolve


def _resolve_all_the_way(self, default=None):
    """What a reference stands for; one that leads back to itself, which pdfminer follows for ever, stands for nothing."""
    value, seen = _resolve(self, default), {self.objid}
    while value.__class__ is pdftypes.PDFObjRef:
        if value.objid in seen:
            return default
        seen.add(value.objid)
        value = _resolve(value, default)
    return value


pdftypes.PDFObjRef.resolve = _resolve_all_the_way


damaged_stream_count = [0]  # compressed streams of which the end could not be read, since the program started


def _count_lost(data):
    """pdfminer's function, which says nothing about the loss and takes hours for a few megabytes."""
    if not data.strip():
        return b""  # a page without content
    reader, text, place = zlib.decompressobj(), bytearray(), 0
    try:
        for place in range(len(data)):
            text += reader.decompress(data[place:place + 1])
            if len(text) > MAX_UNZIPPED_BYTES:
                break
        bare = zlib.decompressobj(-15)
        bare.decompress(data[2:], MAX_UNZIPPED_BYTES)
        # Cut off; nothing is lost when only the checksum is missing, or the end mark after a flush.
        damaged_stream_count[0] += not (bare.eof or data.rstrip(b"\r\n").endswith(b"\0\0\xff\xff"))
    except zlib.error:
        damaged_stream_count[0] += 1
        if place < len(data) - 3:
            raise
    return bytes(text)


class _Zlib:
    """What pdfminer calls zlib: a page of 1 MB can unpack to 1 GB, more than the computer has."""
    error = zlib.error

    @staticmethod
    def decompress(data):
        reader = zlib.decompressobj()
        text = reader.decompress(data, MAX_UNZIPPED_BYTES)
        if not reader.eof:
            raise zlib.error("cut off, or too large")
        return text


pdftypes.zlib = _Zlib


pdftypes.decompress_corrupted = _count_lost


_SIGN_FONT = re.compile(r"(?:[A-Z]{6}\+)?(?:(symbol)(?=mt|ps|[-, ]|$)|(wingdings|webdings) ?-?([23])?|(?:itc)?zapfdingbats|monotypesorts)", re.I)
_DINGBATS = {code: chr(code + (0x26E0 if code < 0x7F else 0x26C0)) for code in (*range(0x21, 0x7F), *range(0xA1, 0xF0), *range(0xF1, 0xFF))}
_DINGBATS.update({0x80 + number: chr(0x2768 + number) for number in range(14)})
_DINGBATS.update(zip(b"%*+Hlnstuw\xa8\xa9\xaa\xab\xd5\xd6\xd7", "\u260e\u261b\u261e\u2605\u25cf\u25a0\u25b2\u25bc\u25c6\u25d7\u2663\u2666\u2665\u2660\u2192\u2194\u2195"))
_DINGBATS.update({0xAC + number: chr(0x2460 + number) for number in range(10)})
# The names of these signs, in the order of their codes; other fonts use names such as "a65" for letters.
_DINGBAT_NAMES = {"a" + name: _DINGBATS[code] for code, name in enumerate((
    "1 2 202 3 4 5 119 118 117 11 12 13 14 15 16 105 17 18 19 20 21 22 23 24 25 26 27 28 6 7 8 9 10 29 30 31 32 33 34 35 36 37 38 39 40 "
    "41 42 43 44 45 46 47 48 49 50 51 52 53 54 55 56 57 58 59 60 61 62 63 64 65 66 67 68 69 70 71 72 73 74 203 75 204 76 77 78 79 81 82 "
    "83 84 97 98 99 100").split(), 0x21)} | {f"a{number}": _DINGBATS[number + 52] for number in range(120, 161)}
# The same signs, but every computer can show them.
_PLAINER = str.maketrans("\U0001f5f6\U0001f5f4\U0001f5d9\U0001f5f8\U0001f5f7\U0001f5f5\U0001f5f9\U0001f78e\U0001f78f\U0001f868\U0001f869\U0001f86a\U0001f86b\U0001f87a\u2b9a\u25fc\u26ab\U0001f53e",
                         "\u2717\u2717\u2717\u2713\u2612\u2612\u2611\u2610\u2610\u2190\u2191\u2192\u2193\u2794\u27a2\u25a0\u25cf\u274d")
# {number of a glyph in the font file of Wingdings: its code}: a two-byte font counts the glyphs, and few tell their signs.
_WINGDINGS = tuple(zip((0x20, 0x55, 0x6C, 0x6D, 0x6E, 0x6F, 0x71, 0x72, 0x73, 0x75, 0x76, 0x77, 0x78, 0x7B, 0x7D, 0x80, 0x96, 0x9E, 0xA0, 0xA1, 0xA7, 0xA8, 0xA9, 0xB4, 0xFB, 0xFF),
                       (-29, -25, 14, 20, 22, 23, 24, 22, 25, 22, 35, 19, -25, -38, -42, -30, -63, -38, -30, -38, -36, -35, -27, -26, -195, -30)))
_WINGDINGS = {code + shift: code for code in range(0x20, 0x100) if code != 0x7F for shift in (next(shift for start, shift in reversed(_WINGDINGS) if start <= code),)}
# Math fonts of journals that number their signs as TeX does: a minus without a name would be lost.
_TEX_SIGNS = re.compile(r"\+Adv(?:P4C4E74|MacMthSyN)$")
_TEX_NAMES = dict(zip(("C0", "C1", "C2", "C3", "C6", "C14", "C20", "C21", "C24"), "\u2212\u00b7\u00d7*\u00b1\u00b0\u2264\u2265~"))
# Their first sign is the minus, and the table of characters that many journals add begins at the second.
_TEX_MINUS = re.compile(r"(?:^|\+)(?:TeX_CM_Maths_Symbols|CMSY\d+)$")
_read_font = PDFSimpleFont.__init__


def _read_named_signs(self, descriptor, widths, spec):
    _read_font(self, descriptor, widths, spec)
    found, encoding = _SIGN_FONT.match(str(getattr(self, "basefont", ""))), resolve1(spec.get("Encoding"))
    signs = _DINGBAT_NAMES if found and not found[1] and not found[2] else _TEX_NAMES if _TEX_SIGNS.search(str(getattr(self, "basefont", ""))) else {}
    if signs and isinstance(encoding, dict):
        code, names = 0, resolve1(encoding.get("Differences"))
        for item in names if isinstance(names, list) else ():
            if isinstance(item, int):
                code = item
                continue
            name = getattr(item, "name", "")
            if signs is _DINGBAT_NAMES or name in signs:
                self.cid2unicode[code] = signs.get(name, self.cid2unicode.get(code, ""))
            code += 1


PDFSimpleFont.__init__ = _read_named_signs
_read_letters = PDFType1Font.__init__


def _read_standard_letters(self, rsrcmgr, spec):
    """pdfminer looks for the letters that a font file names and finds none when it only says that it has the usual ones."""
    _read_letters(self, rsrcmgr, spec)
    if not self.cid2unicode and b"/Encoding StandardEncoding" in self.fontfile.get_data():
        self.cid2unicode = EncodingDB.get_encoding("StandardEncoding")


PDFType1Font.__init__ = _read_standard_letters


def _sign(font, cid, text):
    """What a font of signs draws; its letters are only places in the font: "m" in Symbol is the Greek one in "\u03bcg"."""
    name = str(getattr(font, "basefont", font.fontname))
    if text == "(cid:0)" and isinstance(font, PDFSimpleFont) and _TEX_MINUS.search(name):
        return "\u2212"
    found = _SIGN_FONT.match(name)
    if found is None or not text.strip():
        return text
    code = None
    if isinstance(font, PDFSimpleFont) and (text.startswith("(cid:") or cid not in getattr(font.unicode_map, "cid2unichr", ()) and any(
            font.cid2unicode is letters for letters in EncodingDB.encodings.values())):
        code = cid
    elif not isinstance(font, PDFSimpleFont) and (found[2] or "").lower() == "wingdings" and not found[3] and (
            text.startswith("(cid:") or cid > 0x7F and text == chr(cid)):  # a table that only repeats the number of the glyph
        code = _WINGDINGS.get(cid)
    elif len(text) == 1 and ("\uf020" <= text <= "\uf0ff" or text < "\x80" and text.isalpha()
                             or not found[1] and (text < "\x80" or "\xa0" <= text <= "\xff")):
        code = ord(text) & 0xFF
    if not found[1] and not found[2]:
        return _DINGBATS.get(code, text)
    from mammoth.docx.dingbats import dingbats  # here: few files need it
    family = "Symbol" if found[1] else found[2].title() + (" " + found[3] if found[3] else "")
    return chr(dingbats[family, code]).translate(_PLAINER) if (family, code) in dingbats else text


class _Device(PDFPageAggregatorWithMarkedContent):
    def __init__(self, page):
        super().__init__(page.pdf.rsrcmgr, pageno=page.page_number, laparams=page.pdf.laparams)
        self.page, self.fonts, self.spaces = page, {}, {}
        self.paths = 0
        self.layers, page.unseen = [], []  # open marks of layers, True for one that is off; letters nobody sees
        self.resources = None  # of the page, or of the form that is drawn
        self.actual = []  # open marks that tell their text: (number of open marks, text, objects drawn so far, their list)

    def begin_tag(self, tag, props=None):
        name = getattr(props, "name", None)
        off = False
        with suppress(AttributeError, KeyError, TypeError):
            said = props if name is None else resolve1(resolve1(resolve1(self.resources)["Properties"])[name])
            if "ActualText" in said:
                placed = self.cur_item._objs
                self.actual.append((len(self.layers), resolve1(said["ActualText"]), len(placed), placed))
        if name is not None and getattr(tag, "name", "") == "OC":
            with suppress(AttributeError, KeyError, TypeError):
                off = _is_hidden(self.page.pdf.doc, resolve1(resolve1(self.resources)["Properties"])[name])
        self.layers.append(off)
        super().begin_tag(tag, props)

    def end_tag(self):
        if self.layers:
            self.layers.pop()
        while self.actual and self.actual[-1][0] >= len(self.layers):
            _depth, text, start, placed = self.actual.pop()
            drawn = [c for c in placed[start:] if c.__class__ is dict]
            # A few letters for a glyph are normal; a whole book for one is an attack on the memory.
            text = decode_text(text) if isinstance(text, bytes) and len(text) <= 200 * len(drawn) else ""
            # Only where the font does not name its letters: elsewhere the letters themselves are as good.
            if text.strip() and any(c["text"].startswith("(cid:") or "\ue000" <= c["text"] <= "\uf8ff" for c in drawn) and all(
                    abs(c["bottom"] - drawn[0]["bottom"]) < 0.1 * c["size"] for c in drawn):
                drawn[0].update(text=text, x0=min(c["x0"] for c in drawn), x1=max(c["x1"] for c in drawn))
                placed[start:] = [item for item in placed[start:] if item.__class__ is not dict] + drawn[:1]
        super().end_tag()

    def render_string(self, textstate, seq, ncs, graphicstate):
        placed = self.cur_item._objs
        before = len(placed)
        super().render_string(textstate, seq, ncs, graphicstate)
        if textstate.font.is_vertical():
            placed[before:] = [self._downward(c) for c in placed[before:]]
        if textstate.render == 3 or True in self.layers:
            self.page.unseen += ((c, True in self.layers) for c in placed[before:] if c["text"].isalnum())

    def _downward(self, item):
        """A letter of vertical writing, told like a letter of a line that is turned to read downwards."""
        char = self.page.process_object(item)
        a, b, c, d, e, f = char["matrix"]
        upright = b * c < 0 and abs(a) < 0.01 * abs(b)
        return {**char, "matrix": (-c, -d, a, b, e, f), "upright": upright, "size": char["height"] if upright else char["width"]}

    def paint_path(self, gstate, stroke, fill, evenodd, path):
        self.paths += 1
        if self.paths <= 20_000:  # more than that is a drawing, not the rules of a table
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

    def _glyph(self, font, cid):
        try:
            text = font.to_unichr(cid)
        except PDFUnicodeNotDefined:
            text = self.handle_undefined_char(font, cid)
        return _sign(font, cid, text), font.char_width(cid)

    def render_string_horizontal(self, seq, matrix, pos, font, fontsize, scaling, charspace, wordspace, rise,
                                 dxscale, ncs, graphicstate):
        """LTChar and Page.process_object in one step, with the same arithmetic."""
        page = self.page
        x, y = pos
        a, b, c, d, e, f = matrix
        glyphs = self.fonts.setdefault(font, {})
        fontname = font.fontname
        if isinstance(fontname, bytes):
            fontname = fix_fontname_bytes(fontname)
        if ncs not in self.spaces:
            self.spaces[ncs] = resolve_and_decode(ncs.name)
        space = self.spaces[ncs]
        stroking, filling = graphicstate.scolor, graphicstate.ncolor
        stroking = stroking if isinstance(stroking, tuple) else (stroking,)
        filling = filling if isinstance(filling, tuple) else (filling,)
        mcid, tag, number = resolve1(self.cur_mcid), self.cur_tag, page.page_number
        low = font.get_descent() * fontsize + rise
        high = low + fontsize
        upright = a * d * scaling > 0 and b * c <= 0
        page_height, doctop, (left, above) = page.height, page.initial_doctop, page.mediabox[:2]
        add = self.cur_item._objs.append
        spaced = False
        for part in seq:
            if isinstance(part, (int, float)):
                x -= part * dxscale
                spaced = True
                continue
            if not isinstance(part, bytes):
                continue
            for cid in font.decode(part):
                if spaced:
                    x += charspace
                glyph = glyphs.get(cid)
                if glyph is None:
                    glyph = glyphs[cid] = self._glyph(font, cid)
                text, width = glyph
                advance = width * fontsize * scaling
                right, up = x * a + y * c + e, x * b + y * d + f
                if b or c:
                    xs = c * low + right, a * advance + c * low + right, a * advance + c * high + right, c * high + right
                    ys = d * low + up, b * advance + d * low + up, b * advance + d * high + up, d * high + up
                    x0, x1, y0, y1 = min(xs), max(xs), min(ys), max(ys)
                else:
                    x0, x1, y0, y1 = right, a * advance + right, d * low + up, d * high + up
                    if x1 < x0:
                        x0, x1 = x1, x0
                    if y1 < y0:
                        y0, y1 = y1, y0
                top = (page_height - y1) + above
                size = y1 - y0
                add({"matrix": (a, b, c, d, right, up), "fontname": fontname, "adv": advance, "upright": upright,
                     "x0": x0 + left if left else x0, "y0": y0, "x1": x1 + left if left else x1, "y1": y1,
                     "width": x1 - x0, "height": size, "size": size, "mcid": mcid, "tag": tag,
                     "object_type": "char", "page_number": number, "ncs": space, "text": text,
                     "stroking_color": stroking, "non_stroking_color": filling,
                     "top": top, "bottom": (page_height - y0) + above, "doctop": doctop + top})
                x += advance
                if cid == 32 and wordspace:
                    x += wordspace
                spaced = True
        return x, y


def read_page_objects(page):
    """``page.objects`` of pdfplumber: characters, lines, rectangles, curves and images."""
    device = _Device(page)
    try:
        _Interpreter(page.pdf.rsrcmgr, device).process_page(page.page_obj)
    except Exception as exc:
        raise PdfminerException(exc)
    objects = {}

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
