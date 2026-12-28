"""Decode source text without silently corrupting it."""
import codecs
import re

DEFAULT_ENCODING = "utf-8-sig"
XML_ENCODING = re.compile(rb"^(?:\xef\xbb\xbf)?<\?xml[^>]*?encoding\s*=\s*[\"']([A-Za-z0-9_.:-]+)")
# Guesses worth trusting: scripts whose bytes look nothing like Western European
# text. Old Latin code pages are guessed unreliably on short files.
_DISTINCT_GUESSES = {
    "cp932", "shift_jis", "shift_jis_2004", "euc_jp", "iso2022_jp", "gb18030", "gbk", "gb2312",
    "cp936", "big5", "big5hkscs", "cp950", "euc_kr", "cp949", "cp1251", "koi8_r", "cp1253",
    "cp1254", "cp1255", "cp1256", "cp874", "euc_jis_2004", "euc_jisx0213",
}
# WHATWG Encoding: browsers read these labels as the larger Windows code page.
_WEB_LABELS = {
    "iso-8859-1": "cp1252", "iso8859-1": "cp1252", "latin1": "cp1252", "l1": "cp1252", "us-ascii": "cp1252",
    "ascii": "cp1252", "iso-8859-9": "cp1254", "tis-620": "cp874", "iso-8859-11": "cp874", "gb2312": "gb18030",
    "gbk": "gb18030", "shift_jis": "cp932", "shift-jis": "cp932", "x-sjis": "cp932", "euc-kr": "cp949",
    "ks_c_5601-1987": "cp949", "big5": "big5hkscs",
    "iso-8859-8-i": "iso8859_8", "logical": "iso8859_8", "x-mac-roman": "mac_roman", "macintosh": "mac_roman",
    "x-mac-cyrillic": "mac_cyrillic", "windows-949": "cp949", "windows-874": "cp874",
}
_ASCII_PROBE = b"<\\u0041\\n-" + b"a" * 64
_BROKEN_BYTES = "document-converter-cp1252"
codecs.register_error(_BROKEN_BYTES, lambda error: (
    error.object[error.start:error.end].decode("cp1252", "replace"), error.end))


def declared_encoding(data: bytes, pattern: re.Pattern) -> str | None:
    """Return the encoding a file names in its own header, when it is a known, non-UTF codec."""
    match = pattern.search(data[:4096])
    if match is None:
        return None
    label = match[1].decode("ascii").lower()
    try:
        name = codecs.lookup(_WEB_LABELS.get(label, label)).name
        # Python also names codecs that are no text encodings (hex, rot13, idna, unicode_escape).
        if _ASCII_PROBE.decode(name) != _ASCII_PROBE.decode("ascii"):
            return None
    except (LookupError, UnicodeError):
        return None
    return None if name.startswith("utf") else name


def _utf16_without_mark(data: bytes) -> str | None:
    """UTF-16 text in a Latin script has a zero in nearly every other byte."""
    sample = data[:4096]
    for name, zeros, others in (("utf-16-le", sample[1::2], sample[::2]), ("utf-16-be", sample[::2], sample[1::2])):
        if zeros.count(0) > len(zeros) * 0.6 and others.count(0) < len(others) * 0.1:
            return name
    return None


def decode_text(data: bytes, preferred: str = DEFAULT_ENCODING, declared: str | None = None) -> tuple[str, str | None]:
    """Return ``(text, warning)``.

    A UTF-16/32 byte-order mark is unambiguous and honoured unless another
    encoding was chosen explicitly. ``"auto"`` (the GUI profile) also guesses
    non-UTF-8 text and warns; every other value stays strict so no byte is
    silently reinterpreted. ``declared`` is the encoding the file itself names;
    bytes that are valid non-ASCII UTF-8 outweigh it.
    """
    if preferred in {DEFAULT_ENCODING, "auto"}:
        for bom, name in ((codecs.BOM_UTF32_LE, "utf-32"), (codecs.BOM_UTF32_BE, "utf-32"),
                          (codecs.BOM_UTF16_LE, "utf-16"), (codecs.BOM_UTF16_BE, "utf-16")):
            if data.startswith(bom):
                return data.decode(name), f"Source text is {name.upper()}; it was converted to UTF-8."
        if declared:
            try:
                if data.isascii():
                    return data.decode(declared), None
                data.decode(DEFAULT_ENCODING)
            except UnicodeDecodeError:
                try:
                    return data.decode(declared), None
                except UnicodeDecodeError:
                    text = data.decode(declared, "replace")
                    broken = text.count("\ufffd")
                    if sum(char > "\x7f" for char in text) > broken * 4:  # a stray byte does not make the name wrong
                        return text, f"{broken} characters of this text could not be read; they are shown as \ufffd."
    if preferred != "auto":
        return data.decode(preferred), None
    unmarked = _utf16_without_mark(data)
    if unmarked:
        try:
            return data.decode(unmarked), f"Source looks like {unmarked.upper()} without a mark; it was converted to UTF-8."
        except UnicodeDecodeError:
            pass
    try:
        return data.decode(DEFAULT_ENCODING), None
    except UnicodeDecodeError:
        pass
    # A few stray bytes in UTF-8 text (mixed or cut files) must not turn all of it into mojibake.
    readable = data.decode("utf-8", "ignore")
    broken = len(data) - len(readable.encode())
    if sum(char > "\x7f" for char in readable) > broken * 3:
        return data.decode(DEFAULT_ENCODING, _BROKEN_BYTES), (
            f"Source is UTF-8 with {broken} invalid bytes; those were read as cp1252. Check names and symbols.")
    from charset_normalizer import from_bytes

    match = from_bytes(data).best()
    # Such scripts write runs of non-ASCII letters; lone ones are accents in a short Western text.
    if match is not None and match.encoding in _DISTINCT_GUESSES and re.search(r"[^\x00-\x7f]{2}", str(match)):
        encoding, text = match.encoding, str(match)
    else:
        try:
            encoding, text = "cp1252", data.decode("cp1252")
        except UnicodeDecodeError:
            if match is not None:
                encoding, text = match.encoding, str(match)
            else:
                # Latin-1 maps every byte; refuse it only when the result is clearly binary.
                encoding, text = "latin-1", data.decode("latin-1")
                controls = sum(1 for char in text if (ord(char) < 32 and char not in "\t\n\r") or 127 <= ord(char) < 160)
                if controls > len(text) * 0.1:
                    raise ValueError("Source looks like binary data, not text")
    return text, f"Source is not UTF-8; it was read as {encoding}. Check names and symbols."
