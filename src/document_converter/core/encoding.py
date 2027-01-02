"""Finds the character encoding of a text file and decodes it; a guess or a repair always gives a warning."""
import codecs
import re

DEFAULT_ENCODING = "utf-8-sig"
XML_ENCODING_PATTERN = re.compile(rb"^(?:\xef\xbb\xbf)?<\?xml[^>]*?encoding\s*=\s*[\"']([A-Za-z0-9_.:-]+)")
# Guesses worth trusting: scripts whose bytes look nothing like Western European
# text. Old Latin code pages are guessed unreliably on short files.
_TRUSTED_GUESSES = {
    "cp932", "shift_jis", "shift_jis_2004", "euc_jp", "iso2022_jp", "gb18030", "gbk", "gb2312",
    "cp936", "big5", "big5hkscs", "cp950", "euc_kr", "cp949", "cp1251", "koi8_r", "cp1253",
    "cp1254", "cp1255", "cp1256", "cp874", "euc_jis_2004", "euc_jisx0213",
}
# Browsers read these names as the larger Windows code page (WHATWG Encoding Standard).
_CODEC_BY_WEB_LABEL = {
    "iso-8859-1": "cp1252", "iso8859-1": "cp1252", "latin1": "cp1252", "l1": "cp1252", "us-ascii": "cp1252",
    "ascii": "cp1252", "iso-8859-9": "cp1254", "tis-620": "cp874", "iso-8859-11": "cp874", "gb2312": "gb18030",
    "gbk": "gb18030", "shift_jis": "cp932", "shift-jis": "cp932", "x-sjis": "cp932", "euc-kr": "cp949",
    "ks_c_5601-1987": "cp949", "big5": "big5hkscs",
    "iso-8859-8-i": "iso8859_8", "logical": "iso8859_8", "x-mac-roman": "mac_roman", "macintosh": "mac_roman",
    "x-mac-cyrillic": "mac_cyrillic", "windows-949": "cp949", "windows-874": "cp874",
}
_ASCII_SAMPLE = b"<\\u0041\\n-" + b"a" * 64
# The name of an error handler for bytes.decode().
_READ_INVALID_BYTES_AS_CP1252 = "document-converter-cp1252"
codecs.register_error(_READ_INVALID_BYTES_AS_CP1252, lambda error: (
    error.object[error.start:error.end].decode("cp1252", "replace"), error.end))


def declared_encoding(data: bytes, pattern: re.Pattern) -> str | None:
    """Return the encoding a file names in its own header, when it is a known, non-UTF codec."""
    match = pattern.search(data[:4096])
    if match is None:
        return None
    label = match[1].decode("ascii").lower()
    try:
        name = codecs.lookup(_CODEC_BY_WEB_LABEL.get(label, label)).name
        # Python also names codecs that are no text encodings (hex, rot13, idna, unicode_escape).
        if _ASCII_SAMPLE.decode(name) != _ASCII_SAMPLE.decode("ascii"):
            return None
    except (LookupError, UnicodeError):
        return None
    return None if name.startswith("utf") else name


def _guess_utf16_without_bom(data: bytes) -> str | None:
    """UTF-16 text in a Latin script has a zero in nearly every other byte."""
    sample = data[:4096]
    for name, high_bytes, low_bytes in (("utf-16-le", sample[1::2], sample[::2]),
                                        ("utf-16-be", sample[::2], sample[1::2])):
        if high_bytes.count(0) > len(high_bytes) * 0.6 and low_bytes.count(0) < len(low_bytes) * 0.1:
            return name
    return None


def _count_non_ascii(text: str) -> int:
    return sum(char > "\x7f" for char in text)


def _decode_by_bom(data: bytes) -> tuple[str, str] | None:
    """(text, warning) of a file that starts with a UTF-16 or UTF-32 byte-order mark."""
    for bom, name in ((codecs.BOM_UTF32_LE, "utf-32"), (codecs.BOM_UTF32_BE, "utf-32"),
                      (codecs.BOM_UTF16_LE, "utf-16"), (codecs.BOM_UTF16_BE, "utf-16")):
        if data.startswith(bom):
            return data.decode(name), f"Source text is {name.upper()}; it was converted to UTF-8."
    return None


def _decode_as_declared(data: bytes, declared: str) -> tuple[str, str | None] | None:
    """(text, warning) in the encoding that the file names itself; None when its bytes show another one."""
    if not data.isascii():
        try:
            data.decode(DEFAULT_ENCODING)
            return None  # valid UTF-8 with letters beyond ASCII is hardly ever anything else
        except UnicodeDecodeError:
            pass
    try:
        return data.decode(declared), None
    except UnicodeDecodeError:
        text = data.decode(declared, "replace")
    unreadable_count = text.count("\ufffd")
    if _count_non_ascii(text) > unreadable_count * 4:  # a stray byte does not make the name wrong
        return text, f"{unreadable_count} characters of this text could not be read; they are shown as \ufffd."
    return None


def _decode_by_guess(data: bytes) -> tuple[str, str | None]:
    """(text, warning) of a file that gives no hint; the order goes from the surest guess to the weakest."""
    utf16_name = _guess_utf16_without_bom(data)
    if utf16_name:
        try:
            return data.decode(utf16_name), (
                f"Source looks like {utf16_name.upper()} without a mark; it was converted to UTF-8.")
        except UnicodeDecodeError:
            pass
    try:
        return data.decode(DEFAULT_ENCODING), None
    except UnicodeDecodeError:
        pass
    # A few stray bytes in UTF-8 text (mixed or cut files) must not turn all of it into wrong letters.
    readable_text = data.decode("utf-8", "ignore")
    invalid_byte_count = len(data) - len(readable_text.encode())
    if _count_non_ascii(readable_text) > invalid_byte_count * 3:
        return data.decode(DEFAULT_ENCODING, _READ_INVALID_BYTES_AS_CP1252), (
            f"Source is UTF-8 with {invalid_byte_count} invalid bytes; those were read as cp1252. "
            "Check names and symbols.")
    encoding, text = _decode_old_code_page(data)
    return text, f"Source is not UTF-8; it was read as {encoding}. Check names and symbols."


def _decode_old_code_page(data: bytes) -> tuple[str, str]:
    """(encoding, text) of a file in a code page from before Unicode."""
    from charset_normalizer import from_bytes

    guess = from_bytes(data).best()
    # Such scripts write runs of non-ASCII letters; lone ones are accents in a short Western text.
    if (guess is not None and guess.encoding in _TRUSTED_GUESSES
            and re.search(r"[^\x00-\x7f]{2}", str(guess))):
        return guess.encoding, str(guess)
    try:
        return "cp1252", data.decode("cp1252")
    except UnicodeDecodeError:
        pass
    if guess is not None:
        return guess.encoding, str(guess)
    # Latin-1 maps every byte; refuse it only when the result is clearly binary.
    text = data.decode("latin-1")
    control_count = sum((ord(char) < 32 and char not in "\t\n\r") or 127 <= ord(char) < 160 for char in text)
    if control_count > len(text) * 0.1:
        raise ValueError("Source looks like binary data, not text")
    return "latin-1", text


def decode_text(data: bytes, preferred: str = DEFAULT_ENCODING, declared: str | None = None) -> tuple[str, str | None]:
    """Return ``(text, warning)``.

    A UTF-16/32 byte-order mark is unambiguous and honoured unless another encoding was chosen explicitly.
    ``preferred="auto"``, which the window uses, also guesses the encoding of text that is not UTF-8, and warns;
    every other value stays strict, so that no byte is silently misread. ``declared`` is the encoding that the
    file itself names; bytes that are valid UTF-8 beyond ASCII outweigh it.
    """
    if preferred in {DEFAULT_ENCODING, "auto"}:
        decoded = _decode_by_bom(data) or (_decode_as_declared(data, declared) if declared else None)
        if decoded is not None:
            return decoded
    if preferred != "auto":
        return data.decode(preferred), None
    return _decode_by_guess(data)
