"""Decode source text without silently corrupting it."""
import codecs

DEFAULT_ENCODING = "utf-8-sig"
# Guesses worth trusting: scripts whose bytes look nothing like Western European
# text. Old Latin code pages are guessed unreliably on short files.
_DISTINCT_GUESSES = {
    "cp932", "shift_jis", "shift_jis_2004", "euc_jp", "iso2022_jp", "gb18030", "gbk", "gb2312",
    "cp936", "big5", "big5hkscs", "cp950", "euc_kr", "cp949", "cp1251", "koi8_r", "cp1253",
    "cp1255", "cp1256", "cp874",
}


def decode_text(data: bytes, preferred: str = DEFAULT_ENCODING) -> tuple[str, str | None]:
    """Return ``(text, warning)``.

    A UTF-16/32 byte-order mark is unambiguous and honoured unless another
    encoding was chosen explicitly. ``"auto"`` (the GUI profile) also guesses
    non-UTF-8 text and warns; every other value stays strict so no byte is
    silently reinterpreted.
    """
    if preferred in {DEFAULT_ENCODING, "auto"}:
        for bom, name in ((codecs.BOM_UTF32_LE, "utf-32"), (codecs.BOM_UTF32_BE, "utf-32"),
                          (codecs.BOM_UTF16_LE, "utf-16"), (codecs.BOM_UTF16_BE, "utf-16")):
            if data.startswith(bom):
                return data.decode(name), f"Source text is {name.upper()}; it was converted to UTF-8."
    if preferred != "auto":
        return data.decode(preferred), None
    try:
        return data.decode(DEFAULT_ENCODING), None
    except UnicodeDecodeError:
        pass
    from charset_normalizer import from_bytes

    match = from_bytes(data).best()
    if match is not None and match.encoding in _DISTINCT_GUESSES:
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
