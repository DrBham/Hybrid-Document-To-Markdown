"""Word 97-2003 documents and their forerunners; the files are written here byte by byte."""
from io import BytesIO
import struct

import olefile
from openpyxl import Workbook
from PIL import Image
import pytest

from compound_file import compound_file
from document_converter.converters.office_package import DAMAGED_MESSAGE, PASSWORD_NEEDED_MESSAGE
from document_converter.core.models import UnsupportedSource
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter

BOLD, ITALIC, DELETED, HIDDEN = b"\x35\x08\1", b"\x36\x08\1", b"\0\x08\1", b"\x3c\x08\1"
SPECIAL = b"\x55\x08\1"
IN_TABLE, ROW_END = b"\x16\x24\1", b"\x16\x24\1\x17\x24\1"
STORIES = ("footnotes", "headers", "macros", "comments", "endnotes", "boxes", "header boxes")


def plc(positions, entries=()):
    return struct.pack(f"<{len(positions)}i", *positions) + b"".join(entries)


def pages(runs, paragraphs):
    """512-byte pages of (start, end, property bytes), one run a page."""
    for start, end, data in runs:
        page = bytearray(512)
        struct.pack_into("<II", page, 0, start, end)
        page[8], page[511] = 100, 1
        if paragraphs:
            data = data + bytes(len(data) % 2)
            page[200:202 + len(data)] = bytes([0, len(data) // 2]) + data
        else:
            page[200:201 + len(data)] = bytes([len(data)]) + data
        yield bytes(page)


def style(number, name, parent=0xFFF, paragraph=b""):
    names = struct.pack("<H", len(name)) + name.encode("utf-16-le") + b"\0\0"
    changes = struct.pack("<HH", 2 + len(paragraph), 0) + paragraph + bytes(len(paragraph) % 2) + struct.pack("<H", 0)
    body = struct.pack("<HHHHH", number, 1 | parent << 4, 2, 0, 0) + names + changes
    return struct.pack("<H", len(body)) + body


def word(runs, *, paragraphs=(), tables=None, data=b"", stories=None, streams=None, flags=0, length=None):
    """A .doc file. ``runs``: text or (text, sprms); ``paragraphs``: (style, sprms) by index; ``tables``: {number of the pair: bytes}."""
    stories = stories or {}
    runs = [(run, b"") if isinstance(run, str) else run for run in [*runs, *(run for name in STORIES for run in stories.get(name, ()))]]
    size = {name: sum(len(run if isinstance(run, str) else run[0]) for run in stories.get(name, ())) for name in STORIES}
    text = "".join(run for run, _ in runs)
    main = bytearray(0x800) + text.encode("utf-16-le")
    main += bytes(-len(main) % 512)
    characters, position = [], 0x800
    for run, sprms in runs:
        characters.append((position, position + 2 * len(run), sprms))
        position += 2 * len(run)
    marks, position = [], 0x800
    for index, part in enumerate(text.replace("\7", "\r").split("\r")[:-1]):
        number, sprms = dict(enumerate(paragraphs)).get(index, (0, b""))
        marks.append((position, position + 2 * len(part) + 2, struct.pack("<H", number) + sprms))
        position += 2 * len(part) + 2
    tables = {33: b"\2" + struct.pack("<I", 16) + plc((0, len(text)), [struct.pack("<HIH", 0, 0x800, 0)]), **(tables or {})}
    for number, found in ((12, characters), (13, marks)):
        first = len(main) // 512
        main += b"".join(pages(found, number == 13))
        tables[number] = plc([start for start, *_ in found] + [found[-1][1]], [struct.pack("<I", first + n) for n in range(len(found))])
    table = b""
    struct.pack_into("<HH", main, 0, 0xA5EC, 0xC1)
    struct.pack_into("<HH", main, 10, 0x200 | flags, 0)
    struct.pack_into("<H", main, 32, 14)
    struct.pack_into("<H", main, 62, 22)
    struct.pack_into("<8i", main, 76, length or len(text) - sum(size.values()), *size.values())
    struct.pack_into("<H", main, 152, 93)
    for number, content in tables.items():
        struct.pack_into("<II", main, 154 + 8 * number, len(table), len(content))
        table += content
    return compound_file({"WordDocument": bytes(main), "1Table": table, "Data": data, **(streams or {})})


def convert(tmp_path, data, **options):
    source = tmp_path / "source.doc"
    source.write_bytes(data)
    return ConverterRouter(options=ConversionOptions(metadata_mode="omit", **options)).convert(source)


def location(offset):
    return b"\x03\x6a" + struct.pack("<I", offset)


STYLES = struct.pack("<HHH", 4, 3, 10) + style(0, "Normal") + style(1, "Judul 1", 0) + style(0xFFE, "Bab", 1)


def test_styles_and_formats(tmp_path):
    result = convert(tmp_path, word(
        ["Satu\r", "Dua\r", ("Tebal:", BOLD), "x dan ", ("miring", BOLD + ITALIC), (" juga", ITALIC), ("dihapus", DELETED),
         ("rahasia", HIDDEN), " H", ("2", b"\x48\x2a\2"), "O <b> [a](javascript:x)\r# teks\r"],
        paragraphs=[(1, b""), (2, b"")], tables={1: STYLES}))
    assert result.markdown == ("# Satu\n\n# Dua\n\n**Tebal**:x dan ***miring** juga* H<sub>2</sub>O \\<b> [a\\](javascript:x)\n\n\\# teks")
    assert "Tracked deletions were left out; the text is shown with all changes accepted." in result.warnings
    assert "Hidden Word text was skipped." in result.warnings


def test_pieces_in_any_order_and_width(tmp_path):
    narrow = b"\x93first\x94 "  # one byte a character, where two of them look like one of UTF-16
    pieces = b"\2" + struct.pack("<I", 28) + plc((0, 8, 17), [struct.pack("<HIH", 0, 0x40000000 | 2 * (0x800 + 18), 0),
                                                              struct.pack("<HIH", 0, 0x800, 0)])
    result = convert(tmp_path, word(["second \u2192\r", narrow.decode("utf-16-le"), "\r"], tables={33: pieces}, length=17))
    assert result.markdown == "\u201cfirst\u201d second \u2192"


def cells(edges, flags):
    body = bytes([len(flags)]) + struct.pack(f"<{len(edges)}h", *edges) + b"".join(struct.pack("<H18x", flag) for flag in flags)
    return ROW_END + b"\x08\xd6" + struct.pack("<H", len(body) + 1) + body


def test_tables(tmp_path):
    row = [(0, IN_TABLE)] * 2
    plain = cells((0, 1000, 2000), (0, 0))
    result = convert(tmp_path, word(["A\7B\7\7", "1\r2\7|\7\7", "end\r"],
                                    paragraphs=[*row, (0, plain), *row, (0, IN_TABLE), (0, plain)]))
    assert result.markdown == "| A | B |\n| --- | --- |\n| 1<br>2 | \\| |\n\nend"
    result = convert(tmp_path, word(["A\7\7", "1\7" "2\7\7", "\7" "3\7\7"], paragraphs=[
        (0, IN_TABLE), (0, cells((0, 2000), (0,))), *row, (0, cells((0, 1000, 2000), (0x60, 0))), *row, (0, cells((0, 1000, 2000), (0x20, 0)))]))
    assert result.markdown == ('<table><tr><td colspan="2">A</td></tr>\n<tr><td rowspan="2">1</td><td>2</td></tr>\n<tr><td>3</td></tr>\n</table>')


def level(form, text, start=1):
    text = "".join(chr(int(char)) if char.isdigit() else char for char in text)
    return struct.pack("<iBB", start, form, 0) + bytes(18 + 4) + struct.pack("<H", len(text)) + text.encode("utf-16-le")


def test_lists_show_the_labels_word_counts(tmp_path):
    levels = [level(0, "0."), level(4, "(1)"), level(0, "0.2")] + [level(23, "\uf0b7")] * 6
    lists = struct.pack("<H", 1) + struct.pack("<I", 7) + bytes(24) + b"".join(levels)
    overrides = struct.pack("<I", 1) + struct.pack("<I", 7) + bytes(12) + b"\xff" * 4

    def item(depth):
        return 0, b"\x0b\x46\1\0\x0a\x26" + bytes([depth])
    result = convert(tmp_path, word(["one\r", "sub\r", "sub\r", "two\r", "deep\r", "dot\r", "text\r", "three\r"],
                                    paragraphs=[*map(item, (0, 1, 1, 0, 2, 3)), (0, b""), item(0)], tables={73: lists, 74: overrides}))
    assert result.markdown == ("1. one\n   - (a) sub\n   - (b) sub\n2. two\n   - 2.1 deep\n     - dot\n\ntext\n\n3. three")


def test_fields_show_results_and_only_safe_links(tmp_path):
    def field(code, result):
        return [("\x13", SPECIAL), code, ("\x14", SPECIAL), result, ("\x15", SPECIAL)]
    box = struct.pack("<IH62x", 0, 68) + struct.pack("<IHHH", 0xFFFFFFFF, 1 | 1 << 2, 0, 0) + bytes(8)
    runs = [
        *field(' HYPERLINK "https://a.org/x" \\o "tip" ', "site"), " ", *field(' HYPERLINK "javascript:alert(1)" ', "bad"), " ",
        *field(" DATE \\* MERGEFORMAT ", "today"), " ", ("\x13", SPECIAL), " MACROBUTTON Name Click here", ("\x15", SPECIAL), "\r",
        ("\x13", SPECIAL), " FORMCHECKBOX ", ("\1", SPECIAL + b"\6\x08\1" + location(0)), ("\x14", SPECIAL), ("\x15", SPECIAL), " Yes\r",
        *field(' HYPERLINK \\l "_Ref1" ', "see"), " ", *field(' HYPERLINK \\l "gone" ', "nothing"), "\r"]
    place = sum(len(run if isinstance(run, str) else run[0]) for run in runs)
    names = b"\xff\xff\1\0\0\0" + struct.pack("<H", 5) + "_Ref1".encode("utf-16-le")
    result = convert(tmp_path, word([*runs, "My target\r"], paragraphs=[(0, b"")] * 3 + [(1, b"")], data=box,
                                    tables={1: STYLES, 21: names, 22: plc((place, place + 9), [bytes(4)])}))
    lines = result.markdown.split("\n\n")
    assert lines[0] == "[site](https://a.org/x) bad today Click here"
    assert lines[1] == "- [x] Yes" and lines[2] == "[see](#my-target) nothing" and lines[3] == "# My target"
    assert "Unsupported link scheme removed." in result.warnings


def test_notes_comments_and_headers(tmp_path):
    text = ["Word", ("\2", SPECIAL), " here", ("\5", SPECIAL), "\r"]
    result = convert(tmp_path, word(text, stories={
        "footnotes": [("\2", SPECIAL), " The note\r"], "headers": ["\r" * 6 + "Top\r", ("\x13", SPECIAL), "PAGE", ("\x14", SPECIAL), "7",
                                                                   ("\x15", SPECIAL), "\r"], "comments": [("\5", SPECIAL), "Why?\r"]},
        tables={2: plc((4, 11), [bytes(2)]), 3: plc((0, 11, 12)), 11: plc((0, 1, 2, 3, 4, 5, 6, 6, 10, 18, 18, 18, 18, 18)),
                4: plc((10, 11), [struct.pack("<20xHHHi", 0, 0, 0, 9)]), 5: plc((0, 6, 7)), 36: struct.pack("<H", 3) + "Ani".encode("utf-16-le"),
                37: b"\xff\xff\1\0\x0a\0" + struct.pack("<HHii", 0, 0x100, 9, 0), 42: plc((6, 11), [bytes(4)]), 43: plc((10, 11))}))
    assert result.markdown.startswith('Word<sup><a href="#footnote-1" id="footnote-ref-1">[1]</a></sup> here\n')
    assert '<li id="footnote-1"> The note <a href="#footnote-ref-1">' in result.markdown
    assert result.markdown.endswith('## Headers and footers\n\n- Top\n\n## Comments\n\n- On "here" (Ani): Why?')


def test_picture_takes_its_caption(tmp_path):
    png = BytesIO()
    Image.new("RGB", (2, 2), "red").save(png, "PNG")
    blip = struct.pack("<HHI", 0x6E0 << 4, 0xF01E, 17 + len(png.getvalue())) + bytes(17) + png.getvalue()
    data = b"\0" * 16 + struct.pack("<IHH60x", 68 + len(blip), 68, 0x64) + blip
    result = convert(tmp_path, word([("\1", SPECIAL + location(16)), "\r", "Figure 1. Red\r"], data=data))
    assert result.markdown.startswith("![Figure 1. Red](data:image/png;base64,") and result.markdown.endswith("\n\nFigure 1. Red")


def test_embedded_files_stand_where_the_object_stands(tmp_path):
    book, package = Workbook(), BytesIO()
    book.active.append(["Pen", 2500])
    book.save(package)
    field = [("\x13", SPECIAL), " EMBED Excel.Sheet.12 ", ("\x14", SPECIAL + b"\x0a\x08\1" + location(5)), ("\x15", SPECIAL)]
    result = convert(tmp_path, word(["Before\r", *field, "\rAfter\r"], streams={"ObjectPool/_5/Package": package.getvalue()}))
    assert result.markdown.startswith("Before\n\n*Embedded Excel sheet:*\n\n") and "| Pen | 2500 |" in result.markdown
    assert result.markdown.endswith("After")
    assert convert(tmp_path, word([*field, "\r"])).markdown == "[Embedded object: Excel.Sheet.12]"
    with olefile.OleFileIO(word([("Inner", BOLD), "\r"])) as inner:
        streams = {"ObjectPool/_5/" + "/".join(entry): inner.openstream(entry).read() for entry in inner.listdir()}
    assert convert(tmp_path, word([*field, "\r"], streams=streams)).markdown == "*Embedded Word document:*\n\n**Inner**"


def test_a_picture_repeated_without_end_stops_at_a_limit(tmp_path):
    png = BytesIO()
    Image.effect_noise((64, 64), 90).save(png, "PNG")
    blip = struct.pack("<HHI", 0x6E0 << 4, 0xF01E, 17 + len(png.getvalue())) + bytes(17) + png.getvalue()
    data = struct.pack("<IHH60x", 68 + len(blip), 68, 0x64) + blip
    result = convert(tmp_path, word([("\1" * 100, SPECIAL + location(0)), " Text\r"], data=data),
                     max_output_bytes=20 * len(png.getvalue()))
    assert result.markdown.count("![Word document image]") == 10 and "[Picture not included] Text" in result.markdown
    assert result.markdown.count("data:image/png") == 1
    assert "Pictures were left out where the Markdown would have become too large." in result.warnings


def old(text, version, *, fonts=b"", characters=(), flags=0, length=None):
    main = bytearray(0x300) + text
    main += bytes(-len(main) % 512)
    struct.pack_into("<HHxxHxxH", main, 0, 0xA5DB if version < 0x65 else 0xA5DC, version, 0x409, flags)
    struct.pack_into("<II", main, 0x18, 0x300, 0x300 + len(text))
    struct.pack_into("<i", main, 0x34, length or len(text))
    if characters:
        struct.pack_into("<Ii", main, 0xD0, len(main), len(fonts))
        main += fonts + bytes(-len(fonts) % 512)
        first = len(main) // 512
        main += b"".join(pages(characters, False))
        table = plc([begin for begin, *_ in characters] + [characters[-1][1]], [struct.pack("<H", first + n) for n in range(len(characters))])
        struct.pack_into("<Ii", main, 0xB8, len(main), len(table))
        main += table
    return bytes(main)


def test_older_versions(tmp_path):
    names = [(0, "Times"), (204, "Times Cyr"), (2, "Symbol")]
    fonts = b"".join(bytes([6 + len(name), 0, 0, 0, charset, 0]) + name.encode() + b"\0" for charset, name in names)
    text = b"caf\xe9 " + "Привет".encode("cp1251") + b" \xb7\r"
    main = old(text, 0x68, fonts=b"\0\0" + fonts, characters=[
        (0x300, 0x305, b"\x55\1"), (0x305, 0x30B, b"\x5d\1\0"), (0x30B, 0x30C, b""), (0x30C, 0x30D, b"\x5d\2\0"), (0x30D, 0x30E, b"")])
    assert convert(tmp_path, compound_file({"WordDocument": main})).markdown == "**café** Привет •"
    main = old("Word 95 \u65e5\r".encode("utf-16-le"), 0x68, flags=0x1000, length=10)
    assert convert(tmp_path, compound_file({"WordDocument": main})).markdown == "Word 95 \u65e5"
    assert convert(tmp_path, old(b"Word 2 says \x93hi\x94\r\n", 0x2D)).markdown == "Word 2 says \u201chi\u201d"
    text = b"Macintosh \xd2hi\xd3\r"
    head = b"\xfe\x37\0\x23" + bytes(16) + struct.pack(">II", 0x100, 0x100 + len(text))
    assert convert(tmp_path, head.ljust(0x100, b"\0") + text).markdown == "Macintosh \u201chi\u201d"


def test_locked_and_damaged_files_say_what_to_do(tmp_path):
    with pytest.raises(UnsupportedSource, match=PASSWORD_NEEDED_MESSAGE[:30]):
        convert(tmp_path, word(["secret\r"], flags=0x100))
    with pytest.raises(UnsupportedSource, match=DAMAGED_MESSAGE[:30]):
        convert(tmp_path, compound_file({"WordDocument": b"\xec\xa5\xc1\0" + bytes(600)}))
    absurd = b"\xff\xff\xff\x7f" * 40
    result = convert(tmp_path, word(["Kept\r"], tables={number: absurd for number in (1, 2, 4, 11, 15, 21, 22, 40, 46, 50, 56, 73, 74)}))
    assert "Kept" in result.markdown and any("damaged" in warning for warning in result.warnings)
    data = bytearray(word(["Kept\r"]))
    page = data.rindex(struct.pack("<II", 0x800, 0x80A) + b"\x64")  # the page of the paragraph formats
    data[page + 511] = 101
    result = convert(tmp_path, bytes(data))
    assert result.markdown == "Kept" and any("damaged" in warning for warning in result.warnings)
