"""PowerPoint 97-2003 presentations, built record by record as [MS-PPT] and [MS-ODRAW] describe them."""
from base64 import b64encode
import re
import struct
import zlib

from PIL import Image
import pytest

from compound_file import compound_file
from document_converter.core.models import UnsupportedSource
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter

TITLE, BODY, FOOTER = 13, 14, 9


def record(kind, *parts, instance=0):
    """A record; one made of records is a container."""
    body = b"".join(parts)
    return struct.pack("<HHI", instance << 4 | (0xF if kind in CONTAINERS else 0), kind, len(body)) + body


CONTAINERS = {0x3E8, 0x3EE, 0x3F0, 0x3F2, 0x3F8, 0x409, 0x40B, 0x40C, 0x7D5, 0xFCC, 0xFD7, 0xFD9, 0xFF0, 0xFF2, 0x1388, 0x138A, 0x138B,
              0x2EE0, 0xF000, 0xF001, 0xF002, 0xF003, 0xF004, 0xF00D, 0xF011}


def number(*values):
    return struct.pack(f"<{len(values)}I", *values)


def text(words, kind=4, look=b""):
    """Header, characters and, where given, a StyleTextPropAtom of one text."""
    return record(0xF9F, number(kind)) + record(0xFA0, words.encode("utf-16-le")) + (record(0xFA1, look) if look else b"")


def look(paragraphs, characters):
    """(length, level, whether a bullet shows) of each paragraph, (length, style, position) of each run."""
    data = b"".join(struct.pack("<IHIH", count, level, 1, bullet) for count, level, bullet in paragraphs)
    return data + b"".join(struct.pack("<IIHh", count, 0x80003, style, position) for count, style, position in characters)


def shape(words=b"", at=(0, 0, 100, 100), placeholder=0, properties=(), data=b"", child=False, kind=1):
    """A shape at (left, top, right, bottom); ``properties`` are (number, value or text)."""
    left, top, right, bottom = at
    table = tail = b""
    for key, value in properties:
        if isinstance(value, str):
            value = (value + "\0").encode("utf-16-le")
            tail += value
            key, value = key | 0x8000, len(value)
        table += struct.pack("<HI", key, value)
    data += record(0xBC3, number(0) + bytes([placeholder, 0, 0, 0])) if placeholder else b""
    return record(0xF004, record(0xF00A, number(1, 0), instance=kind), record(0xF00B, table + tail, instance=len(properties)),
                  record(0xF00F, struct.pack("<4i", *at)) if child else record(0xF010, struct.pack("<4h", top, left, right, bottom)),
                  record(0xF011, data), record(0xF00D, words) if words else b"")


def group(*shapes, at=(0, 0, 100, 100), properties=()):
    head = record(0xF004, record(0xF009, struct.pack("<4i", *at)), shape(at=at, properties=properties)[8:])
    return record(0xF003, head, *shapes)


def page(*shapes, kind=0x3EE, master=0, notes=0, extra=b""):
    atom = record(0x3EF, bytes(12) + number(master, notes, 0))
    return record(kind, atom, record(0x40C, record(0xF002, group(*shapes))), extra)


def deck(tmp_path, *slides, outlines=(), notes=(), master=b"", document=b"", objects=(), pictures=b"", name="deck.ppt", encrypted=False):
    """Save a presentation with one master or a list of them; objects get the persist numbers from 100 on."""
    stream, places = b"", {}
    masters = [master] * bool(master) if isinstance(master, bytes) else master

    def store(key, data):
        nonlocal stream
        places[key] = len(stream)
        stream += data

    def pages(instance, first, count, texts=()):
        entries = [record(0x3F3, number(first + index, 0, 0, first + index, 0)) + (texts[index] if index < len(texts) else b"")
                   for index in range(count)]
        return record(0xFF0, *entries, instance=instance)

    store(1, record(0x3E8, document, pages(1, 90, len(masters)), pages(0, 10, len(slides), outlines), pages(2, 60, len(notes))))
    for first, items in ((10, slides), (60, notes), (90, masters), (100, objects)):
        for index, item in enumerate(items):
            store(first + index, item)
    table = len(stream)
    stream += record(0x1772, *(number(1 << 20 | key, place) for key, place in places.items()))
    edit = len(stream)
    stream += record(0xFF5, number(0, 0, 0, table, 1, 200, 0))
    user = record(0xFF6, number(20, 0xF3D1C4DF if encrypted else 0xE391C05F, edit) + bytes(8))
    path = tmp_path / name
    path.write_bytes(compound_file({"PowerPoint Document": stream, "Current User": user, "Pictures": pictures}))
    return path


def convert(path, **options):
    return ConverterRouter(options=ConversionOptions(metadata_mode="omit", **options)).convert(path)


def test_title_lists_emphasis_and_notes(tmp_path):
    words = "First\rNested\rWater H2O"
    body = text(words, 1, look([(6, 0, 1), (7, 1, 1), (10, 0, 0)], [(6, 1, 0), (7, 2, 0), (7, 0, 0), (1, 0, -25), (2, 0, 0)]))
    result = convert(deck(
        tmp_path, page(shape(body, (0, 200, 500, 400), BODY), shape(text("Plan\v2024", 0), (0, 10, 500, 100), TITLE), notes=60),
        notes=[page(shape(text("Say hello", 2), placeholder=12), shape(text("Loose remark"), (0, 300, 9, 400)), kind=0x3F0)]))
    assert result.markdown.strip() == ("<!-- Slide number: 1 -->\n\n# Plan 2024\n\n- **First**\n  - *Nested*\n\nWater H<sub>2</sub>O\n\n"
                                       "### Notes:\n\nSay hello\n\nLoose remark")
    assert result.warnings == ()


def test_outline_text_is_shown_once_and_slides_keep_their_order(tmp_path):
    reference = record(0xF9E, number(0))
    path = deck(tmp_path, page(shape(reference, placeholder=TITLE)), page(shape(reference, placeholder=TITLE)),
                outlines=[text("One", 0), text("Two", 0)], name="show.pps")
    assert re.findall("One|Two", convert(path).markdown) == ["One", "Two"]


def test_links_symbols_and_active_text(tmp_path):
    def link(index, address):
        return record(0xFD7, record(0xFD3, number(index)), record(0xFBA, address.encode("utf-16-le"), instance=1))

    def click(index):
        return record(0xFF2, record(0xFF3, number(0, index) + bytes([4, 0, 0, 8, 0, 0, 0, 0])))

    words = text("site \uf0b3 [x](javascript:a) <script>") + click(1) + record(0xFDF, number(0, 4))
    result = convert(deck(tmp_path, page(shape(words), shape(text("bad"), (0, 200, 9, 300), data=click(2))),
                          document=record(0x409, link(1, "https://example.org/"), link(2, "javascript:alert(1)"))))
    assert "[site](https://example.org/) ≥" in result.markdown
    assert r"[x\](javascript:a) \<script>" in result.markdown
    assert "bad" in result.markdown and "alert" not in result.markdown


def test_table_group_keeps_merged_cells(tmp_path):
    cells = [((0, 0, 200, 50), "Year"), ((0, 50, 100, 100), "2023"), ((100, 50, 200, 100), "7")]
    table = group(*(shape(text(words), at, child=True) for at, words in cells), at=(0, 0, 200, 100), properties=[(0x39F, 1)])
    assert '<td colspan="2"><p>Year</p></td>' in convert(deck(tmp_path, page(table))).markdown
    table = group(*(shape(text(words), at, child=True) for at, words in cells[1:]), at=(0, 0, 200, 100), properties=[(0x39F, 1)])
    assert "| 2023 | 7 |" in convert(deck(tmp_path, page(table))).markdown


def test_pictures_hidden_shapes_and_word_art(tmp_path):
    picture = tmp_path / "dot.png"
    Image.new("RGB", (2, 2), "red").save(picture)
    blip = record(0xF01E, bytes(17), picture.read_bytes(), instance=0x6E0)
    store = record(0x40B, record(0xF000, record(0xF001, record(0xF007, bytes(20), number(len(blip), 1, 0), bytes(4)))))
    path = deck(tmp_path, page(
        shape(kind=75, properties=[(0x104, 1), (0x105, r"C:\Users\someone\red dot.png")]),
        shape(text("secret"), (0, 200, 9, 300), properties=[(0x3BF, 0x20002)]),
        shape(at=(0, 400, 9, 500), properties=[(0xC0, "Big letters")])), document=store, pictures=blip)
    result = convert(path)
    assert "![red dot.png](data:image/png;base64," + b64encode(picture.read_bytes()).decode() in result.markdown
    assert "Big letters" in result.markdown and "secret" not in result.markdown
    assert result.warnings == ("Hidden slide objects were skipped.",)


def test_hidden_slide_footer_and_comment(tmp_path):
    hidden = record(0x3F9, number(0, 0) + b"\0\0\4\0" + bytes(4))
    comment = record(0x2EE0, *(record(0xFBA, words.encode("utf-16-le"), instance=index) for index, words in enumerate(("Ann", "Check this"))))
    tags = record(0x1388, record(0x138A, record(0xFBA, "___PPT10".encode("utf-16-le")), record(0x138B, comment)))
    footer = record(0xFD9, record(0xFDA, bytes([0, 0, 32, 0])), instance=3)
    master = page(shape(text("Click to edit Master title style", 0), placeholder=1), shape(text("Internal"), placeholder=FOOTER), kind=0x3F8)
    result = convert(deck(tmp_path, page(shape(text("shown")), master=90, extra=tags), page(shape(text("not shown")), extra=hidden),
                          master=master, document=footer))
    assert "not shown" not in result.markdown and "Click to edit" not in result.markdown
    assert "## Headers and footers\n\n- Internal" in result.markdown
    assert "- Slide 1 (Ann): Check this" in result.markdown
    assert result.warnings[0] == "Hidden slides were skipped: 2"


def chart_book():
    """A Microsoft Graph workbook: a title and a data sheet with a percentage."""
    def entry(kind, body):
        return struct.pack("<HH", kind, len(body)) + body

    def label(row, column, words):
        return entry(4, struct.pack("<HH3xBB", row, column, len(words), 0) + words.encode())

    return (entry(0x809, b"\x80\6\5\0" + bytes(12)) + entry(0x100D, b"\0\0\5\0Sales") + entry(0x1027, b"\1\0" + bytes(4))
            + label(0, 1, "Q1") + label(1, 0, "East") + entry(3, struct.pack("<HHBHd", 1, 1, 0, 9, 0.25)))


def ole_object(program, index=5, place=100):
    names = (record(0xFBA, program.encode("utf-16-le"), instance=which) for which in (1, 2))
    return record(0xFCC, record(0xFC3, number(1, 0, index, 0, place, 0)), *names)


def test_chart_and_unknown_objects(tmp_path):
    storage = compound_file({"Workbook": chart_book()})
    other = compound_file({"CONTENTS": b"x"})
    path = deck(tmp_path, page(shape(data=record(0xBC1, number(5))), shape(at=(0, 200, 9, 300), data=record(0xBC1, number(6)))),
                document=record(0x409, ole_object("MSGraph.Chart.8"), ole_object("Visio.Drawing.6", 6, 101)),
                objects=[record(0x1011, number(len(storage)), zlib.compress(storage), instance=1), record(0x1011, other)])
    result = convert(path)
    assert "### Chart: Sales\n\n|  | Q1 |\n| --- | --- |\n| East | 25% |" in result.markdown
    assert "Embedded object: Visio.Drawing.6" in result.markdown
    assert result.warnings == ("Embedded objects such as Excel sheets were not converted.",)


def test_file_dropped_on_a_slide_is_converted(tmp_path):
    native = b"\2\0a.csv\0C:\\a.csv\0" + number(0x30000, 1) + b"\0" + number(7) + b"k,v\n1,2"
    storage = compound_file({"\1Ole10Native": number(len(native)) + native})
    path = deck(tmp_path, page(shape(data=record(0xBC1, number(5)))), document=record(0x409, ole_object("Package")),
                objects=[record(0x1011, storage)])
    assert "| k | v |" in convert(path).markdown


def test_powerpoint_95_text(tmp_path):
    def old(kind, *parts, instance=0):
        body = b"".join(parts)
        return struct.pack("<IIII", kind, 0, len(body), instance) + body

    def box(words, placeholder, top):
        words = old(0xFA1, old(0xFA2, old(0xFE0, old(0x7EE, words, instance=0x35))))
        return old(0xBC2, old(0xBC3, bytes([placeholder]) + bytes(7)), old(0xBC1, bytes(16) + number(0, top, 9, top + 9) + bytes(8)), words)

    slide = old(0x3EE, old(0xBB8, box(b"Point A\rPoint \x93B\x94", 13, 500), box(b"Old deck", 12, 10)), old(0x3F0, old(0xBB8, box(b"Remark", 14, 0))))
    path = tmp_path / "old.ppt"
    path.write_bytes(compound_file({"Header": b"x", "PowerPoint Document": old(3, old(0x3E8, old(0x7D0, slide)))}))
    result = convert(path)
    assert result.markdown.strip() == "<!-- Slide number: 1 -->\n\n# Old deck\n\nPoint A\n\nPoint “B”\n\n### Notes:\n\nRemark"
    assert "PowerPoint 95" in result.warnings[0]


def test_damaged_files_say_so(tmp_path):
    with pytest.raises(UnsupportedSource, match="damaged"):  # locked, it says, but nothing tells how
        convert(deck(tmp_path, page(), encrypted=True))
    path = tmp_path / "cut.ppt"
    path.write_bytes(compound_file({"PowerPoint Document": b"\x0f\0\xe8\3\xff\xff\xff\xff", "Current User": b""}))
    with pytest.raises(UnsupportedSource, match="damaged"):
        convert(path)


def test_damaged_edit_chain_is_repaired(tmp_path):
    path = deck(tmp_path, page(shape(text("still here"))))
    data = path.read_bytes()
    user = data.index(struct.pack("<I", 0xE391C05F))
    path.write_bytes(data[:user + 4] + number(0x7FFFFFFF) + data[user + 8:])
    assert "still here" in convert(path).markdown


def test_deep_groups_and_repeated_objects_stay_small(tmp_path):
    nest = shape(text("bottom"))
    for _ in range(400):
        nest = group(nest)
    bomb = record(0x1011, number(0), zlib.compress(bytes(3_000_000)), instance=1)
    objects = b"".join(ole_object("Word.Document.8", 1000 + index) for index in range(300))
    shapes = [shape(at=(0, 200 + index, 9, 300), data=record(0xBC1, number(1000 + index))) for index in range(300)]
    result = convert(deck(tmp_path, page(shape(text("top")), nest, *shapes), document=record(0x409, objects), objects=[bomb]))
    assert "top" in result.markdown and result.markdown.count("[Embedded object:") == 300
    assert "Shapes in too many nested groups were left out." in result.warnings
