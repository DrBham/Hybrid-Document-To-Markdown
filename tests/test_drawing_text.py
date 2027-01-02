"""Text inside Windows drawings (EMF), such as a part of an Excel sheet that was pasted as a picture."""
import gzip
from io import BytesIO
import struct
from zipfile import ZipFile

from docx import Document
from PIL import Image
import pytest

from document_converter.converters.drawing_text import read_drawing
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter

PNG = b"\x89PNG\r\n\x1a\n"
ROWS = [("Income", "Actual", "Budget"), ("Fees", "1,270", "1,345"), ("Grants", "490", "505"), ("Total", "1,760", "1,850")]


def record(kind, layout="", *values):
    data = struct.pack("<" + layout, *values)
    return struct.pack("<II", kind, 8 + len(data)) + data


def text_record(x, y, text, width=6):
    raw = text.encode("utf-16-le") + b"\0" * (len(text) % 2 * 2)
    head = struct.pack("<4iIff", 0, 0, 0, 0, 1, 1.0, 1.0)
    head += struct.pack("<iiIII4iI", x, y, len(text), 76, 0, 0, 0, 0, 0, 76 + len(raw))
    return record(84, f"{len(head + raw)}s{len(text)}I", head + raw, *[width] * len(text))


def drawing(*records):
    body = (record(82, "Iiiiii", 1, -12, 0, 0, 0, 400) + record(37, "I", 1) + record(22, "I", 24)
            + b"".join(records) + record(14, "III", 0, 0, 20))
    return record(1, "8i4sII", *[0] * 8, b" EMF", 0x10000, 88 + len(body)) + body


def table(rows, turned=False):
    records = [record(82, "Iiiiii", 2, -12, 0, 900, 0, 400) + record(37, "I", 2)] if turned else []
    for row_number, row in enumerate(rows):
        for column, text in enumerate(row):
            records.append(text_record(20 + 120 * column, 40 + 20 * row_number, text))
    return drawing(*records)


def read(data):
    return read_drawing(data, ConversionOptions(metadata_mode="omit"))


def test_a_pasted_sheet_becomes_a_table():
    expected = ("| Income | Actual | Budget |\n| --- | --- | --- |\n| Fees | 1,270 | 1,345 |\n| Grants | 490 | 505 |\n"
                "| Total | 1,760 | 1,850 |")
    words = "Income Actual Budget Fees 1,270 1,345 Grants 490 505 Total 1,760 1,850"
    assert read(table(ROWS)) == (expected, words)
    assert read(gzip.compress(table(ROWS))) == (expected, words)  # .emz


def test_places_follow_the_scales_and_moves_of_the_drawing():
    moved = drawing(
        record(17, "I", 8), record(9, "ii", 1000, 1000), record(11, "ii", 500, 500), record(33),
        record(36, "6fI", 1, 0, 0, 1, 300, 40, 4), record(82, "Iiiiii", 2, -24, 0, 0, 0, 400), record(37, "I", 2),
        *(text_record(240 * column, 40 * number, text, 12) for number, row in enumerate(ROWS) for column, text in enumerate(row)),
        record(34, "i", -1), text_record(300, 400, "Source: ledger", 12))
    tables, _words = read(moved)
    assert "| Grants | 490 | 505 |" in tables and tables.endswith("Source: ledger")


@pytest.mark.parametrize("data, words", [
    (drawing(*(text_record(20, 40 + 90 * index, text) for index, text in enumerate(("0", "500", "1,000", "Sales")))), "0 500 1,000 Sales"),
    (table(ROWS[:1], turned=True), "Income Actual Budget"), (drawing(), ""), (PNG, ""), (b"", ""),
    (table(ROWS)[:300], "Income"), (b"\x1f\x8b broken", ""),
])
def test_a_chart_or_a_damaged_drawing_gives_at_most_its_words(data, words):
    assert read(data) == ("", words)


def test_a_word_file_shows_the_table_below_the_picture(tmp_path, monkeypatch):
    monkeypatch.setattr("document_converter.embedded_media.converter.convert_to_png", lambda data: PNG)
    picture = BytesIO()
    Image.new("RGB", (4, 4)).save(picture, "PNG")
    document = Document()
    document.add_paragraph("Before")
    document.add_picture(picture)
    document.add_paragraph("After").add_run().add_picture(picture)
    document.save(tmp_path / "plain.docx")
    with ZipFile(tmp_path / "plain.docx") as source, ZipFile(tmp_path / "report.docx", "w") as target:
        for name in source.namelist():
            data = source.read(name).replace(b"image/png", b"image/x-emf")
            target.writestr(name, table(ROWS) if name.endswith(".png") else data)
    markdown = ConverterRouter(options=ConversionOptions(metadata_mode="omit")).convert(tmp_path / "report.docx").markdown
    before, after = markdown.split("After")
    assert before.startswith("Before\n\n![Word document image][") and "]\n\n| Income | Actual | Budget |\n| --- |" in before
    assert after.startswith("![Word document image: Income Actual Budget Fees 1,270")  # inside a paragraph only the words


def test_old_slides_and_word_files_read_their_drawings_too(tmp_path, monkeypatch):
    import test_legacy_powerpoint as slides
    import test_legacy_word as words
    monkeypatch.setattr("document_converter.converters.legacy_powerpoint.convert_to_png", lambda data: PNG)
    monkeypatch.setattr("document_converter.converters.legacy_word.convert_to_png", lambda data: PNG)
    data = table(ROWS)
    header = bytes(16) + struct.pack("<I24xIBB", len(data), len(data), 0xFE, 0xFE)
    blip = slides.record(0xF01A, header, data, instance=0x3D4)
    store = slides.record(0x40B, slides.record(0xF000, slides.record(0xF001, slides.record(
        0xF007, bytes(20), slides.number(len(blip), 1, 0), bytes(4)))))
    page = slides.page(slides.shape(kind=75, properties=[(0x104, 1), (0x105, "costs.emf")]))
    markdown = slides.convert(slides.deck(tmp_path, page, page, document=store, pictures=blip)).markdown
    assert markdown.count("| Fees | 1,270 | 1,345 |") == 1 and markdown.count("![costs.emf][") == 2

    place = bytes(16) + struct.pack("<IHH60x", 68 + len(blip), 68, 0x64) + blip
    path = words.word([("Costs: \1", words.SPECIAL + words.location(16)), "\r"], data=place)
    assert "![Income Actual Budget Fees 1,270" in words.convert(tmp_path, path).markdown
