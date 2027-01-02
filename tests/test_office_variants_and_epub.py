"""Office variants, EPUB and TSV, plus errors that tell the user what to do."""
import re
from io import BytesIO
import struct
from zipfile import ZipFile

import pytest
from compound_file import compound_file
from docx import Document
from openpyxl import Workbook
from PIL import Image

from document_converter.converters.office_package import open_compound_file
from document_converter.core.models import UnsupportedSource
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter


def convert(path, **options):
    return ConverterRouter(options=ConversionOptions(metadata_mode="omit", **options)).convert(path)


def rewrite(source, target, change):
    with ZipFile(source) as old, ZipFile(target, "w") as new:
        for name in old.namelist():
            new.writestr(name, change(name, old.read(name)))


def test_a_macro_file_converts_like_the_plain_type(tmp_path):
    plain = tmp_path / "x.docx"
    document = Document()
    document.add_heading("Plan", 1)
    document.save(plain)
    variant = tmp_path / "x.docm"
    rewrite(plain, variant, lambda name, data: data.replace(
        b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
        b"application/vnd.ms-word.document.macroEnabled.main+xml"))
    result = convert(variant)
    assert result.markdown.startswith("# Plan")
    assert result.source_format == "docm" and result.source_path == variant


@pytest.mark.parametrize("name, parts", [
    ("x.xlsx", {"[Content_Types].xml": "<Types/>", "xl/workbook.bin": b"\x83\x01\0"}),
    ("x.docx", {"mimetype": "application/vnd.oasis.opendocument.text", "content.xml": "<a/>"})])
def test_a_type_the_app_does_not_read_under_another_name_is_refused_with_a_reason(tmp_path, name, parts):
    source = tmp_path / name
    with ZipFile(source, "w") as archive:
        for part, data in parts.items():
            archive.writestr(part, data)
    with pytest.raises(UnsupportedSource, match="not the type its extension says"):
        convert(source)


def test_strict_open_xml_workbook_converts(tmp_path):
    plain, strict = tmp_path / "x.xlsx", tmp_path / "strict.xlsx"
    workbook = Workbook()
    workbook.active.append(["Item", 7])
    workbook.save(plain)
    rewrite(plain, strict, lambda name, data: re.sub(
        rb"http://schemas\.openxmlformats\.org/(officeDocument|spreadsheetml)/2006/", rb"http://purl.oclc.org/ooxml/\1/", data))
    assert "| Item | 7 |" in convert(strict).markdown


def test_epub_follows_the_spine_and_embeds_pictures(tmp_path):
    source = tmp_path / "x.epub"
    picture = BytesIO()
    Image.new("RGB", (4, 4), "red").save(picture, "PNG")
    with ZipFile(source, "w") as archive:
        archive.writestr("META-INF/container.xml", '<container><rootfiles><rootfile full-path="OPS/book.opf"/></rootfiles></container>')
        archive.writestr("OPS/book.opf", """<package xmlns:dc="http://purl.org/dc/elements/1.1/"><metadata><dc:title>My Book</dc:title><dc:creator>Ada</dc:creator></metadata>
<manifest><item id="a" href="text/a.xhtml"/><item id="b" href="text/b.xhtml"/></manifest><spine><itemref idref="b"/><itemref idref="a"/></spine></package>""")
        archive.writestr("OPS/text/a.xhtml", '<html><head><title/></head><body><h2>Second</h2><img src="../img/p.png" alt="Dot"/></body></html>')
        archive.writestr("OPS/text/b.xhtml", '<html><body><h2>First</h2><p>See <a href="a.xhtml#x">later</a><script>alert(1)</script></p></body></html>')
        archive.writestr("OPS/img/p.png", picture.getvalue())
    markdown = convert(source).markdown
    assert markdown.startswith("# My Book") and "Ada" in markdown
    assert markdown.index("## First") < markdown.index("## Second") < markdown.index("![Dot](data:image/png;base64,")
    assert "See later" in markdown and "alert" not in markdown


def test_tsv_uses_tabs_even_when_commas_are_present(tmp_path):
    source = tmp_path / "x.tsv"
    source.write_text("name\tnote\nA\tx, y, z\n", encoding="utf-8")
    assert "| A | x, y, z |" in convert(source).markdown


@pytest.mark.parametrize("name, data, message", [
    ("a.docx", compound_file({"EncryptedPackage": b"x", "EncryptionInfo": b"y" * 5000}), "password-protected"),
    ("a.docx", compound_file({"EncryptedPackage": b"x", "EncryptionInfo": b'<keyEncryptor uri="keyEncryptor/certificate">' + b" " * 5000}),
     "locked to certain accounts"),
    ("a.pptx", compound_file({"EncryptedPackage": b"x", "\6DataSpaces/DataSpaceInfo/DRMEncryptedDataSpace": b"x"}), "locked to certain accounts"),
    ("a.doc", compound_file({"WordDocument": bytes(600), "\tDRMContent": b"x"}), "locked to certain accounts"),
    ("a.xlsx", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(64), "damaged or incomplete"),
    ("a.pptx", b"PK\x03\x04 cut short", "damaged or incomplete"),
    ("a.epub", b"not a zip", "damaged or incomplete"),
    ("a.pdf", b"%PDF-1.4 cut short", "damaged or incomplete"),
])
def test_unreadable_files_say_what_to_do(tmp_path, name, data, message):
    source = tmp_path / name
    source.write_bytes(data)
    with pytest.raises(UnsupportedSource, match=message):
        convert(source)


def test_a_stream_is_never_longer_than_its_file(tmp_path):
    """Ten sectors that go in a circle, and a length of 50 MB: two gigabytes would take the memory of the computer."""
    path, data = tmp_path / "a.xls", bytearray(compound_file({"Workbook": bytes(5120)}))
    struct.pack_into("<I", data, data.index("Workbook".encode("utf-16-le")) + 120, 50_000_000)
    struct.pack_into("<I", data, 512 * (struct.unpack_from("<I", data, 76)[0] + 1) + 4 * 9, 0)
    path.write_bytes(data)
    with open_compound_file(str(path)) as container:
        assert len(container.openstream("Workbook").read()) == len(data)


@pytest.mark.parametrize("name, data, kind", [
    ("a.xls", b"\xef\xbb\xbf\r\n<table border=1><tr><th>City</th><th>People</th></tr><tr><td>Medan</td><td>2,4</td></tr></table>", ".html"),
    ("a.xls", "City\tPeople\nMedan\t2,4\n".encode("utf-16"), ".tsv"),
    ("a.xls", b"City,People\nMedan,\"2,4\"\n", ".csv"),
    ("a.doc", b"PK", ".docx"),
])
def test_office_files_are_read_by_content_not_by_extension(tmp_path, name, data, kind):
    source = tmp_path / name
    if data == b"PK":
        document = Document()
        table = document.add_table(2, 2)
        for cell, text in zip([*table.rows[0].cells, *table.rows[1].cells], ("City", "People", "Medan", "2,4")):
            cell.text = text
        document.save(source)
    else:
        source.write_bytes(data)
    result = convert(source)
    assert "| City | People |\n| --- | --- |\n| Medan | 2,4 |" in result.markdown
    assert result.source_format == name[2:] and f"was read as {kind}" in result.warnings[0]


def test_embedded_files_convert_up_to_a_depth_and_name_what_is_missing(monkeypatch):
    from document_converter.converters import embedded_files
    from document_converter.core import progress
    options, steps = ConversionOptions(), []
    markdown, warnings = embedded_files.convert_embedded_file(b"a\tb\n1\t2\n", "Data.TSV", options)
    assert "| a | b |" in markdown and not warnings
    assert embedded_files.convert_embedded_file(b"MZ", "setup.exe", options) == ("", ("setup.exe: files of this type are not converted.",))
    assert "damaged" in embedded_files.convert_embedded_file(b"no zip", "x.docx", options)[1][0]
    monkeypatch.setattr(embedded_files, "nesting_depth", embedded_files.MAX_NESTING_DEPTH)
    assert "nested" in embedded_files.convert_embedded_file(b"a", "a.txt", options)[1][0]
    progress.listen(lambda done, total: steps.append((done, total)))
    try:
        progress.report(1, 3)
        with progress.inside_embedded_file():
            progress.report(7, 9)  # still working, but the outer file is at 1 of 3
        progress.report(2, 3)
    finally:
        progress.listen(None)
    assert steps == [(1, 3), (1, 3), (2, 3)]


@pytest.mark.parametrize("raw, number_format, shown", [
    ("0.23019999999999999", "General", "0.2302"),
    ("0.23019999999999999", "0.00%", "23.02%"),
    ("9007199254740993", "#,##0", "9,007,199,254,740,993"),
    ("-1200.5", '"Rp"#,##0', "-Rp1,200.5"),
    ("1200", "#,##0.00 [$€-407]", "1,200.00 €"),
    ("75", '0" kg"', "75 kg"),
    ("123", "00000", "00123"),
    ("5000000", '0.0,,"M"', "5.0M"),
    ("7", '_-* #,##0_-;-* #,##0_-', "7"),
    ("abc", "0%", "abc"),
])
def test_excel_numbers_keep_their_meaning_without_binary_noise(raw, number_format, shown):
    from document_converter.converters.cell_format import format_number
    assert format_number(raw, number_format) == shown


def test_xlsx_drops_empty_edges_but_names_the_start_cell(tmp_path):
    source = tmp_path / "x.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet["C5"], sheet["D5"], sheet["C6"], sheet["D6"] = "Item", "Share", "Rent", 0.25
    sheet["D6"].number_format = "0%"
    sheet["Z90"].number_format = "0%"  # formatted but empty
    workbook.save(source)
    assert "Table starts at cell C5.\n\n| Item | Share |\n| --- | --- |\n| Rent | 25% |\n" in convert(source).markdown


def test_strict_open_xml_word_document_converts(tmp_path):
    plain, strict = tmp_path / "x.docx", tmp_path / "strict.docx"
    document = Document()
    document.add_heading("Scope", 1)
    document.add_paragraph("Ready", style="List Bullet")
    document.save(plain)
    rewrite(plain, strict, lambda name, data: re.sub(
        rb"http://schemas\.openxmlformats\.org/(officeDocument|wordprocessingml|drawingml)/2006/", rb"http://purl.oclc.org/ooxml/\1/", data))
    assert convert(strict).markdown == convert(plain).markdown


def test_one_router_converts_several_files_of_a_packaged_type(tmp_path):
    router = ConverterRouter(options=ConversionOptions(metadata_mode="omit"))
    for text in ("First", "Second"):
        document = Document()
        document.add_paragraph(text)
        document.save(tmp_path / f"{text}.docx")
        assert text in router.convert(tmp_path / f"{text}.docx").markdown
