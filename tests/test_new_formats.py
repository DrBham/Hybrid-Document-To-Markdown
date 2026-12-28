"""Office variants, OpenDocument, EPUB and TSV, plus errors that tell the user what to do."""
import re
from io import BytesIO
from zipfile import ZipFile

import pytest
from compound_file import compound_file
from docx import Document
from openpyxl import Workbook
from PIL import Image

from document_converter.core.models import UnsupportedSource
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter

ODF = " ".join(f'xmlns:{prefix}="{uri}"' for prefix, uri in {
    **{name: f"urn:oasis:names:tc:opendocument:xmlns:{path}:1.0" for name, path in {
        "office": "office", "style": "style", "text": "text", "table": "table", "draw": "drawing",
        "presentation": "presentation", "fo": "xsl-fo-compatible", "svg": "svg-compatible"}.items()},
    "xlink": "http://www.w3.org/1999/xlink", "dc": "http://purl.org/dc/elements/1.1/"}.items())


def convert(path, **options):
    return ConverterRouter(options=ConversionOptions(metadata_mode="omit", **options)).convert(path)


def write_odf(path, body, styles="", parts=()):
    with ZipFile(path, "w") as archive:
        archive.writestr("content.xml", f"<office:document-content {ODF}><office:automatic-styles>{styles}"
                         f"</office:automatic-styles><office:body>{body}</office:body></office:document-content>")
        for name, data in parts:
            archive.writestr(name, data)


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


def test_a_workbook_in_the_binary_format_is_refused_with_a_reason(tmp_path):
    source = tmp_path / "x.xlsx"
    with ZipFile(source, "w") as archive:
        archive.writestr("[Content_Types].xml", "<Types/>")
        archive.writestr("xl/workbook.bin", b"\x83\x01\0")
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


def test_odt_keeps_structure_notes_comments_and_floating_text(tmp_path):
    source = tmp_path / "x.odt"
    picture = BytesIO()
    Image.new("RGB", (4, 4), "red").save(picture, "PNG")
    write_odf(source, """<office:text><text:h text:outline-level="2">Scope</text:h>
<text:p>Costs <text:span text:style-name="B">rose</text:span><text:s text:c="2"/>to &lt;b&gt;5<text:note text:id="n"><text:note-citation>1</text:note-citation><text:note-body><text:p>Audited</text:p></text:note-body></text:note><office:annotation><dc:creator>Rina</dc:creator><text:p>Check this</text:p></office:annotation></text:p>
<text:list text:style-name="L"><text:list-item><text:p>One</text:p><text:list><text:list-item><text:p>Inner</text:p></text:list-item></text:list></text:list-item><text:list-item><text:p>Two</text:p></text:list-item></text:list>
<text:p><draw:g><draw:frame><draw:text-box><text:p>In a box</text:p></draw:text-box></draw:frame></draw:g></text:p>
<text:p><draw:frame><draw:image xlink:href="Pictures/a.png"/><svg:desc>Red dot</svg:desc></draw:frame></text:p>
<table:table><table:table-row><table:table-cell><text:p>A</text:p></table:table-cell><table:table-cell><text:p>B</text:p></table:table-cell></table:table-row><table:table-row><table:table-cell><text:p>1</text:p></table:table-cell><table:table-cell/></table:table-row></table:table>
</office:text>""", """<style:style style:name="B" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>
<text:list-style style:name="L"><text:list-level-style-number text:level="1" style:num-format="1"/><text:list-level-style-bullet text:level="2"/></text:list-style>""",
              [("Pictures/a.png", picture.getvalue())])
    markdown = convert(source).markdown
    assert "## Scope" in markdown
    assert r'Costs **rose** to \<b>5<sup><a href="#footnote-1" id="footnote-ref-1">[1]</a></sup>' in re.sub(" +", " ", markdown)
    assert '<li id="footnote-1"> Audited ' in markdown and "- (Rina): Check this" in markdown
    assert re.search(r"1\. One\n\s+[*+-] Inner\n2\. Two", markdown)
    assert "In a box" in markdown and "![Red dot](data:image/png;base64," in markdown
    assert "| A | B |\n| --- | --- |\n| 1 |  |" in markdown


def test_ods_shows_formulas_and_does_not_expand_padding(tmp_path):
    source = tmp_path / "x.ods"
    write_odf(source, """<office:spreadsheet><table:table table:name="Budget"><table:table-row>
<table:table-cell office:value-type="float" office:value="2"><text:p>2</text:p></table:table-cell>
<table:table-cell table:number-columns-repeated="2" office:value-type="string"><text:p>x</text:p></table:table-cell>
<table:table-cell table:formula="of:=SUM([.A1:.A1])*3" office:value="6"><text:p>6</text:p></table:table-cell>
<table:table-cell table:number-columns-repeated="16000"/></table:table-row>
<table:table-row table:number-rows-repeated="1048575"><table:table-cell table:number-columns-repeated="16004"/></table:table-row>
</table:table><table:table table:name="Secret" table:style-name="H"><table:table-row><table:table-cell><text:p>hidden</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet>""",
              """<style:style style:name="H" style:family="table"><style:table-properties table:display="false"/></style:style>""")
    result = convert(source)
    assert "## Budget" in result.markdown and "| 6 |" in result.markdown and "- D1: `=SUM(A1:A1)*3`" in result.markdown
    assert result.markdown.count("|") < 12
    assert "hidden" not in result.markdown and "Hidden worksheet skipped: Secret" in result.warnings


def test_odp_slides_have_titles_and_notes(tmp_path):
    source = tmp_path / "x.odp"
    write_odf(source, """<office:presentation><draw:page><draw:frame presentation:class="title"><draw:text-box><text:p>Results</text:p></draw:text-box></draw:frame>
<draw:frame><draw:text-box><text:p>Up 4%</text:p></draw:text-box></draw:frame>
<presentation:notes><draw:frame presentation:class="notes"><draw:text-box><text:p>Say thanks</text:p></draw:text-box></draw:frame></presentation:notes></draw:page></office:presentation>""")
    markdown = convert(source).markdown
    assert markdown.index("<!-- Slide number: 1 -->\n\n# Results") < markdown.index("Up 4%") < markdown.index("### Notes:") < markdown.index("Say thanks")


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
    ("a.xlsx", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(64), "damaged or incomplete"),
    ("a.pptx", b"PK\x03\x04 cut short", "damaged or incomplete"),
    ("a.odt", b"not a zip", "damaged or incomplete"),
    ("a.pdf", b"%PDF-1.4 cut short", "damaged or incomplete"),
])
def test_unreadable_files_say_what_to_do(tmp_path, name, data, message):
    source = tmp_path / name
    source.write_bytes(data)
    with pytest.raises(UnsupportedSource, match=message):
        convert(source)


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
    from document_converter.converters import embedded
    from document_converter.core import progress
    options, steps = ConversionOptions(), []
    markdown, warnings = embedded.part_markdown(b"a\tb\n1\t2\n", "Data.TSV", options)
    assert "| a | b |" in markdown and not warnings
    assert embedded.part_markdown(b"MZ", "setup.exe", options) == ("", ("setup.exe: files of this type are not converted.",))
    assert "damaged" in embedded.part_markdown(b"no zip", "x.docx", options)[1][0]
    monkeypatch.setattr(embedded, "_depth", embedded.MAX_DEPTH)
    assert "nested" in embedded.part_markdown(b"a", "a.txt", options)[1][0]
    progress.listen(lambda done, total: steps.append((done, total)))
    try:
        progress.report(1, 3)
        with progress.inside_a_part():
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
    from document_converter.converters.cell_format import number_text
    assert number_text(raw, number_format) == shown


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
        write_odf(tmp_path / f"{text}.odt", f"<office:text><text:p>{text}</text:p></office:text>")
        assert text in router.convert(tmp_path / f"{text}.odt").markdown
