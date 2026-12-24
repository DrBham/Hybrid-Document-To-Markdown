import base64
import json
import os
import re
import socket
from zipfile import ZipFile

import pytest
from openpyxl import Workbook
from PIL import Image

from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter
from document_converter.core.serialization import fenced
from document_converter.services.asset_package import AssetPackageExporter
from document_converter.services.markdown_exporter import MarkdownExporter
from document_converter.services.batch_converter import BatchConverter
from document_converter.embedded_media.extractor import DocumentImageExtractor


@pytest.mark.parametrize("text", ["", "\t  \r\nline  \n\n\n", "日本語 — α\n", "```python\npass\n```", "  "])
def test_txt_exact_content(tmp_path, text):
    source = tmp_path / "source.txt"
    source.write_bytes(text.encode("utf-8"))
    assert ConverterRouter().convert(source).markdown == text


@pytest.mark.parametrize("extension,text", [
    ("json", '{"n":1.2300,"large":9007199254740993,"text":"````"}'),
    ("xml", '<!DOCTYPE root [<!ENTITY ext SYSTEM "file:///private">]><root>&ext;</root>'),
])
def test_structured_data_fence_preserves_source_without_entity_resolution(tmp_path, extension, text):
    source = tmp_path / f"source.{extension}"
    source.write_text(text, encoding="utf-8")
    markdown = ConverterRouter().convert(source).markdown
    assert markdown == fenced(text, extension)
    assert markdown.splitlines()[0].startswith("`" * (5 if extension == "json" else 3))


def test_csv_preserves_original_and_multiline(tmp_path):
    source = tmp_path / "source.csv"
    original = 'id;note\r\n00123;"a|b\nnext"\r\n'
    source.write_bytes(original.encode())
    result = ConverterRouter().convert(source)
    assert "| 00123 | a\\|b<br>next |" in result.markdown
    assert original in result.markdown


def test_xlsx_preserves_cells_formula_merge_and_sheet_order(tmp_path):
    source = tmp_path / "source.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "First"
    sheet.append(["id", "amount", "formula"])
    sheet.append(["00123", "9007199254740993", "=1+2"])
    sheet.merge_cells("A4:B4")
    workbook.create_sheet("Second").append(["data"])
    workbook.save(source)
    result = ConverterRouter().convert(source)
    assert "| 00123 | 9007199254740993 | =1+2 |" in result.markdown
    records = json.loads(re.search(r"```json\n(.*?)\n```", result.markdown, re.S).group(1))
    assert records["merged_ranges"] == ["A4:B4"]
    formula = next(c for c in records["cells"] if c["cell"] == "C2")
    assert formula["value"] == "=1+2" and formula["cached_value"] is None
    assert result.markdown.index("## First") < result.markdown.index("## Second")
    assert result.warnings


def test_atomic_replace_failure_retains_original_and_cleans_temp(tmp_path, monkeypatch):
    target = tmp_path / "result.md"
    target.write_text("original", encoding="utf-8")
    def fail(*args):
        raise OSError("simulated replace failure")
    monkeypatch.setattr(os, "replace", fail)
    with pytest.raises(OSError):
        MarkdownExporter().export("replacement", target, overwrite=True)
    assert target.read_text() == "original"
    assert list(tmp_path.iterdir()) == [target]


def test_atomic_publish_race_preserves_other_writer(tmp_path, monkeypatch):
    target = tmp_path / "result.md"
    def race(source, destination):
        destination.write_text("other writer")
        raise FileExistsError(destination)
    monkeypatch.setattr(os, "rename" if os.name == "nt" else "link", race)
    with pytest.raises(FileExistsError):
        MarkdownExporter().export("new", target)
    assert target.read_text() == "other writer"
    assert list(tmp_path.iterdir()) == [target]


def test_zip_asset_package_roundtrip_deduplicates(tmp_path):
    data = b"original bytes"
    uri = "data:image/png;base64," + base64.b64encode(data).decode()
    target = tmp_path / "package.zip"
    AssetPackageExporter().export(f"![one]({uri})\n![two]({uri})", target)
    with ZipFile(target) as archive:
        assets = [name for name in archive.namelist() if name.startswith("assets/")]
        assert len(assets) == 1
        assert archive.read(assets[0]) == data
        assert archive.read("document.md").decode().count(assets[0]) == 2
    with pytest.raises(FileExistsError):
        AssetPackageExporter().export("new", target)


def test_archive_budget_prevents_parser_invocation(tmp_path):
    source = tmp_path / "source.docx"
    with ZipFile(source, "w") as archive:
        archive.writestr("word/document.xml", "x" * 200)
    with pytest.raises(ValueError, match="more data than the app allows"):
        ConverterRouter(options=ConversionOptions(max_uncompressed_bytes=100)).convert(source)


def test_output_budget_rejects_without_truncation(tmp_path):
    source = tmp_path / "source.txt"
    source.write_text("1234567890")
    with pytest.raises(ValueError, match="larger than the app allows"):
        ConverterRouter(options=ConversionOptions(max_output_bytes=5)).convert(source)


def test_html_pre_and_local_image_work_without_network(tmp_path, monkeypatch):
    def blocked(*args, **kwargs):
        raise AssertionError("network forbidden")
    monkeypatch.setattr(socket.socket, "connect", blocked)
    image = tmp_path / "chart.png"
    Image.new("RGB", (8, 8), "red").save(image)
    source = tmp_path / "source.html"
    source.write_bytes(b'<h1>Title</h1><pre>  x  \n\n\n y</pre><img src="chart.png"><script>alert(1)</script>')
    result = ConverterRouter().convert(source)
    assert "  x  \n\n\n y" in result.markdown
    assert "alert" not in result.markdown
    payload = re.search(r"data:image/png;base64,([A-Za-z0-9+/=]+)", result.markdown)
    assert payload and base64.b64decode(payload.group(1)) == image.read_bytes()


def test_html_blocks_asset_outside_document_root(tmp_path):
    image = tmp_path / "private.png"
    Image.new("RGB", (8, 8)).save(image)
    folder = tmp_path / "public"
    folder.mkdir()
    source = folder / "source.html"
    source.write_text('<img src="../private.png">')
    result = ConverterRouter().convert(source)
    assert "base64" not in result.markdown
    assert result.warnings


@pytest.mark.parametrize("mode", ["pages", "images", "text"])
def test_pdf_modes(tmp_path, mode):
    source = tmp_path / "source.pdf"
    Image.new("RGB", (16, 12), "red").save(source, format="PDF")
    result = ConverterRouter(options=ConversionOptions(pdf_mode=mode)).convert(source)
    assert ("data:image/" in result.markdown) == (mode != "text")
    assert any("No text was found" in warning for warning in result.warnings)


def test_pdf_pixel_budget(tmp_path):
    source = tmp_path / "source.pdf"
    Image.new("RGB", (16, 12)).save(source, format="PDF")
    for mode in ("pages", "images"):
        extractor = DocumentImageExtractor(options=ConversionOptions(max_page_pixels=10, pdf_mode=mode))
        assert extractor.extract(source, tmp_path / mode) == ()
        assert "max_page_pixels" in extractor.warnings[0]


def test_pdf_oversized_image_keeps_text(tmp_path):
    from tools.q5_corpus import make_pdf
    source = tmp_path / "source.pdf"
    make_pdf(source, ["BT /F1 12 Tf 72 700 Td (Kept text) Tj ET"])
    Image.new("RGB", (16, 12)).save(tmp_path / "image.pdf", format="PDF")
    options = ConversionOptions(pdf_mode="images", max_page_pixels=10)
    result = ConverterRouter(options=options).convert(source)
    assert "Kept text" in result.markdown
    image_only = ConverterRouter(options=options).convert(tmp_path / "image.pdf")
    assert "data:image/" in image_only.markdown  # a page that is one picture is drawn smaller
    assert len(image_only.markdown) < 2000


def test_cancel_remaining_files_and_restart(tmp_path):
    first, second = tmp_path / "first.txt", tmp_path / "second.txt"
    first.write_text("first")
    second.write_text("second")
    batch = BatchConverter()
    batch.cancel()
    assert len(batch.convert([first, second]).failed) == 2
    batch.reset_cancellation()
    assert len(batch.convert([first, second]).successful) == 2


def test_docx_semantic_order_and_media_provenance(tmp_path):
    from docx import Document
    source = tmp_path / "source.docx"
    image = tmp_path / "chart.png"
    Image.new("RGB", (8, 8), "blue").save(image)
    document = Document()
    document.add_heading("Overview", 1)
    document.add_paragraph("Paragraph before table")
    table = document.add_table(rows=2, cols=2)
    for cell, text in zip([c for r in table.rows for c in r.cells], ["ID", "Value", "00123", "1.2300"]):
        cell.text = text
    document.add_paragraph("Paragraph after table")
    document.add_picture(str(image))
    document.save(source)
    result = ConverterRouter().convert(source)
    assert result.markdown.index("# Overview") < result.markdown.index("Paragraph before table") < result.markdown.index("00123") < result.markdown.index("Paragraph after table")
    assert "word/document.xml" in result.markdown


def test_pptx_slide_order_table_and_notes(tmp_path):
    from pptx import Presentation
    from pptx.util import Inches
    source = tmp_path / "source.pptx"
    presentation = Presentation()
    for title in ["First slide", "Second slide"]:
        slide = presentation.slides.add_slide(presentation.slide_layouts[5])
        slide.shapes.title.text = title
    first = presentation.slides[0]
    first.notes_slide.notes_text_frame.text = "Speaker instruction"
    table = first.shapes.add_table(2, 2, Inches(1), Inches(2), Inches(5), Inches(1)).table
    for cell, text in zip([c for r in table.rows for c in r.cells], ["ID", "Value", "00123", "1.2300"]):
        cell.text = text
    presentation.save(source)
    result = ConverterRouter().convert(source)
    assert result.markdown.index("First slide") < result.markdown.index("00123") < result.markdown.index("Second slide")
    assert "Speaker instruction" in result.markdown


def test_workbook_cached_view_keeps_formula_metadata(tmp_path):
    source = tmp_path / "source.xlsx"
    workbook = Workbook()
    workbook.active.title = "Chosen"
    workbook.active.append(["=1+2"])
    workbook.create_sheet("Excluded").append(["private sheet value"])
    workbook.save(source)
    result = ConverterRouter(options=ConversionOptions(spreadsheet_view="cached", sheets=("Chosen",))).convert(source)
    assert "[cache unavailable]" in result.markdown
    assert "=1+2" in result.markdown
    assert "private sheet value" not in result.markdown


def test_pdf_page_budget_before_text_parser(tmp_path):
    source = tmp_path / "source.pdf"
    first = Image.new("RGB", (8, 8))
    first.save(source, format="PDF", save_all=True, append_images=[Image.new("RGB", (8, 8))])
    with pytest.raises(ValueError, match="more than 1 pages"):
        ConverterRouter(options=ConversionOptions(max_pdf_pages=1)).convert(source)


def test_invalid_encoding_fails_without_dropping_bytes(tmp_path):
    source = tmp_path / "source.txt"
    source.write_bytes(b"caf\xe9")
    with pytest.raises(UnicodeDecodeError):
        ConverterRouter().convert(source)
    assert ConverterRouter(options=ConversionOptions(encoding="cp1252")).convert(source).markdown == "caf\xe9"


def test_auto_encoding_falls_back_to_latin1_but_rejects_binary(monkeypatch):
    import charset_normalizer
    from document_converter.core.encoding import decode_text

    class NoGuess:
        def best(self):
            return None

    monkeypatch.setattr(charset_normalizer, "from_bytes", lambda data: NoGuess())
    # 0x81 has no cp1252 mapping; with no guess the text must still decode.
    text, warning = decode_text(b"caf\xe9 \x81 " + b"plain words " * 40, "auto")
    assert "plain words" in text and "latin-1" in warning
    with pytest.raises(ValueError, match="binary"):
        decode_text(bytes(range(256)) * 4, "auto")


def test_sparse_worksheet_lists_cells_instead_of_failing(tmp_path):
    source = tmp_path / "sparse.xlsx"
    workbook = Workbook()
    workbook.active["A1"], workbook.active["B1"], workbook.active["XFD1"] = "start", "next", "corner"
    for row in range(2, 40):
        workbook.active.cell(row, row, "diagonal")
    workbook.save(source)
    result = ConverterRouter(options=ConversionOptions(max_cells=500)).convert(source)
    assert "| XFD1 | corner |" in result.markdown
    assert any("sparse" in warning for warning in result.warnings)


def test_text_with_unclosed_fence_is_kept_and_flagged(tmp_path):
    source = tmp_path / "notes.txt"
    source.write_bytes(b"# kept\n```\nunclosed\n")
    result = ConverterRouter().convert(source)
    assert result.markdown == "# kept\n```\nunclosed\n"
    assert any("unclosed" in warning for warning in result.warnings)
    source.write_bytes(b"```\nclosed\n```\n")
    assert not ConverterRouter().convert(source).warnings


@pytest.mark.parametrize("label, data, expected", [
    ("iso-8859-1", "Caf\xe9 \u2019".encode("cp1252"), "Café ’"),
    ("shift_jis", "東京".encode("shift_jis"), "東京"),
])
def test_html_meta_charset_is_honoured(tmp_path, label, data, expected):
    source = tmp_path / "page.html"
    source.write_bytes(f'<html><head><meta charset="{label}"></head><body><p>'.encode() + data + b"</p></body></html>")
    result = ConverterRouter().convert(source)
    assert expected in result.markdown
    assert not any("not UTF-8" in warning for warning in result.warnings)


def _pdf(path, page_extra, image_dict, image_data, contents):
    """Write a one-page PDF with one image XObject and a Helvetica text font."""
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        b"<< /Type /Page /Parent 2 0 R " + page_extra + b" /Resources << /XObject << /Im1 4 0 R >> "
        b"/Font << /F1 6 0 R >> >> /Contents 5 0 R >>",
        image_dict + b" /Length " + str(len(image_data)).encode() + b" >>\nstream\n" + image_data + b"\nendstream",
        b"<< /Length " + str(len(contents)).encode() + b" >>\nstream\n" + contents + b"\nendstream",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    ]
    content, offsets = bytearray(b"%PDF-1.7\n"), []
    for index, obj in enumerate(objects, 1):
        offsets.append(len(content))
        content.extend(f"{index} 0 obj\n".encode() + obj + b"\nendobj\n")
    xref = len(content)
    content.extend(f"xref\n0 {len(objects) + 1}\n0000000000 65535 f \n".encode())
    content.extend(b"".join(f"{offset:010d} 00000 n \n".encode() for offset in offsets))
    content.extend(f"trailer << /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF".encode())
    path.write_bytes(bytes(content))


DRAW = b"BT /F1 12 Tf 72 700 Td (Kept text) Tj ET q 20 0 0 20 72 600 cm /Im1 Do Q"


def test_pdf_jpeg2000_image_is_skipped_before_decoding(tmp_path):
    source = tmp_path / "jpx.pdf"
    _pdf(source, b"/MediaBox [0 0 300 800]",
         b"<< /Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceRGB "
         b"/BitsPerComponent 8 /Filter /JPXDecode", b"not really jpeg 2000", DRAW)
    result = ConverterRouter(options=ConversionOptions(pdf_mode="images")).convert(source)
    assert "Kept text" in result.markdown
    assert any("JPEG 2000" in warning for warning in result.warnings)


def test_pdf_cmyk_image_is_rendered_as_rgb(tmp_path):
    source = tmp_path / "cmyk.pdf"
    _pdf(source, b"/MediaBox [0 0 300 800]",
         b"<< /Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceCMYK "
         b"/BitsPerComponent 8", bytes([0, 255, 255, 0] * 4), DRAW)
    result = ConverterRouter(options=ConversionOptions(pdf_mode="images")).convert(source)
    assert "data:image/png" in result.markdown
    assert not any("left out" in warning for warning in result.warnings)


def test_pdf_layout_failure_falls_back_to_plain_text(tmp_path):
    source = tmp_path / "no-mediabox.pdf"
    _pdf(source, b"",
         b"<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray "
         b"/BitsPerComponent 8", b"\x80", DRAW)
    result = ConverterRouter(options=ConversionOptions(pdf_mode="text")).convert(source)
    assert "Kept text" in result.markdown
    assert any("layout analysis failed" in warning for warning in result.warnings)


def test_html_preserved_table_drops_script_markup(tmp_path):
    source = tmp_path / "x.html"
    source.write_text('<table><tr><td colspan=2 onmouseover="alert(1)"><img src=x onerror="alert(2)">'
                      '<a href=" JavaScript:alert(3)">j</a><img src="data:text/html,x"><svg onload=alert(4)>s</svg>'
                      '<form action="https://evil.example"><input name=p><button>Go</button></form></td></tr></table>'
                      '<p>a &lt;script&gt;alert(5)&lt;/script&gt; and 1 &lt; 2</p>', encoding="utf-8")
    markdown = ConverterRouter().convert(source).markdown
    assert re.search(r"\bon\w+=|javascript:|data:text|(?<!\\)<(?:svg|form|input|script)", markdown, re.I) is None
    assert "colspan" in markdown and "Go" in markdown and "1 < 2" in markdown
    assert r"\<script>" in markdown


def test_docx_text_that_looks_like_html_stays_literal(tmp_path):
    from docx import Document
    source = tmp_path / "x.docx"
    document = Document()
    document.add_paragraph("<img src=x onerror=alert(1)> and 1 < 2")
    document.save(source)
    markdown = ConverterRouter().convert(source).markdown
    assert r"\<img src=x onerror=alert(1)> and 1 < 2" in markdown


def test_pptx_text_that_looks_like_html_stays_literal(tmp_path):
    from pptx import Presentation
    source = tmp_path / "x.pptx"
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[1])
    slide.shapes.title.text = "<img src=x onerror=alert(1)>"
    slide.placeholders[1].text = "<script>alert(2)</script> and 1 < 2"
    slide.notes_slide.notes_text_frame.text = "<svg onload=alert(3)>"
    deck.save(source)
    markdown = ConverterRouter().convert(source).markdown
    assert r"# \<img src=x onerror=alert(1)>" in markdown
    assert r"\<script>alert(2)\</script> and 1 < 2" in markdown
    assert r"\<svg onload=alert(3)>" in markdown


def test_pdf_text_that_looks_like_html_stays_literal(tmp_path):
    from tools.q5_corpus import make_pdf
    source = tmp_path / "x.pdf"
    make_pdf(source, [r"BT /F1 12 Tf 50 700 Td (<img src=x onerror=alert\(1\)> and 1 < 2) Tj ET"])
    markdown = ConverterRouter().convert(source).markdown
    assert r"\<img src=x onerror=alert(1)> and 1 < 2" in markdown


def test_html_image_alt_cannot_carry_markup(tmp_path):
    source = tmp_path / "x.html"
    source.write_text('<img alt="<img src=x onerror=alert(1)>" src="https://example.com/a.png">', encoding="utf-8")
    assert r"[Picture: \<img src=x onerror=alert(1)>]" in ConverterRouter().convert(source).markdown


@pytest.mark.parametrize("text,expected", [
    ("hi <script>alert(1)</script> and 1 < 2\n", "hi \\<script>alert(1)\\</script> and 1 < 2\n"),
    ("```html\n<div>kept</div>\n```\n<b>x</b>", "```html\n<div>kept</div>\n```\n\\<b>x\\</b>"),
    # A fence inside a list item closes when the item ends, so it is not trusted.
    ("- a\n\n  ```\n<script>x</script>\n", "- a\n\n  ```\n\\<script>x\\</script>\n"),
    # Backticks in a backtick info string mean it is not a fence at all.
    ("```a`b\n<img onerror=x>\n", "```a`b\n\\<img onerror=x>\n"),
    ("x\u2028```\n<img onerror=x>\r<!-- c -->", "x\u2028```\n\\<img onerror=x>\r\\<!-- c -->"),
])
def test_txt_tags_are_escaped_outside_fenced_code(tmp_path, text, expected):
    source = tmp_path / "source.txt"
    source.write_bytes(text.encode("utf-8"))
    result = ConverterRouter().convert(source)
    assert result.markdown == expected
    assert any("escaped" in warning for warning in result.warnings)
