"""Regressions for the 2026-11-29 stress test: spacing, scripts, columns, encodings, hidden content."""
import re

import pytest
from docx import Document
from openpyxl import Workbook
from pptx import Presentation
from pptx.util import Inches

from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter
from tools.benchmark_files import make_pdf


def convert(path, **options):
    return ConverterRouter(options=ConversionOptions(**options)).convert(path)


def test_pdf_keeps_spaces_narrower_than_three_points(tmp_path):
    source = tmp_path / "tight.pdf"
    make_pdf(source, ["BT /F1 10 Tf 40 700 Td [(present) -220 (a) -220 (residual) -220 (framework)] TJ ET"])
    assert "present a residual framework" in convert(source, pdf_mode="text").markdown


def test_pdf_three_columns_read_left_to_right(tmp_path):
    commands = [
        f"BT /F1 12 Tf {x} {700 - row * 14} Td (column{column} row{row} text) Tj ET"
        for column, x in ((1, 40), (2, 230), (3, 420)) for row in range(12)
    ]
    source = tmp_path / "three.pdf"
    make_pdf(source, ["\n".join(commands)])
    found = re.findall(r"column(\d) row(\d+)", convert(source, pdf_mode="text").markdown)
    assert found == [(str(column), str(row)) for column in (1, 2, 3) for row in range(12)]


def test_pdf_sideways_page_reads_line_by_line(tmp_path):
    source = tmp_path / "rotated.pdf"
    make_pdf(source, ["BT /F1 12 Tf 100 700 Td (First rotated line) Tj ET\n"
                      "BT /F1 12 Tf 100 680 Td (Second line) Tj ET"])
    data = source.read_bytes().replace(b"/MediaBox [0 0 600 800]", b"/MediaBox [0 0 600 800] /Rotate 90")
    # Keep the cross-reference offsets valid after inserting the rotation entry.
    start = data.index(b"xref")
    body, offsets = data[:start], [m.start() for m in re.finditer(rb"(?m)^\d+ 0 obj", data[:start])]
    xref = f"xref\n0 {len(offsets) + 1}\n0000000000 65535 f \n" + "".join(f"{o:010d} 00000 n \n" for o in offsets)
    source.write_bytes(body + xref.encode() + f"trailer << /Size {len(offsets) + 1} /Root 1 0 R >>\nstartxref\n{len(body)}\n%%EOF".encode())
    result = convert(source, pdf_mode="text")
    assert result.markdown.index("First rotated line") < result.markdown.index("Second line")
    assert any("Rotated" in warning for warning in result.warnings)


def test_superscript_and_subscript_survive_docx_pptx_and_html(tmp_path):
    document = Document()
    paragraph = document.add_paragraph("x")
    paragraph.add_run("2").font.superscript = True
    paragraph.add_run(" H")
    paragraph.add_run("2").font.subscript = True
    paragraph.add_run("O")
    docx = tmp_path / "scripts.docx"
    document.save(docx)

    deck = Presentation()
    box = deck.slides.add_slide(deck.slide_layouts[6]).shapes.add_textbox(0, 0, Inches(3), Inches(1))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = "m"
    exponent = box.text_frame.paragraphs[0].add_run()
    exponent.text = "3"
    exponent._r.get_or_add_rPr().set("baseline", "30000")
    pptx = tmp_path / "scripts.pptx"
    deck.save(pptx)

    html = tmp_path / "scripts.html"
    html.write_text("<p>E = mc<sup>2</sup> and CO<sub>2</sub></p>", encoding="utf-8")

    assert "x<sup>2</sup> H<sub>2</sub>O" in convert(docx).markdown
    assert "m<sup>3</sup>" in convert(pptx).markdown
    assert "mc<sup>2</sup> and CO<sub>2</sub>" in convert(html).markdown


@pytest.mark.parametrize("encoding", ["cp1252", "utf-16", "cp932"])
def test_gui_profile_reads_non_utf8_text_and_warns(tmp_path, encoding):
    text = "名前,住所\n佐藤,東京\n大阪,京都\n" if encoding == "cp932" else "name,note\nAni,“naik” 5€ café\n"
    source = tmp_path / "data.csv"
    source.write_bytes(text.encode(encoding))
    result = convert(source, encoding="auto")
    assert text.splitlines()[-1].split(",")[1] in result.markdown
    assert any("UTF" in warning for warning in result.warnings)


def test_hidden_sheet_rows_and_columns_are_skipped_unless_requested(tmp_path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["shown", "SECRETCOLUMN"])
    sheet.append(["SECRETROW", "x"])
    sheet.column_dimensions["B"].hidden = True
    sheet.row_dimensions[2].hidden = True
    hidden = workbook.create_sheet("Private")
    hidden["A1"] = "SECRETSHEET"
    hidden.sheet_state = "hidden"
    source = tmp_path / "hidden.xlsx"
    workbook.save(source)
    result = convert(source, metadata_mode="omit")
    assert "shown" in result.markdown and "SECRET" not in result.markdown
    assert any("Hidden worksheet" in warning for warning in result.warnings)
    full = convert(source, metadata_mode="omit", include_hidden=True).markdown
    assert all(value in full for value in ("SECRETCOLUMN", "SECRETROW", "SECRETSHEET"))


def test_hidden_slide_word_text_and_html_elements_are_skipped(tmp_path):
    deck = Presentation()
    for text, show in (("public slide", None), ("SECRETSLIDE", "0")):
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        slide.shapes.add_textbox(0, 0, Inches(3), Inches(1)).text_frame.text = text
        if show:
            slide._element.set("show", show)
    pptx = tmp_path / "hidden.pptx"
    deck.save(pptx)

    document = Document()
    paragraph = document.add_paragraph("visible ")
    paragraph.add_run("SECRETWORD").font.hidden = True
    docx = tmp_path / "hidden.docx"
    document.save(docx)

    html = tmp_path / "hidden.html"
    html.write_text('<p>visible</p><p hidden>SECRET1</p><div style="display: none">SECRET2</div>', encoding="utf-8")

    for source in (pptx, docx, html):
        result = convert(source)
        assert "SECRET" not in result.markdown, source.name
        assert any("Hidden" in warning for warning in result.warnings), source.name
        assert "SECRET" in convert(source, include_hidden=True).markdown, source.name


def test_pdf_glyphs_without_unicode_are_reported(tmp_path):
    source = tmp_path / "cid.pdf"
    make_pdf(source, ["BT /F1 12 Tf 72 700 Td <00410042> Tj ET"])
    # Identity-H CID font with no ToUnicode map: pdfminer can only emit (cid:N).
    source.write_bytes(source.read_bytes().replace(
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        b"<< /Type /Font /Subtype /Type0 /BaseFont /X /Encoding /Identity-H /DescendantFonts "
        b"[<< /Type /Font /Subtype /CIDFontType2 /BaseFont /X /CIDSystemInfo "
        b"<< /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> >>] >>"))
    result = ConverterRouter().convert(source)
    assert "(cid:65)" in result.markdown
    assert any(warning.startswith("2 PDF character(s) have no Unicode") for warning in result.warnings)
