"""Content that lives outside the main text flow must reach the Markdown, or be named in a warning."""
import io

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment

from document_converter.converters.layout_pdf import _logical_text
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter
from tools.q5_corpus import make_pdf


def convert(path, **options):
    return ConverterRouter(options=ConversionOptions(pdf_mode="text", metadata_mode="omit", **options)).convert(path)


def write_pdf(path, content, annots=()):
    """One-page PDF with optional raw annotation dictionaries."""
    objects = [
        "<< /Type /Catalog /Pages 2 0 R >>",
        "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 5 0 R >> >> "
        "/Contents 4 0 R /Annots [" + " ".join(f"{6 + i} 0 R" for i in range(len(annots))) + "] >>",
        f"<< /Length {len(content)} >>\nstream\n{content}\nendstream",
        "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        *annots,
    ]
    data, offsets = bytearray(b"%PDF-1.4\n"), []
    for number, body in enumerate(objects, 1):
        offsets.append(len(data))
        data += f"{number} 0 obj\n{body}\nendobj\n".encode("latin-1")
    xref = len(data)
    data += f"xref\n0 {len(objects) + 1}\n0000000000 65535 f \n".encode()
    data += "".join(f"{offset:010d} 00000 n \n" for offset in offsets).encode()
    data += f"trailer << /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF".encode()
    path.write_bytes(data)


def test_pdf_sideways_margin_label_reads_forward(tmp_path):
    source = tmp_path / "x.pdf"
    make_pdf(source, ["BT /F1 12 Tf 50 700 Td (Body text stays upright here.) Tj ET\n"
                      "BT /F1 11 Tf 0 1 -1 0 560 300 Tm (arXiv:1706.03762v7) Tj ET"])
    markdown = convert(source).markdown
    assert "Body text stays upright here." in markdown
    assert "arXiv:1706.03762v7" in markdown


def test_pdf_links_form_values_and_comments_are_listed(tmp_path):
    source = tmp_path / "x.pdf"
    write_pdf(source, "BT /F1 12 Tf 50 700 Td (Read the guide) Tj ET", [
        "<< /Type /Annot /Subtype /Link /Rect [45 690 200 715] /A << /S /URI /URI (https://example.com/guide) >> >>",
        "<< /Type /Annot /Subtype /Link /Rect [45 600 200 615] /A << /S /URI /URI (javascript:alert\\(1\\)) >> >>",
        "<< /Type /Annot /Subtype /Widget /FT /Tx /T (Full name) /V (Ada Lovelace) /Rect [50 500 250 520] >>",
        "<< /Type /Annot /Subtype /Widget /FT /Btn /T (Agree) /V /Off /Rect [50 450 60 460] >>",
        "<< /Type /Annot /Subtype /Text /T (Reviewer) /Contents (<b>Check</b> this) /Rect [400 700 420 720] >>",
    ])
    result = convert(source)
    assert "- [Read the guide](<https://example.com/guide>)" in result.markdown
    assert "javascript" not in result.markdown
    assert "- Full name: Ada Lovelace" in result.markdown
    assert "Agree" not in result.markdown  # unchecked box: nothing was filled in
    assert r"- Reviewer: \<b>Check\</b> this" in result.markdown
    assert any("listed after each page" in warning for warning in result.warnings)


def test_pdf_annotation_without_rect_does_not_fail_the_file(tmp_path):
    source = tmp_path / "x.pdf"
    write_pdf(source, "BT /F1 12 Tf 50 700 Td (Still converted) Tj ET",
              ["<< /Type /Annot /Subtype /Text /Contents (no rectangle) >>"])
    result = convert(source)
    assert "Still converted" in result.markdown
    assert any("malformed" in warning for warning in result.warnings)


def test_pdf_right_to_left_lines_are_read_in_logical_order():
    # pdfminer's visual order with Arabic presentation forms, as pdf.js's arabic test file gives it.
    assert _logical_text(".ﺐﻴﺣﺮﺗ ﺔﻤﻠﻜﻛ") == "ككلمة ترحيب."
    assert _logical_text("2026 ﻡﺎﻋ") == "عام 2026"
    assert _logical_text("plain left to right") == "plain left to right"


def test_xlsx_links_comments_and_chart_titles_are_kept(tmp_path):
    source = tmp_path / "x.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet["A1"], sheet["B1"] = "Item", 3
    sheet["A2"] = "Docs"
    sheet["A2"].hyperlink = "https://example.com/docs"
    sheet["A3"] = "Total"
    sheet["A3"].comment = Comment("Checked by audit", "Rina")
    chart = BarChart()
    chart.title = "Quarterly sales"
    chart.add_data(Reference(sheet, min_col=2, min_row=1, max_row=1))
    sheet.add_chart(chart, "D2")
    workbook.save(source)
    markdown = convert(source).markdown
    assert "- A2: [Docs](<https://example.com/docs>)" in markdown
    assert "- A3 (Rina): Checked by audit" in markdown
    assert "Chart anchored at D2: Quarterly sales" in markdown


def test_pptx_run_hyperlink_keeps_its_address(tmp_path):
    from pptx import Presentation
    from pptx.util import Inches
    source = tmp_path / "x.pptx"
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    frame = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text_frame
    frame.text = "Project <site>"
    frame.paragraphs[0].runs[0].hyperlink.address = "https://example.com/project"
    deck.save(source)
    assert r"[Project \<site>](<https://example.com/project>)" in convert(source).markdown


def test_html_title_and_form_values_are_kept_but_not_passwords(tmp_path):
    source = tmp_path / "x.html"
    source.write_text('<title>Order form</title><h1>Orders</h1><form><label>Name</label><input value="Rina">'
                      '<input type="password" value="hunter2"><input type="hidden" value="csrf-token">'
                      '<input type="checkbox" checked><button>Send</button></form>', encoding="utf-8")
    markdown = convert(source).markdown
    assert markdown.startswith("# Order form\n\n# Orders")
    assert "Name Rina" in markdown and "☑" in markdown and "Send" in markdown
    assert "hunter2" not in markdown and "csrf-token" not in markdown


def test_html_title_matching_the_heading_is_not_repeated(tmp_path):
    source = tmp_path / "x.html"
    source.write_text("<title>Markdown - Wikipedia</title><h1>Markdown</h1><p>x</p>", encoding="utf-8")
    assert convert(source).markdown.count("Markdown") == 1


def test_docx_headers_footers_and_comments_are_listed_at_the_end(tmp_path):
    source = tmp_path / "x.docx"
    document = Document()
    paragraph = document.add_paragraph("Budget approved")
    document.add_comment(paragraph.runs, text="Confirm with <finance>", author="Rina")
    document.sections[0].header.paragraphs[0].text = "Company confidential"
    document.sections[0].footer.paragraphs[0].text = "Page footer"
    document.add_paragraph()._p.append(parse_xml(
        f'<w:del {nsdecls("w")} w:id="9" w:author="a"><w:r><w:delText>old wording</w:delText></w:r></w:del>'))
    document.save(source)
    result = convert(source)
    appendix = result.markdown.split("\n---\n", 1)[1]
    assert "## Headers and footers\n\n- Company confidential\n- Page footer" in appendix
    assert r'- On "Budget approved" (Rina): Confirm with \<finance>' in appendix
    assert "old wording" not in result.markdown
    assert any("Tracked deletions" in warning for warning in result.warnings)
    assert not any("not converted" in warning for warning in result.warnings)


def test_xlsx_formula_shows_its_cached_result_and_dates_drop_midnight(tmp_path):
    from zipfile import ZipFile
    source = tmp_path / "x.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet["A1"], sheet["B1"] = 2, "=A1*3"
    sheet["C1"] = __import__("datetime").datetime(2026, 12, 18)
    sheet["C1"].number_format = "yyyy-mm-dd"  # date-only display; a time format keeps 00:00:00
    workbook.save(source)
    # openpyxl writes no formula cache; add the value Excel would have stored.
    patched = tmp_path / "cached.xlsx"
    with ZipFile(source) as old, ZipFile(patched, "w") as new:
        for item in old.infolist():
            data = old.read(item)
            if item.filename == "xl/worksheets/sheet1.xml":
                data = data.replace(b"<f>A1*3</f><v></v>", b"<f>A1*3</f><v>6</v>").replace(b"<f>A1*3</f><v />", b"<f>A1*3</f><v>6</v>")
            new.writestr(item, data)
    markdown = convert(patched).markdown
    assert "| 2 | =A1&#42;3 → 6 | 2026-12-18 |" in markdown


def test_strict_open_xml_workbook_fails_with_a_clear_message(tmp_path):
    from document_converter.services.process_converter import ConversionProcessError, ProcessConverter
    from zipfile import ZipFile
    source = tmp_path / "strict.xlsx"
    with ZipFile(source, "w") as archive:
        archive.writestr("xl/workbook.xml", '<workbook xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main"/>')
    try:
        ProcessConverter().convert(source)
    except ConversionProcessError as exc:
        assert "Strict Open XML" in str(exc)
    else:
        raise AssertionError("Strict workbook converted to an empty result")
