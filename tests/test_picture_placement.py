"""Source-order, portability and failure acceptance for contextual media."""
import base64
from io import BytesIO
import os
import re

import pytest
from docx import Document
from openpyxl import Workbook
from openpyxl.drawing.image import Image as SheetImage
from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter
from document_converter.core.models import ConversionResult, InlineImage, PageMediaSlot
from document_converter.embedded_media.converter import EmbeddedMediaDocumentConverter
from document_converter.services.picture_export import export_with_pictures, pictures_folder_for


def picture(tmp_path, name="chart.png", color="navy"):
    path = tmp_path / name
    Image.new("RGB", (24, 16), color).save(path)
    return path


def definitions(markdown):
    return dict(re.findall(r"^\[([^\]]+)\]: (data:image/[^\n]+)$", markdown, re.M))


def save_with_pictures(markdown, target):
    """Save with pictures as files; returns the text and {link: bytes} of the pictures."""
    target, count = target.with_suffix(".md"), export_with_pictures(markdown, target.with_suffix(".md"))
    text, folder = target.read_text("utf-8"), pictures_folder_for(target)
    pictures = {f"{folder.name}/{file.name}": file.read_bytes() for file in folder.glob("*")}
    assert len(pictures) == count
    assert set(re.findall(rf"{folder.name}/image\d+\.[a-z]+", text)) == set(pictures)
    return text, pictures


def test_word_occurrences_stay_with_captions_and_share_payload(tmp_path):
    image = picture(tmp_path)
    source = tmp_path / "report.docx"
    doc = Document()
    doc.add_paragraph("Before first")
    doc.add_picture(str(image))
    doc.add_paragraph("Figure 1: original caption", style="Caption")
    doc.add_paragraph("Between figures")
    doc.add_picture(str(image))
    doc.add_paragraph("Figure 2: second usage", style="Caption")
    doc.save(source)
    result = ConverterRouter().convert(source)
    refs = list(re.finditer(r"!\[[^\]]*\]\[hybrid-media-[^\]]+\]", result.markdown))
    assert len(refs) == 2
    assert result.markdown.index("Before first") < refs[0].start() < result.markdown.index("Figure 1")
    assert result.markdown.index("Between figures") < refs[1].start() < result.markdown.index("Figure 2")
    assert len(definitions(result.markdown)) == 1
    assert result.markdown.count("data:image/png;base64,") == 1
    assert "HYBRIDIMAGE" not in result.markdown
    _, assets = save_with_pictures(result.markdown, tmp_path / "portable.zip")
    assert list(assets.values()) == [image.read_bytes()]


def test_word_table_image_is_exported_from_html_src(tmp_path):
    image = picture(tmp_path)
    doc = Document()
    table = doc.add_table(rows=1, cols=2)
    table.cell(0, 0).merge(table.cell(0, 1)).paragraphs[0].add_run().add_picture(str(image))
    source = tmp_path / "table.docx"
    doc.save(source)
    result = ConverterRouter().convert(source)
    assert '<img alt=' in result.markdown
    text, assets = save_with_pictures(result.markdown, tmp_path / "table.zip")
    assert 'src="table_files/' in text
    assert "data:image/" not in text
    assert list(assets.values()) == [image.read_bytes()]


def test_powerpoint_image_keeps_slide_and_caption_order(tmp_path):
    image = picture(tmp_path)
    source = tmp_path / "slides.pptx"
    presentation = Presentation()
    for title in ("First slide", "Second slide"):
        slide = presentation.slides.add_slide(presentation.slide_layouts[5])
        slide.shapes.title.text = title
        slide.shapes.add_picture(str(image), Inches(1), Inches(2))
        slide.shapes.add_textbox(Inches(1), Inches(4), Inches(5), Inches(1)).text = title + " caption"
    presentation.save(source)
    result = ConverterRouter().convert(source)
    refs = list(re.finditer(r"!\[[^\]]*\]\[hybrid-media-[^\]]+\]", result.markdown))
    assert len(refs) == 2
    assert result.markdown.index("First slide") < refs[0].start() < result.markdown.index("First slide caption")
    assert result.markdown.index("Second slide") < refs[1].start() < result.markdown.index("Second slide caption")
    assert len(definitions(result.markdown)) == 1
    assert "Picture1.jpg" not in result.markdown


@pytest.mark.parametrize("selected_has_image", [True, False])
def test_excel_sheet_selection_cannot_leak_other_images(tmp_path, selected_has_image):
    allowed = picture(tmp_path, "allowed.png", "navy")
    excluded = picture(tmp_path, "excluded.png", "red")
    book = Workbook()
    chosen = book.active
    chosen.title = "Chosen"
    chosen.append(["Data"])
    if selected_has_image:
        chosen.add_image(SheetImage(allowed), "D5")
    other = book.create_sheet("Excluded")
    other.add_image(SheetImage(excluded), "A1")
    source = tmp_path / "book.xlsx"
    book.save(source)
    result = ConverterRouter(options=ConversionOptions(sheets=("Chosen",))).convert(source)
    assert base64.b64encode(excluded.read_bytes()).decode() not in result.markdown
    assert "Excluded" not in result.markdown
    if selected_has_image:
        assert "Chosen — D5" in result.markdown
        assert result.markdown.index("## Chosen") < result.markdown.index("Image anchored at D5")
        assert base64.b64encode(allowed.read_bytes()).decode() in result.markdown
    else:
        assert "data:image/" not in result.markdown


@pytest.mark.parametrize("mode", ["pages", "images", "text"])
def test_pdf_media_is_attached_to_its_page(tmp_path, mode):
    source = tmp_path / "pages.pdf"
    Image.new("RGB", (24, 16), "navy").save(source, format="PDF", save_all=True,
        append_images=[Image.new("RGB", (24, 16), "red")])
    result = ConverterRouter(options=ConversionOptions(pdf_mode=mode)).convert(source)
    assert "HYBRIDPAGE" not in result.markdown
    if mode != "text":
        refs = list(re.finditer(r"!\[[^\]]*\]\[hybrid-media-[^\]]+\]", result.markdown))
        assert len(refs) == 2
        assert result.markdown.index("## Page 1") < refs[0].start() < result.markdown.index("## Page 2") < refs[1].start()
        _, assets = save_with_pictures(result.markdown, tmp_path / "pages.zip")
        assert len(assets) == 2
    else:
        assert "data:image/" not in result.markdown


def test_appendix_policy_is_available(tmp_path):
    image = picture(tmp_path)
    source = tmp_path / "report.docx"
    doc = Document()
    doc.add_picture(str(image))
    doc.add_paragraph("End of source")
    doc.save(source)
    result = ConverterRouter(options=ConversionOptions(media_placement="appendix")).convert(source)
    assert result.markdown.index("End of source") < result.markdown.index("# Embedded document images") < result.markdown.index("![")


def test_package_preserves_code_examples_and_deduplicates_real_references(tmp_path):
    uri = "data:image/png;base64," + base64.b64encode(b"payload").decode()
    code = f"```md\n![example]({uri})\n```\n"
    inline_code = f"`![example]({uri})`\n"
    text = code + inline_code + f'![real]({uri})\n![reference][asset]\n[asset]: {uri}\n<img src="{uri}" alt="real">\n'
    output, assets = save_with_pictures(text, tmp_path / "mixed.zip")
    assert code in output and inline_code in output
    assert len(assets) == 1
    assert output.count(next(iter(assets))) == 3


def test_package_failure_keeps_original_and_removes_temporary(tmp_path, monkeypatch):
    target = tmp_path / "result.md"
    target.write_bytes(b"original")
    def fail(*args):
        raise OSError("simulated replace failure")
    monkeypatch.setattr(os, "replace", fail)
    with pytest.raises(OSError):
        export_with_pictures("content", target, overwrite=True)
    assert target.read_bytes() == b"original"
    assert list(tmp_path.iterdir()) == [target]


def test_unsupported_inline_image_is_disclosed(tmp_path):
    class Base:
        def convert(self, source):
            return ConversionResult(source, "docx", "TOKEN", inline_images=(InlineImage("TOKEN", b"wmf", "image/x-wmf", "Original vector"),))
    class Empty:
        def extract(self, source, directory):
            return ()
    result = EmbeddedMediaDocumentConverter(Base(), Empty()).convert(tmp_path / "fake.docx")
    assert "Unsupported image" in result.markdown
    assert result.warnings and "TOKEN" not in result.markdown


def test_metafiles_and_tiff_are_redrawn_as_png():
    import struct
    from document_converter.embedded_media.picture_formats import convert_to_png
    # A WMF as Office stores it, without a size: a 400 by 200 window with a black box.
    records = b"".join(struct.pack("<IH", 3 + len(values), function) + struct.pack(f"<{len(values)}h", *values) for function, values in (
        (0x020B, (0, 0)), (0x020C, (200, 400)), (0x02FC, (0, 0, 0, 0)), (0x012D, (0,)), (0x041B, (150, 300, 50, 100)), (0, ())))
    wmf = struct.pack("<HHHIHIH", 1, 9, 0x300, 9 + len(records) // 2, 1, 7, 0) + records
    with Image.open(BytesIO(convert_to_png(wmf))) as drawn:
        assert drawn.format == "PNG" and drawn.width == 2 * drawn.height
        assert drawn.convert("L").getpixel((drawn.width // 2, drawn.height // 2)) < 50
        assert drawn.convert("L").getpixel((3, 3)) > 200
    tiff = BytesIO()
    Image.new("CMYK", (4, 4), (0, 255, 255, 0)).save(tiff, "TIFF")
    with Image.open(BytesIO(convert_to_png(tiff.getvalue()))) as shown:
        assert shown.format == "PNG" and shown.convert("RGB").getpixel((1, 1))[0] > 200
    assert convert_to_png(b"wmf") is None and convert_to_png(b"\x1f\x8bbroken") is None


def test_contextual_image_budget_is_enforced(tmp_path):
    image = picture(tmp_path)
    doc = Document()
    doc.add_picture(str(image))
    source = tmp_path / "large.docx"
    doc.save(source)
    with pytest.raises(ValueError, match="larger than the app allows"):
        ConverterRouter(options=ConversionOptions(max_output_bytes=32)).convert(source)


def test_pdf_native_jpeg_bytes_are_not_recompressed(tmp_path):
    import pypdfium2 as pdfium
    import pypdfium2.raw as raw
    source = tmp_path / "native.pdf"
    Image.new("RGB", (24, 16), "navy").save(source, format="PDF")
    document = pdfium.PdfDocument(str(source))
    page = document[0]
    try:
        image = next(page.get_objects(filter=[raw.FPDF_PAGEOBJ_IMAGE]))
        assert "DCTDecode" in image.get_filters()
        original = bytes(image.get_data())
    finally:
        page.close()
        document.close()
    result = ConverterRouter(options=ConversionOptions(pdf_mode="images")).convert(source)
    payloads = list(definitions(result.markdown).values())
    assert len(payloads) == 1
    assert payloads[0].startswith("data:image/jpeg;base64,")
    assert base64.b64decode(payloads[0].split(",", 1)[1], validate=True) == original


def test_missing_position_falls_back_without_losing_image(tmp_path):
    class Base:
        def convert(self, source):
            return ConversionResult(source, "docx", "Retained text", inline_images=(InlineImage("ABSENT", b"payload", "image/png", "Figure"),))
    class Empty:
        def extract(self, source, directory):
            return ()
    result = EmbeddedMediaDocumentConverter(Base(), Empty()).convert(tmp_path / "fake.docx")
    assert result.markdown.startswith("Retained text")
    assert base64.b64encode(b"payload").decode() in result.markdown
    assert any("position" in warning for warning in result.warnings)


def test_unmatched_pdf_bbox_falls_back_without_losing_image(tmp_path):
    image = picture(tmp_path)

    class Base:
        def convert(self, source):
            return ConversionResult(
                source,
                "pdf",
                "## Page 1\n\nHYBRIDPAGE00000000000000000000000000000000",
                page_media_slots=(PageMediaSlot(
                    "HYBRIDPAGE00000000000000000000000000000000",
                    1,
                    (10.0, 10.0, 20.0, 20.0),
                ),),
            )

    class Extractor:
        def extract(self, source, directory):
            from document_converter.embedded_media.extractor import ExtractedImage

            return (ExtractedImage(
                image,
                "PDF page 1, image 1",
                1,
                (100.0, 100.0, 120.0, 120.0),
            ),)

    result = EmbeddedMediaDocumentConverter(
        Base(),
        Extractor(),
        options=ConversionOptions(pdf_mode="images"),
    ).convert(tmp_path / "fake.pdf")

    assert "HYBRIDPAGE00000000000000000000000000000000" not in result.markdown
    assert base64.b64encode(image.read_bytes()).decode() in result.markdown
    assert any("no clear place" in warning for warning in result.warnings)


def test_text_that_only_looks_like_a_picture_stays_text(tmp_path):
    target = tmp_path / "result.md"
    assert export_with_pictures("![bad](data:image/png;base64,a)", target) == 0
    assert list(tmp_path.iterdir()) == [target] and target.read_bytes() == b"![bad](data:image/png;base64,a)"


def test_tiles_of_a_pattern_are_no_pictures(tmp_path):
    from tools.benchmark_files import make_pdf

    def picture(x, y, size, grey):
        return f"q {size} 0 0 {size} {x} {y} cm BI /W 1 /H 1 /CS /G /BPC 8 /F /AHx ID {grey:02x}> EI Q"

    source = tmp_path / "slide.pdf"
    make_pdf(source, ["\n".join([
        "BT /F1 12 Tf 72 700 Td (Before the pattern) Tj ET", *(picture(72 + 4 * n, 650, 4, 128) for n in range(60)),
        picture(72, 500, 90, 200), "BT /F1 12 Tf 72 400 Td (After the picture) Tj ET"])])
    result = ConverterRouter(options=ConversionOptions(pdf_mode="images", metadata_mode="omit")).convert(source)
    assert result.markdown.count("![") == 1
    text = re.sub(r"!\[.*", "", result.markdown)
    assert "Before the pattern\n\n" in text and "After the picture" in text and "\n\n\n\n\n" not in text


@pytest.mark.parametrize("rotation, crop", [(0, (36, 90, 600, 760)), (90, None), (180, None), (270, None), (90, (36, 90, 600, 760))])
def test_pictures_keep_their_place_on_turned_and_cropped_pages(tmp_path, rotation, crop):
    import pypdfium2
    from tools.benchmark_files import make_pdf

    make_pdf(tmp_path / "upright.pdf", ["\n".join([
        *(f"BT /F1 12 Tf 72 {700 - 14 * n} Td (Line {n} stands before the picture in this text) Tj ET" for n in range(6)),
        "q 90 0 0 60 72 500 cm BI /W 1 /H 1 /CS /G /BPC 8 /F /AHx ID 80> EI Q",
        *(f"BT /F1 12 Tf 72 {460 - 14 * n} Td (Line {n} stands behind the picture in this text) Tj ET" for n in range(6))])])
    document = pypdfium2.PdfDocument(tmp_path / "upright.pdf")
    document[0].set_rotation(rotation)
    if crop:
        document[0].set_cropbox(*crop)
    document.save(tmp_path / "page.pdf")
    document.close()
    result = ConverterRouter(options=ConversionOptions(pdf_mode="images", metadata_mode="omit")).convert(tmp_path / "page.pdf")
    places = [result.markdown.index(part) for part in ("Line 5 stands before", "![", "Line 0 stands behind")]
    assert places == sorted(places)
    assert not any("no clear place" in warning for warning in result.warnings)


def test_a_picture_in_a_form_is_measured_on_the_page(tmp_path):
    import pypdfium2
    from tools.benchmark_files import make_pdf

    make_pdf(tmp_path / "figure.pdf", ["q 2 0 0 1 1 1 cm BI /W 1 /H 1 /CS /G /BPC 8 /F /AHx ID 80> EI Q"])
    make_pdf(tmp_path / "text.pdf", ["\n".join([
        *(f"BT /F1 12 Tf 72 {700 - 14 * n} Td (Line {n} stands before the picture in this text) Tj ET" for n in range(6)),
        *(f"BT /F1 12 Tf 72 {460 - 14 * n} Td (Line {n} stands behind the picture in this text) Tj ET" for n in range(6))])])
    figure, document = (pypdfium2.PdfDocument(tmp_path / name) for name in ("figure.pdf", "text.pdf"))
    placed = figure.page_as_xobject(0, document).as_pageobject()
    placed.set_matrix(pypdfium2.PdfMatrix(50, 0, 0, 50, 72, 470))
    page = document[0]
    page.insert_obj(placed)
    page.gen_content()
    document.save(tmp_path / "page.pdf")
    result = ConverterRouter(options=ConversionOptions(pdf_mode="images", metadata_mode="omit")).convert(tmp_path / "page.pdf")
    places = [result.markdown.index(part) for part in ("Line 5 stands before", "![", "Line 0 stands behind")]
    assert places == sorted(places)


def test_a_picture_whose_mark_the_reader_left_out_goes_to_the_end(tmp_path, monkeypatch):
    import re
    from dataclasses import replace
    from document_converter.converters.pdf_converter import PdfConverter
    from tools.benchmark_files import make_pdf

    read = PdfConverter.convert

    def without_marks(self, *args):
        result = read(self, *args)
        return replace(result, markdown=re.sub("HYBRIDPAGE[0-9A-F]{32}", "", result.markdown))

    monkeypatch.setattr(PdfConverter, "convert", without_marks)
    make_pdf(tmp_path / "page.pdf", ["BT /F1 12 Tf 72 700 Td (Some text) Tj ET\nq 90 0 0 60 72 500 cm BI /W 1 /H 1 /CS /G /BPC 8 /F /AHx ID 80> EI Q"])
    result = ConverterRouter(options=ConversionOptions(pdf_mode="images", metadata_mode="omit")).convert(tmp_path / "page.pdf")
    assert result.markdown.count("![") == 1
    assert any("no clear place" in warning for warning in result.warnings)


def test_charts_and_diagrams_made_of_lines_go_out_as_pictures(tmp_path):
    from tools.benchmark_files import make_pdf

    def text(x, y, value):
        return f"BT /F1 9 Tf {x} {y} Td ({value}) Tj ET"

    steps = range(14)
    chart = ["100 500 m " + " ".join(f"{100 + 30 * n} {500 + n * n // 2} l" for n in steps) + " S",
             "100 490 m 490 490 l S", "95 490 m 95 600 l S",
             *(text(100 + 30 * n, 478, str(2017 + n)) for n in steps), *(text(80, 492 + 20 * n, str(5 * n)) for n in range(6))]
    diagram = [f"{x} 290 80 50 re S" for x in (100, 200, 300, 400)] + [f"{x} 315 m {x + 20} 315 l S" for x in (180, 280, 380)]
    diagram += [text(x + 10, 312, name) for x, name in ((100, "Reader"), (200, "Parser"), (300, "Writer"), (400, "Archive"))]
    make_pdf(tmp_path / "page.pdf", ["\n".join([
        text(72, 700, "Sales went up in every year of the report."), *chart, text(72, 400, "The steps stand below."), *diagram])])
    result = ConverterRouter(options=ConversionOptions(pdf_mode="images", metadata_mode="omit")).convert(tmp_path / "page.pdf")
    first, second = re.findall(r"!\[([^\]]*)\]", result.markdown)
    assert first.startswith("PDF page 1, drawing 1: ") and "2019" in first and second == "PDF page 1, drawing 2"
    page_text = re.sub(r"!\[[^\]]*\]", "!", result.markdown.partition("[hybrid-media-")[0] + result.markdown)
    assert "2019" not in page_text and "Parser" in page_text
    pictures = [Image.open(BytesIO(base64.b64decode(data.partition(",")[2]))) for data in definitions(result.markdown).values()]
    assert len(pictures) == 2 and all(picture.width > 600 and picture.convert("L").getextrema()[0] < 50 for picture in pictures)


def test_axes_far_from_their_curve_belong_to_the_chart_and_a_framed_quote_is_no_picture(tmp_path):
    from tools.benchmark_files import make_pdf

    def text(x, y, value):
        return f"BT /F1 9 Tf {x} {y} Td ({value}) Tj ET"

    chart = ["100 400 m 400 400 l S", "100 400 m 100 600 l S", "180 450 m 200 540 220 560 260 500 c 290 460 310 470 340 520 c S",
             "180 440 m 200 500 220 530 260 480 c 290 440 310 450 340 500 c S", "180 430 m 200 480 220 510 260 460 c 290 430 310 440 340 480 c S",
             *(text(98 + 60 * n, 386, str(5 * n)) for n in range(6)), *(text(80, 397 + 40 * n, f"0.{n}") for n in range(6))]
    quote = [f"{color} g {60 + d} {60 + d} {300 - 2 * d} {150 - 2 * d} re f" for d, color in ((0, 0.5), (2, 0.9), (4, 0.8), (6, 0.9))]
    quote += ["0 g", *(text(75, 192 - 11 * n, f"So perfectly was the machine fitted together {n}") for n in range(12))]
    make_pdf(tmp_path / "page.pdf", ["\n".join([*chart, *quote])])
    result = ConverterRouter(options=ConversionOptions(pdf_mode="images", metadata_mode="omit")).convert(tmp_path / "page.pdf")
    (description,) = re.findall(r"!\[([^\]]*)\]", result.markdown)
    assert "0.5" in description and "25" in description and "So perfectly" not in description
