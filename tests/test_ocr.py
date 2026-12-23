"""Scanned PDF pages and picture files: pages are drawn here, so no scan is kept in the repository."""
from io import BytesIO
import subprocess
import sys

import pytest
from PIL import Image, ImageDraw, ImageFont, ImageOps

from document_converter.core.models import UnsupportedSource
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter

LETTER = ["Undangan rapat anggota koperasi", "Rapat dimulai pukul 09.30 di ruang utama.", "Mohon hadir tepat waktu."]


def _font(size):
    return ImageFont.load_default(size)


def _page(lines=LETTER, size=(850, 1100), mode="RGB"):
    page = Image.new(mode, size, "white")
    draw = ImageDraw.Draw(page)
    for number, line in enumerate(lines):
        draw.text((80, 100 + 60 * number), line, fill="black", font=_font(26))
    return page


def _pdf(path, *pages, **options):
    pages[0].save(path, save_all=True, append_images=pages[1:], resolution=100, **options)
    return path


def _convert(path, **options):
    return ConverterRouter(options=ConversionOptions(
        **{"pdf_mode": "images", "metadata_mode": "omit", "encoding": "auto", **options})).convert(path)


def test_scanned_page_gives_its_text_and_then_its_picture(tmp_path):
    result = _convert(_pdf(tmp_path / "scan.pdf", _page()))
    for line in LETTER:
        assert line in result.markdown
    assert result.markdown.index(LETTER[2]) < result.markdown.index("![Page 1]")
    assert any("OCR" in warning for warning in result.warnings)
    assert not any("not OCR" in warning for warning in result.warnings)


def test_structure_of_a_scanned_page(tmp_path):
    page = Image.new("RGB", (850, 1100), "white")
    draw = ImageDraw.Draw(page)
    draw.text((80, 60), "Laporan Tahunan", fill="black", font=_font(54))
    for number, line in enumerate(("Koperasi mencatat kenaikan anggota sepanjang tahun ini dan",
                                   "membuka dua kantor baru di luar kota untuk melayani mereka.")):
        draw.text((80, 170 + 34 * number), line, fill="black", font=_font(24))
    for number, line in enumerate(("Simpanan wajib naik", "Pinjaman macet turun", "Kantor baru dibuka")):
        draw.ellipse((90, 293 + 50 * number, 99, 302 + 50 * number), fill="black")
        draw.text((120, 282 + 50 * number), line, fill="black", font=_font(24))
    for y in (500, 560, 620, 680):
        draw.line((80, y, 680, y), fill="black", width=2)
    for x in (80, 380, 680):
        draw.line((x, 500, x, 680), fill="black", width=2)
    for row, cells in enumerate((("Uraian", "Jumlah"), ("Simpanan", "1.250.000"), ("Pinjaman", "987.500"))):
        for column, cell in enumerate(cells):
            draw.text((100 + 300 * column, 514 + 60 * row), cell, fill="black", font=_font(24))
    markdown = _convert(_pdf(tmp_path / "report.pdf", page)).markdown
    assert "# Laporan Tahunan" in markdown
    assert "tahun ini dan membuka dua kantor" in markdown
    assert "- Simpanan wajib naik\n- Pinjaman macet turun\n- Kantor baru dibuka" in markdown
    assert "<tr><td>Simpanan</td><td>1.250.000</td></tr>" in markdown


@pytest.mark.parametrize("angle", [90, 180, 270, 4])
def test_turned_and_skewed_pages_are_read(tmp_path, angle):
    page = _page().rotate(angle, Image.Resampling.BICUBIC, expand=True, fillcolor="white")
    markdown = _convert(_pdf(tmp_path / "turned.pdf", page)).markdown
    places = [markdown.index(line) for line in LETTER]
    assert places == sorted(places)


def test_lone_digits_of_a_table_are_read(tmp_path):
    page = _page([])
    draw = ImageDraw.Draw(page)
    for row, cells in enumerate((("Barang", "Jumlah", "Harga"), ("Buku tulis", "1", "4.500"), ("Pensil", "7", "2.000"), ("Map plastik", "1", "3.250"))):
        for column, cell in enumerate(cells):
            draw.text((80 + 240 * column, 100 + 50 * row), cell, fill="black", font=_font(26))
    markdown = _convert(_pdf(tmp_path / "list.pdf", page)).markdown
    assert "| Buku tulis | 1 | 4.500 |" in markdown and "| Pensil | 7 | 2.000 |" in markdown


def test_page_with_a_text_layer_is_not_read_again(tmp_path, monkeypatch):
    from document_converter.converters import ocr
    from tests.test_quality_hardening import _pdf as digital_pdf
    monkeypatch.setattr(ocr, "read", lambda picture: pytest.fail("OCR ran"))
    source = tmp_path / "digital.pdf"
    digital_pdf(source, b"/MediaBox [0 0 300 800]",
                b"<< /Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8",
                bytes(12), b"BT /F1 12 Tf 72 700 Td (Kept text) Tj ET q 90 0 0 90 72 500 cm /Im1 Do Q")
    assert "Kept text" in _convert(source).markdown


def test_stamp_on_a_scan_stays_and_a_slide_is_not_read_twice(tmp_path):
    from tests.test_quality_hardening import _pdf as digital_pdf
    lines = [f"Baris isi surat nomor {number} yang cukup panjang" for number in range(1, 9)]
    for name, page, text in (("stamp.pdf", _page(lines, (850, 850)), b"(Arsip 00417)"),
                             ("slide.pdf", _page(["Logo"], (850, 850)), b"(Judul paparan tahunan)")):
        digital_pdf(tmp_path / name, b"/MediaBox [0 0 612 612]",
                    b"<< /Type /XObject /Subtype /Image /Width 850 /Height 850 /ColorSpace /DeviceRGB /BitsPerComponent 8",
                    page.tobytes(), b"q 612 0 0 612 0 0 cm /Im1 Do Q BT /F1 12 Tf 60 20 Td " + text + b" Tj ET")
    stamp, slide = _convert(tmp_path / "stamp.pdf"), _convert(tmp_path / "slide.pdf")
    assert stamp.markdown.count("Arsip 00417") == 1 and all(line in stamp.markdown for line in lines)
    assert "Judul paparan tahunan" in slide.markdown and not any("OCR" in warning for warning in slide.warnings)


def test_scan_keeps_the_jpeg_of_the_scanner_and_black_and_white_stays_small(tmp_path):
    import base64
    import re
    photo = _pdf(tmp_path / "photo.pdf", _page())
    found = re.search(r"data:image/jpeg;base64,([\w+/=]+)", _convert(photo).markdown)
    assert base64.b64decode(found[1]) in photo.read_bytes()
    ink = _convert(_pdf(tmp_path / "ink.pdf", _page().convert("1"))).markdown
    picture = base64.b64decode(re.search(r"data:image/png;base64,([\w+/=]+)", ink)[1])
    assert Image.open(BytesIO(picture)).mode == "1"


def test_pictures_that_do_not_fit_are_named_and_no_text_is_lost(tmp_path):
    result = _convert(_pdf(tmp_path / "long.pdf", _page(), _page(["Halaman kedua"])), max_output_bytes=80_000)
    assert LETTER[0] in result.markdown and "Halaman kedua" in result.markdown
    assert "[Picture left out: Page 2]" in result.markdown
    assert any("size limit" in warning for warning in result.warnings)


def test_picture_file_keeps_its_own_bytes(tmp_path):
    import base64
    source = tmp_path / "note.png"
    clear = Image.new("RGBA", (850, 1100), "black")
    clear.putalpha(ImageOps.invert(_page().convert("L")))
    clear.save(source)
    result = _convert(source)
    assert result.markdown.startswith(LETTER[0])
    assert base64.b64encode(source.read_bytes()).decode() in result.markdown


def test_photo_is_set_upright_by_its_exif_note(tmp_path):
    source = tmp_path / "photo.jpg"
    exif = Image.Exif()
    exif[0x0112] = 6
    _page().transpose(Image.Transpose.ROTATE_90).save(source, exif=exif)
    assert LETTER[1] in _convert(source).markdown


def test_every_page_of_a_tiff_is_read(tmp_path):
    source = tmp_path / "fax.tif"
    _page().convert("1").save(source, save_all=True, append_images=[_page(["Lampiran nomor dua"]).convert("1")])
    markdown = _convert(source).markdown
    assert markdown.index(LETTER[0]) < markdown.index("<!-- Page 2 -->") < markdown.index("Lampiran nomor dua")
    assert "image/tiff" not in markdown


def test_photo_without_text_gives_the_picture_and_a_note(tmp_path):
    source = tmp_path / "sky.jpg"
    Image.linear_gradient("L").resize((600, 400)).save(source)
    result = _convert(source)
    assert "data:image/jpeg" in result.markdown
    assert any("No text was found" in warning for warning in result.warnings)


@pytest.mark.parametrize("name, data", [("a.png", b"\x89PNG\r\n\x1a\n" + bytes(40)), ("a.jpg", b"\xff\xd8\xff\xe0"), ("a.bmp", b"BM" + bytes(60))])
def test_damaged_picture_says_so(tmp_path, name, data):
    (tmp_path / name).write_bytes(data)
    with pytest.raises(UnsupportedSource, match="damaged"):
        _convert(tmp_path / name)


def test_picture_that_breaks_off_gives_its_first_part(tmp_path):
    whole = BytesIO()
    _page(["Baris pertama tetap terbaca", *[""] * 13, "Baris terakhir hilang"]).save(whole, "JPEG", quality=90)
    source = tmp_path / "broken.jpg"
    source.write_bytes(whole.getvalue()[:len(whole.getvalue()) * 3 // 4])
    result = _convert(source)
    assert "Baris pertama tetap terbaca" in result.markdown
    assert any("incomplete" in warning for warning in result.warnings)


def test_text_in_a_picture_stays_text(tmp_path):
    source = tmp_path / "trap.png"
    _page(["<script>alert(1)</script>", "[klik](javascript:alert(1))"]).save(source)
    markdown = _convert(source).markdown
    assert "alert" in markdown
    assert "\\<script" in markdown and "klik\\](javascript" in markdown


def test_ocr_is_loaded_only_for_scans():
    code = "import sys, document_converter.converters.layout_pdf; print({'numpy', 'onnxruntime'} & set(sys.modules))"
    done = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, env={**__import__("os").environ, "PYTHONPATH": "src"})
    assert done.stdout.strip() == "set()", done.stderr


def test_a_page_keeps_its_picture_when_recognition_cannot_run(tmp_path, monkeypatch):
    from document_converter.converters import ocr
    from document_converter.converters.onnx_model import ModelError

    def broken(picture):
        raise ModelError("no memory")
    monkeypatch.setattr(ocr, "read", broken)
    result = _convert(_pdf(tmp_path / "scan.pdf", _page()))
    assert "![Page 1]" in result.markdown
    assert any("did not work for 1 page(s)" in warning for warning in result.warnings)


def test_a_long_page_reports_its_lines(tmp_path):
    from document_converter.converters import ocr
    from document_converter.core import progress
    steps = []
    progress.listen(lambda done, total: steps.append(done))
    try:
        ocr.read(_page([f"Baris nomor {number}" for number in range(1, 16)]))
    finally:
        progress.listen(None)
    assert len(steps) >= 2  # an old computer needs minutes, and silence stops the worker


def test_recognition_needs_neither_numpy_nor_the_python_package(tmp_path):
    _page().save(tmp_path / "page.png")
    code = ("import sys; sys.modules['numpy'] = None\n"
            "from PIL import Image\nfrom document_converter.converters import ocr\n"
            f"print(ocr.read(Image.open({str(tmp_path / 'page.png')!r})).lines[0].text, 'onnxruntime' in sys.modules)")
    done = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, env={**__import__("os").environ, "PYTHONPATH": "src"})
    assert done.stdout.strip().endswith("utama. False"), done.stderr


def test_a_signature_is_no_heading():
    from document_converter.converters.ocr import Line, _mark_bold
    lines = [Line([(c, 9 * n, 9 * n + 8) for n, c in enumerate("Hormat kami,")], 40 * row, 12, 12, 2, 0.98) for row in range(8)]
    title = Line([(c, 30 * n, 30 * n + 28) for n, c in enumerate("Laporan")], 500, 40, 40, 9, 0.97)
    signature = Line([(c, 30 * n, 30 * n + 28) for n, c in enumerate("Pane ome")], 600, 40, 40, 9, 0.79)
    _mark_bold([*lines, title, signature])
    assert title.size == 40 and title.bold
    assert signature.size == 12 and not signature.bold
