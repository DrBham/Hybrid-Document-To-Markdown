"""Scanned PDF pages and picture files: pages are drawn here, so no scan is kept in the repository."""
from io import BytesIO
import re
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
    assert "| Simpanan | 1.250.000 |" in markdown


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
    from tests.test_limits_and_exact_values import _pdf as digital_pdf
    monkeypatch.setattr(ocr, "recognize_text", lambda picture: pytest.fail("OCR ran"))
    source = tmp_path / "digital.pdf"
    digital_pdf(source, b"/MediaBox [0 0 300 800]",
                b"<< /Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8",
                bytes(12), b"BT /F1 12 Tf 72 700 Td (Kept text) Tj ET q 90 0 0 90 72 500 cm /Im1 Do Q")
    assert "Kept text" in _convert(source).markdown


def test_stamp_on_a_scan_stays_and_a_slide_is_not_read_twice(tmp_path):
    from tests.test_limits_and_exact_values import _pdf as digital_pdf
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
    code = "import sys, document_converter.converters.pdf_converter; print({'numpy', 'onnxruntime'} & set(sys.modules))"
    done = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, env={**__import__("os").environ, "PYTHONPATH": "src"})
    assert done.stdout.strip() == "set()", done.stderr


def test_a_page_keeps_its_picture_when_recognition_cannot_run(tmp_path, monkeypatch):
    from document_converter.converters import ocr
    from document_converter.converters.onnx_model import ModelError

    def broken(picture):
        raise ModelError("no memory")
    monkeypatch.setattr(ocr, "recognize_text", broken)
    result = _convert(_pdf(tmp_path / "scan.pdf", _page()))
    assert "![Page 1]" in result.markdown
    assert any("did not work for 1 page(s)" in warning for warning in result.warnings)


def test_a_long_page_reports_its_lines(tmp_path):
    from document_converter.converters import ocr
    from document_converter.core import progress
    steps = []
    progress.listen(lambda done, total: steps.append(done))
    try:
        ocr.recognize_text(_page([f"Baris nomor {number}" for number in range(1, 16)]))
    finally:
        progress.listen(None)
    assert len(steps) >= 2  # an old computer needs minutes, and silence stops the worker


def test_recognition_needs_neither_numpy_nor_the_python_package(tmp_path):
    _page().save(tmp_path / "page.png")
    code = ("import sys; sys.modules['numpy'] = None\n"
            "from PIL import Image\nfrom document_converter.converters import ocr\n"
            f"print(ocr.recognize_text(Image.open({str(tmp_path / 'page.png')!r})).lines[0].text, 'onnxruntime' in sys.modules)")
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


def test_words_on_ruled_lines_stay_apart(tmp_path):
    rows = ["Semua peserta mencari tenda yang sudah", "dipasang di dekat area parkir dan", "meminta tempat duduk tambahan"]
    page = Image.new("RGB", (850, 500), "white")
    draw = ImageDraw.Draw(page)
    for number, row in enumerate(rows):
        x = 60
        for word in row.split():
            draw.text((x, 100 + 30 * number), word, fill="black", font=_font(20))
            x += draw.textlength(word, font=_font(20)) + 14
        draw.line((50, 127 + 30 * number, 800, 127 + 30 * number), fill="black", width=2)
    page.rotate(0.8, Image.Resampling.BICUBIC, fillcolor="white").save(tmp_path / "form.png")
    markdown = _convert(tmp_path / "form.png").markdown.split("![")[0]
    assert re.findall(r"\w+", markdown) == " ".join(rows).split()


def test_a_value_far_from_its_label_is_a_word_of_its_own():
    from document_converter.converters.ocr import _split_at_wide_gaps

    def parted(text, far):
        marks, columns = [], b""
        for index, character in enumerate(text):
            columns += bytes(far if index == text.index("|") + 1 else 3) + b"\xff" * 15 if character != "|" else b""
            if character != "|":
                marks.append((character, len(columns) - 7))
        return ["".join(mark[0] for mark in word) for word in _split_at_wide_gaps([marks], columns)]

    assert parted("yes|X", 40) == ["yes", "X"] and parted("DATE|3", 14) == ["DATE", "3"]
    assert parted("we|ll", 12) == ["well"] and parted("LD|50", 5) == ["LD50"]


def _written(draw, x, y, text, size=24, **options):
    draw.text((x, y), text, fill="black", font=_font(size), **options)


def test_digits_the_finder_misses_are_read(monkeypatch):
    from document_converter.converters import ocr

    page = Image.new("L", (700, 420), "white")
    draw = ImageDraw.Draw(page)
    for row, name in enumerate(("Nasi goreng ayam", "Es teh manis besar", "Kerupuk udang putih", "Air mineral dingin")):
        _written(draw, 60, 60 + 60 * row, str(row + 1))
        _written(draw, 200, 60 + 60 * row, name)
    _written(draw, 560, 300, "l")  # stands beside no text
    found, skew = ocr._detect_lines(page)
    names = [box for box in found if box.width > 3 * box.height]
    column = ocr._Box(67, 166, 26, 220, 0.0)
    for boxes in (names, [*names, column]):  # without the digits, and with one box for all of them
        monkeypatch.setattr(ocr, "_detect_lines", lambda picture, boxes=boxes: (list(boxes), skew))
        assert sorted(line.text for line in ocr.recognize_text(page).lines if len(line.text) < 3) == ["1", "2", "3", "4"]


def test_check_boxes_say_whether_they_are_ticked(tmp_path):
    page = Image.new("RGB", (900, 420), "white")
    draw = ImageDraw.Draw(page)
    for row, (label, names) in enumerate((("Status", ("Menikah", "Lajang", "Duda")), ("Ukuran", ("DODO", "OD 8", "BEDA")))):
        _written(draw, 60, 62 + 60 * row, label)
        for column, name in enumerate(names):
            x, y = 220 + 200 * column, 66 + 60 * row
            draw.rectangle((x, y, x + 20, y + 20), outline="black", width=2)
            if column == 1:
                draw.line((x + 4, y + 10, x + 9, y + 16, x + 17, y + 3), fill="black", width=2)
            _written(draw, x + 30, y - 4, name)
    _written(draw, 60, 200, "Kode pos")
    for x in range(220, 380, 32):  # a place for every digit
        draw.rectangle((x, 202, x + 24, 226), outline="black", width=2)
    page.save(tmp_path / "form.png")
    markdown = " ".join(_convert(tmp_path / "form.png").markdown.split("![")[0].replace("|", " ").split())
    for row in ("Status ☐ Menikah ☑ Lajang ☐ Duda", "Ukuran ☐ DODO ☑ OD 8 ☐ BEDA"):
        assert row in markdown
    assert markdown.count("☐") + markdown.count("☑") == 6


def test_the_answers_of_a_questionnaire_become_a_table(tmp_path):
    page = Image.new("RGB", (1200, 340), "white")
    draw = ImageDraw.Draw(page)
    for column, head in enumerate(("Setuju", "Ragu", "Tidak")):
        _written(draw, 690 + 180 * column, 40, head, anchor="ma")
    for row, name in enumerate(("Pelayanan cepat", "Petugas ramah", "Ruang tunggu bersih")):
        _written(draw, 60, 100 + 60 * row, name)
        for column in range(3):
            x, y = 680 + 180 * column, 104 + 60 * row
            draw.rectangle((x, y, x + 20, y + 20), outline="black", width=2)
            if column == (row + 1) % 3:
                draw.line((x + 4, y + 10, x + 9, y + 16, x + 17, y + 3), fill="black", width=3)
    page.save(tmp_path / "answers.png")
    markdown = _convert(tmp_path / "answers.png").markdown
    for row in ("| Pelayanan cepat | ☐ | ☑ | ☐ |", "| Petugas ramah | ☐ | ☐ | ☑ |", "| Ruang tunggu bersih | ☑ | ☐ | ☐ |"):
        assert row in markdown


def test_a_letter_in_a_box_is_kept_and_is_no_tick(tmp_path):
    page = Image.new("RGB", (700, 360), "white")
    draw = ImageDraw.Draw(page)
    for row, (sign, name) in enumerate((("A", "Merah tua"), ("B", "Hijau muda"), ("7", "Biru laut"), ("X", "Kuning emas"))):
        draw.rectangle((60, 40 + 70 * row, 92, 72 + 70 * row), outline="black", width=2)
        _written(draw, 76, 56 + 70 * row, sign, 22, anchor="mm")
        _written(draw, 115, 42 + 70 * row, name)
    page.save(tmp_path / "test.png")
    markdown = " ".join(_convert(tmp_path / "test.png").markdown.split("![")[0].split())
    assert markdown == "A Merah tua B Hijau muda 7 Biru laut ☑ Kuning emas"


def test_square_words_of_a_chinese_text_are_no_check_boxes():
    from document_converter.converters.ocr import Line, _dark_mask, _write_check_boxes

    page = Image.new("L", (400, 120), "white")
    for column in (1, 3):  # the words for mouth and four are squares
        ImageDraw.Draw(page).rectangle((62 + 40 * column, 42, 92 + 40 * column, 72), outline="black", width=3)
    written = []
    for text in ("人口是四万", "a口 四b"):
        line = Line([(sign, 60 + 40 * place, 96 + 40 * place) for place, sign in enumerate(text)], 74, 36, 36, 3, 1.0)
        _write_check_boxes([line], page, 0.0, *_dark_mask(page, 0.0))
        written.append(line.text)
    assert written[0] == "人口是四万" and "☐" in written[1]


def test_the_grain_of_a_photo_is_not_searched_for_boxes(monkeypatch):
    from document_converter.converters import ocr

    grain = Image.frombytes("L", (1200, 1200), b"\0\xff" * 720_000)
    monkeypatch.setattr(ocr, "_connected_parts", None)
    ocr._write_check_boxes([ocr.Line([("a", 0, 9)], 20, 20, 20, 2, 1.0)], grain, 0.0, grain, 1.0)


def test_lines_that_run_upwards_side_by_side_keep_whole_letters():
    from document_converter.converters.ocr import _Box, _grow_to_whole_letters

    first, second = _grow_to_whole_letters([_Box(100, 300, 10, 400, 0.0), _Box(118, 300, 10, 400, 0.0)])
    assert first.width == second.width > 25
    first, second = _grow_to_whole_letters([_Box(300, 100, 400, 10, 0.0), _Box(510, 100, 10, 10, 0.0)])  # a line and a sign behind it
    assert first.x + first.width / 2 <= second.x - second.width / 2


def test_a_photo_taken_in_the_dark_is_read():
    from document_converter.converters import ocr

    page = _page(mode="L").point([60 + value * 12 // 255 for value in range(256)])
    assert sorted(line.text for line in ocr.recognize_text(page).lines) == sorted(LETTER)


def test_specks_are_no_letters():
    from document_converter.converters import ocr

    page = _page(mode="L")
    boxes = [ocr._Box(280, 115 + 60 * row, 400, 34, 0.0) for row in range(3)] + [ocr._Box(600, 115, 12, 12, 0.0), ocr._Box(600, 175, 12, 12, 0.0)]
    readings = [(LETTER[0], 0.99)] * 3 + [("1", 0.9), ("2", 0.99)]
    known = {id(box): (ocr._cut_line(page, box), ([(sign, 10 + 12 * place, 1.0) for place, sign in enumerate(text)], sure))
             for box, (text, sure) in zip(boxes, readings)}
    assert [line.text for line in ocr._read_boxes(page, boxes, 0.0, known) if len(line.text) < 3] == ["2"]


def test_accents_made_of_dirt_are_taken_away():
    from document_converter.converters.ocr import _remove_stray_accents

    def cleaned(*letters, others=500):
        plain = [("a", 0, 1.0)] * others
        return "".join(mark[0] for mark in _remove_stray_accents([([(letter, 0, sure) for letter, sure in letters] + plain, 1.0)])[0][0][:-others])

    dirt = ("Č", 0.6), ("é", 0.7), ("ı", 0.5), ("é", 0.95), ("ø", 0.5)
    assert cleaned(*dirt) == "Ceiéø"
    assert cleaned(*dirt, others=100) == "Čéıéø"  # a faint page in a language that has accents
    assert cleaned(("é", 0.7), ("é", 0.95)) == "éé"


def test_a_square_letter_is_no_check_box():
    from document_converter.converters.ocr import Line, _insert_sign

    def written(left, *glyphs):
        line = Line(list(glyphs), 100, 20, 20, 2, 1.0)
        _insert_sign([line], lambda: "☐", left, left + 14, 92)
        return line.text

    assert written(50, ("O", 50, 65), ("K", 65, 80)) == "OK"  # the letter is all that stands there
    assert written(50, ("O", 50, 86), ("K", 86, 100)) == "☐ OK"  # the letter stands beside the box
    assert written(50, ("3", 30, 42), (".", 42, 66), (" ", 66, 70), ("A", 70, 84)) == "3. ☐ A"
    assert written(50, ("x", 50, 64), (" ", 64, 72), ("A", 72, 86)) == "☐ A"
    far = [Line([("A", 200, 214)], 100, 20, 20, 2, 1.0)]
    _insert_sign(far, lambda: "☐", 50, 64, 92)
    assert [line.text for line in far] == ["A", "☐"]


def test_a_rule_that_a_fold_breaks_is_one_rule():
    from document_converter.converters.ocr import _find_rules

    dark = Image.new("L", (600, 400), 0)
    draw = ImageDraw.Draw(dark)
    for line in ((50, 100, 250, 101), (258, 101, 450, 102), (50, 200, 200, 201), (260, 200, 450, 201), (50, 100, 51, 180), (50, 189, 51, 300)):
        draw.rectangle(line, fill=255)
    flat = sorted((round(y0), round(x0), round(x1)) for x0, y0, x1, y1 in _find_rules(dark, 1.0) if y0 == y1)
    assert [(x0, x1) for _y, x0, x1 in flat] == [(50, 451), (50, 201), (260, 451)]
    assert len([rule for rule in _find_rules(dark, 1.0) if rule[0] == rule[2]]) == 1


def test_letters_at_the_edge_of_a_page_are_kept():
    from document_converter.converters import ocr

    page = _page(mode="L")
    boxes = [ocr._Box(40, 900, 120, 34, 0.0), ocr._Box(820, 960, 120, 34, 0.0)]  # the box of a line is wider than its letters
    known = {id(box): (ocr._cut_line(page, box), ([(sign, 20 + 20 * place, 1.0) for place, sign in enumerate("6819259")], 1.0)) for box in boxes}
    for line in ocr._read_boxes(page, boxes, 0.0, known):
        assert line.text == "6819259" and line.glyphs[0][1] >= 0 and line.glyphs[-1][2] <= page.width


def test_rows_that_stand_close_are_not_mixed(tmp_path, monkeypatch):
    from document_converter.converters import ocr

    def line(text, baseline, size):
        return ocr.Line([(sign, 80 + 12 * place, 92 + 12 * place) for place, sign in enumerate(text)], baseline, size, size, 2, 1.0)

    lines = [line("DOSAGE", 100, 18), line("(mgkg WEIGHT)", 110, 29), line("Kalimat biasa di bawahnya", 160, 18), line("dan satu lagi", 190, 18)]
    monkeypatch.setattr(ocr, "recognize_text", lambda picture: ocr.Reading(lines, [], *picture.size, 0, False))
    _page([]).save(tmp_path / "form.png")
    markdown = _convert(tmp_path / "form.png").markdown
    assert "DOSAGE" in markdown and "(mgkg WEIGHT)" in markdown


def _table_picture(rows, cell=(260, 60), size=(850, 1100), corner=(20, 20)):
    """A page with a ruled table of ``rows``; returns it and the boxes (x, y, text) of its cells."""
    page = Image.new("RGB", size, "white")
    draw = ImageDraw.Draw(page)
    cells = []
    for y, row in enumerate(rows):
        for x, value in enumerate(row):
            left, top = corner[0] + x * cell[0], corner[1] + y * cell[1]
            draw.rectangle((left, top, left + cell[0], top + cell[1]), outline="black", width=3)
            draw.text((left + 20, top + 16), value, fill="black", font=_font(26))
            cells.append((left + 20, top + 16, value))
    return page, cells


TABLE = [("Barang", "Jumlah", "Harga"), ("Semen", "40", "62500"), ("Pasir", "12", "18000"), ("Batu", "75", "9500")]


def _pdf_with_picture(path, picture, box, *texts, mode=0, drawing=""):
    """A page of 612 x 792 points with a picture in ``box`` (x, y, width, height) and texts (x, y, size, text)."""
    from tests.test_limits_and_exact_values import _pdf as digital_pdf
    commands = drawing + "q {2} 0 0 {3} {0} {1} cm /Im1 Do Q ".format(*box) + " ".join(
        f"BT {mode} Tr /F1 {size} Tf {x} {y} Td ({text}) Tj ET" for x, y, size, text in texts)
    digital_pdf(path, b"/MediaBox [0 0 612 792]",
                b"<< /Type /XObject /Subtype /Image /Width %d /Height %d /ColorSpace /DeviceRGB /BitsPerComponent 8"
                % picture.size, picture.tobytes(), commands.encode())
    return path


def test_a_picture_of_a_table_on_a_page_with_text_becomes_a_table(tmp_path):
    picture, _cells = _table_picture(TABLE, size=(820, 280))
    body = [(60, 740 - 14 * line, 11, f"Baris {line} dari laporan pengadaan barang untuk gudang cabang.") for line in range(8)]
    result = _convert(_pdf_with_picture(tmp_path / "report.pdf", picture, (60, 400, 410, 140), *body))
    assert all("| " + " | ".join(row) + " |" in result.markdown for row in TABLE)
    assert "![PDF page 1, image 1]" in result.markdown
    assert any(warning.startswith("1 table(s) in pictures were read") for warning in result.warnings)


def test_a_picture_of_a_table_is_read_once(tmp_path):
    picture, _cells = _table_picture(TABLE, size=(820, 280))
    body = [(60, 740 - 14 * line, 11, f"Baris {line} dari laporan pengadaan barang untuk gudang cabang.") for line in range(8)]
    twice = "q 410 0 0 140 68 404 cm /Im1 Do Q "
    markdown = _convert(_pdf_with_picture(tmp_path / "a.pdf", picture, (60, 400, 410, 140), *body, drawing=twice)).markdown
    assert markdown.count("| Pasir | 12 | 18000 |") == 1 and markdown.count("Semen") == 1
    in_a_cell = "".join(f"{x} {y} {width} 180 re S " for y in (380, 200) for x, width in ((40, 60), (100, 450)))
    body += [(45, 540, 11, "Daftar"), (110, 545, 11, "Lihat gambar:"), (45, 340, 11, "Catatan"), (110, 340, 11, "Lunas")]
    markdown = _convert(_pdf_with_picture(tmp_path / "b.pdf", picture, (120, 400, 400, 137), *body, drawing=in_a_cell)).markdown
    assert "<td>Catatan</td><td>Lunas</td>" in markdown and "Semen" not in markdown and 'alt="PDF page 1, image 1"' in markdown


def test_a_page_of_many_pictures_is_not_searched_for_minutes(tmp_path, monkeypatch):
    from document_converter.converters import ocr
    searched = []
    monkeypatch.setattr(ocr, "find_rules", lambda picture: searched.append(picture) or ([], None, 1))
    pictures = "".join(f"q 100 0 0 100 {number % 20 * 10} {number // 20 * 20} cm /Im1 Do Q " for number in range(200))
    body = [(60, 770 - 14 * line, 11, f"Keterangan peta nomor {line} untuk semua gudang cabang.") for line in range(5)]
    _convert(_pdf_with_picture(tmp_path / "map.pdf", Image.new("RGB", (50, 50), "red"), (200, 400, 100, 100), *body,
                               drawing=pictures))
    assert 0 < len(searched) <= 50


def test_a_chart_on_a_page_with_text_is_not_read(tmp_path, monkeypatch):
    from document_converter.converters import ocr
    monkeypatch.setattr(ocr, "recognize_text", lambda picture: pytest.fail("OCR ran"))
    chart = Image.new("RGB", (820, 560), "white")
    draw = ImageDraw.Draw(chart)
    for step in range(5):
        draw.line((60, 40 + 110 * step, 780, 40 + 110 * step), fill="black", width=2)
        draw.line((60 + 180 * step, 40, 60 + 180 * step, 480), fill="black", width=2)
    draw.line([(60 + 9 * x, 260 + 200 * ((x % 20) - 10) // 10) for x in range(81)], fill="black", width=4)
    body = [(60, 740 - 14 * line, 11, f"Baris {line} dari laporan penjualan semua gudang cabang.") for line in range(8)]
    assert "![PDF page 1, image 1]" in _convert(
        _pdf_with_picture(tmp_path / "chart.pdf", chart, (60, 300, 410, 280), *body)).markdown


def test_a_scan_with_a_text_layer_gives_its_tables(tmp_path, monkeypatch):
    from document_converter.converters import ocr
    monkeypatch.setattr(ocr, "recognize_text", lambda picture: pytest.fail("OCR ran"))
    rows = TABLE + [(f"Barang {name}", str(7 * number), str(1500 * number)) for number, name in enumerate("ABCDEFGHIJ", 2)]
    picture, cells = _table_picture(rows)
    zoom = 612 / 850
    layer = [(round(x * zoom, 1), round(792 - (y + 24) * zoom, 1), 18, value) for x, y, value in cells]
    for name in ("clear", "worn"):
        markdown = _convert(_pdf_with_picture(tmp_path / f"{name}.pdf", picture, (0, 0, 612, 792), *layer)).markdown
        assert all("| " + " | ".join(row) + " |" in markdown for row in rows), name
        ImageDraw.Draw(picture).rectangle((790, 330, 810, 490), fill="white")  # a part of the right border


def test_a_scanned_page_of_numbers_is_not_read_again(tmp_path, monkeypatch):
    from document_converter.converters import ocr
    monkeypatch.setattr(ocr, "recognize_text", lambda picture: pytest.fail("OCR ran"))
    layer = [(60 + 90 * column, 740 - 20 * row, 11, f"{row}.{column}5 l{row}O") for row in range(30) for column in range(5)]
    _convert(_pdf_with_picture(tmp_path / "chart.pdf", _page(), (0, 0, 612, 792), *layer, mode=3))


def test_a_broken_text_layer_of_a_scan_is_replaced(tmp_path):
    lines = [f"Baris isi surat nomor {number} yang cukup panjang" for number in range(1, 16)]
    zoom = 612 / 850
    for broken, is_read_again in (("8ar1s i;i sur~t n0m•r %d y4ng ct,kup pa|ljang", True), ("Baris isi surat nomor %d yang cukup panjang", False)):
        layer = [(80 * zoom, round(792 - (124 + 60 * number) * zoom), 18, broken % (number + 1)) for number in range(15)]
        layer.append((60, 30, 14, "Makassar, 2 Mei 2026"))  # too faint to be seen in the picture
        result = _convert(_pdf_with_picture(tmp_path / "scan.pdf", _page(lines), (0, 0, 612, 792), *layer, mode=3))
        assert all(line in result.markdown for line in lines) and "8ar1s" not in result.markdown
        assert "Makassar, 2 Mei 2026" in result.markdown
        assert any("OCR" in warning for warning in result.warnings) == is_read_again


def test_capitals_and_accents_of_a_text_layer_are_sound():
    from document_converter.converters.pdf_scans import _share_of_sound_words
    for text in ("ÖĞRENCİNİN ADI VE SOYADI DOĞUM YERİ ÜNİVERSİTESİ", "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM Độc lập",
                 "SPÓŁKA ŻEGLUGA ŁÓDŹ Zażółć", "Cafe\u0301 de\u0301ja\u0300 vu e\u0301te\u0301"):
        assert _share_of_sound_words(" ".join([text] * 30)) > 0.9, text
    assert _share_of_sound_words("8ar1s i;i sur~t n0m•r y4ng ct,kup pa|ljang " * 30) < 0.5
