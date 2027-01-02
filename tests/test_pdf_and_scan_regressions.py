"""Hidden and damaged text of a PDF is announced, scans are read as they look, and the release takes only known packages."""
from pathlib import Path
import re
import time
import zlib

import pytest
from PIL import Image, ImageDraw, ImageFont

from document_converter.converters import fast_pdf_objects
from document_converter.converters.ocr import _correct_look_alikes
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter

ROOT = Path(__file__).resolve().parents[1]


def convert(path):
    return ConverterRouter(options=ConversionOptions(pdf_mode="text", metadata_mode="omit", encoding="auto")).convert(path)


def stream(entries, data):
    return b"<< %s /Length %d >>\nstream\n%s\nendstream" % (entries, len(data), data)


def text(x, y, value):
    return f"BT /F1 11 Tf 1 0 0 1 {x} {y} Tm ({value}) Tj ET\n".encode()


def pdf(path, pages, page_entries=b"", resources=b"", catalog=b"", extra=b"<< >>"):
    """Every page is its drawing commands, or a whole stream object; ``extra`` is object 4, a layer is object 5."""
    kids = [10 + 2 * number for number in range(len(pages))]
    objects = {1: b"<< /Type /Catalog /Pages 2 0 R %s >>" % catalog, 3: b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
               2: b"<< /Type /Pages /Kids [%s] /Count %d >>" % (b" ".join(b"%d 0 R" % kid for kid in kids), len(kids)), 4: extra,
               5: b"<< /Type /OCG /Name (Old) >>"}
    for kid, content in zip(kids, pages):
        objects[kid] = (b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 800] /Resources << /Font << /F1 3 0 R >> %s >> "
                        b"/Contents %d 0 R %s >>" % (resources, kid + 1, page_entries))
        objects[kid + 1] = content if content.startswith(b"<<") else stream(b"", content)
    data, places = bytearray(b"%PDF-1.5\n"), {}
    for number, body in objects.items():
        places[number] = len(data)
        data += b"%d 0 obj\n%s\nendobj\n" % (number, body)
    start = len(data)
    data += b"xref\n0 1\n0000000000 65535 f \n" + b"".join(b"%d 1\n%010d 00000 n \n" % place for place in places.items())
    path.write_bytes(data + b"trailer << /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF" % (max(objects) + 1, start))
    return convert(path)


def lines(count, start=1):
    return b"".join(text(60, 760 - 14 * number, f"Line {start + number} tells what the committee wrote in the year {1900 + 7 * number}.") for number in range(count))


@pytest.mark.parametrize("content, options", [
    (b"BT 3 Tr ET\n" + text(60, 300, "The old price was 900 euro.") + b"BT 0 Tr ET\n", {}),
    (b"/OC /L1 BDC\n" + text(60, 300, "The old price was 900 euro.") + b"EMC\n",
     {"resources": b"/Properties << /L1 5 0 R >>", "catalog": b"/OCProperties << /OCGs [5 0 R] /D << /OFF [5 0 R] >> >>"}),
    (text(60, 12, "The old price was 900 euro."), {"page_entries": b"/CropBox [0 40 600 800]"}),
], ids=["invisible letters", "layer that is off", "outside the page"])
def test_text_that_is_not_visible_in_a_pdf_is_announced(tmp_path, content, options):
    result = pdf(tmp_path / "hidden.pdf", [lines(10) + content], **options)
    assert "The old price was 900 euro." in result.markdown
    assert any(note.startswith("1 page(s) hold text that is not visible") for note in result.warnings)


def test_only_the_page_with_hidden_text_counts(tmp_path):
    """Not a layer that is on, and not a scan: its text layer is invisible as well, but the picture shows the text."""
    picture = stream(b"/Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceGray /BitsPerComponent 8", b"\xff" * 64)
    layer = b"/OC /L1 BDC\n" + text(60, 300, "Shown in the layer that is on.") + b"EMC\n"
    invisible = b"BT 3 Tr ET\n" + lines(20)
    result = pdf(tmp_path / "three.pdf", [lines(10) + layer, b"q 600 0 0 800 0 0 cm /X Do Q\n" + invisible, lines(10) + invisible],
                 resources=b"/XObject << /X 4 0 R >> /Properties << /L1 5 0 R >>", extra=picture,
                 catalog=b"/OCProperties << /OCGs [5 0 R] /D << /ON [5 0 R] >> >>")
    assert "Shown in the layer that is on." in result.markdown
    assert any(note.startswith("1 page(s) hold text that is not visible") for note in result.warnings)


OLD_PRICE = text(60, 300, "The old price was 900 euro.")
IN_LAYER = b"/OC /L1 BDC\n" + OLD_PRICE + b"EMC\n"
OFF = b"/OCProperties << /OCGs [5 0 R] /D << /OFF [5 0 R] >> >>"


def form(entries, data, resources=b""):
    return stream(b"/Type /XObject /Subtype /Form /BBox [0 0 600 800] /Resources << /Font << /F1 3 0 R >> %s >> %s" % (resources, entries), data)


@pytest.mark.parametrize("content, resources, extra, catalog, hidden", [
    (IN_LAYER, b"/Properties << /L1 5 0 R >>", b"<< >>", b"/OCProperties << /OCGs [5 0 R] /D << /BaseState /OFF >> >>", True),
    (IN_LAYER, b"/Properties << /L1 4 0 R >>", b"<< /Type /OCMD /OCGs [5 0 R] >>", OFF, True),
    (b"/X Do\n", b"/XObject << /X 4 0 R >>", form(b"/OC 5 0 R", OLD_PRICE), OFF, True),
    (b"/X Do\n", b"/XObject << /X 4 0 R >>", form(b"", IN_LAYER, b"/Properties << /L1 5 0 R >>"), OFF, True),
    (b"/X Do\n", b"/XObject << /X 4 0 R >> /Properties << /L1 5 0 R >>", form(b"", IN_LAYER, b"/Properties << /L1 6 0 R >>"), OFF, False),
], ids=["all layers off", "membership of a layer", "form in a layer", "layer inside a form", "same name for another layer"])
def test_every_way_to_write_a_layer_that_is_off_is_noticed(tmp_path, content, resources, extra, catalog, hidden):
    result = pdf(tmp_path / "layer.pdf", [lines(10) + content], resources=resources, extra=extra, catalog=catalog)
    assert "The old price was 900 euro." in result.markdown
    assert any("text that is not visible" in note for note in result.warnings) == hidden


@pytest.mark.parametrize("content, page_entries", [
    (b"BT 3 Tr ET\n" + text(60, 300, " " * 40) + b"BT 0 Tr ET\n", b""),
    (b"q 500 0 0 300 40 200 cm /X Do Q\nBT 3 Tr ET\n" + text(60, 300, "Words that the picture shows.") + b"BT 0 Tr ET\n", b""),
    (text(60, 300, "Shown on the page."), b"/CropBox [0 0 0 0]"),
], ids=["invisible spaces", "text layer of a picture", "empty crop box"])
def test_a_page_of_which_every_letter_is_seen_gets_no_note(tmp_path, content, page_entries):
    picture = stream(b"/Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceGray /BitsPerComponent 8", b"\xff" * 64)
    result = pdf(tmp_path / "seen.pdf", [lines(10) + content], page_entries, b"/XObject << /X 4 0 R >>", extra=picture)
    assert "Line 10 tells" in result.markdown
    assert not any("not visible" in note for note in result.warnings)


def test_a_hidden_comment_of_a_pdf_is_announced(tmp_path):
    comment = b"/Annots [<< /Type /Annot /Subtype /Text /F %d /Rect [60 300 80 320] /Contents (Offer them less) >>]"
    for flags, hidden in ((2, True), (4, False)):
        result = pdf(tmp_path / f"comment{flags}.pdf", [lines(10)], comment % flags)
        assert "Offer them less" in result.markdown
        assert any("text that is not visible" in note for note in result.warnings) == hidden

def test_a_lone_amount_at_the_foot_of_a_page_is_no_page_number(tmp_path):
    letter = pdf(tmp_path / "letter.pdf", [lines(10) + text(60, 60, "Outstanding balance in EUR") + text(60, 40, "4711")])
    assert "4711" in letter.markdown
    book = pdf(tmp_path / "book.pdf", [lines(10, 20 * number) + text(300, 40, str(1200 + number)) for number in range(3)])
    assert not re.search(r"120\d", book.markdown)  # these follow the pages


@pytest.mark.parametrize("last, kept", [("450", True), ("1", False)])
def test_a_bare_number_at_the_foot_stays_if_it_does_not_count_the_pages(tmp_path, last, kept):
    assert (last in pdf(tmp_path / "a.pdf", [lines(8) + text(300, 30, last)]).markdown.split("\n")) is kept


def test_a_damaged_page_of_a_pdf_is_named(tmp_path):
    packed = bytearray(zlib.compress(lines(45)))
    sound = stream(b"/Filter /FlateDecode", bytes(packed))
    assert not any("damaged" in note for note in pdf(tmp_path / "sound.pdf", [sound] * 3).warnings)
    packed[len(packed) // 2] ^= 8
    result = pdf(tmp_path / "damaged.pdf", [sound, stream(b"/Filter /FlateDecode", bytes(packed)), sound])
    assert any(note.startswith("PDF page(s) 2 are damaged") for note in result.warnings)


def test_a_page_that_is_cut_off_is_named(tmp_path):
    packed = zlib.compress(lines(45))
    for name, data, damaged in (("cut", packed[:len(packed) // 2], True), ("whole", packed[:-4], False)):  # whole, without its checksum
        result = pdf(tmp_path / f"{name}.pdf", [stream(b"/Filter /FlateDecode", data), lines(10)])
        assert "Line 1 tells" in result.markdown and ("Line 45 tells" in result.markdown) != damaged
        assert any(note.startswith("PDF page(s) 1 are damaged") for note in result.warnings) == damaged


def test_a_large_damaged_page_is_read_in_seconds(tmp_path):
    packed = bytearray(zlib.compress(lines(45) + b" " * 12_000_000, 9))
    packed[-1] ^= 1
    start = time.perf_counter()
    result = pdf(tmp_path / "large.pdf", [stream(b"/Filter /FlateDecode", bytes(packed))])
    assert time.perf_counter() - start < 5
    assert "Line 45 tells" in result.markdown


def test_a_page_that_unpacks_to_more_than_the_limit_is_cut_and_named(tmp_path, monkeypatch):
    monkeypatch.setattr(fast_pdf_objects, "MAX_UNZIPPED_BYTES", 100_000, raising=False)
    packed = zlib.compress(lines(45) + b" " * 1_000_000 + text(60, 40, "Behind the limit"))
    result = pdf(tmp_path / "bomb.pdf", [stream(b"/Filter /FlateDecode", packed), lines(10)])
    assert "Line 45 tells" in result.markdown and "Behind the limit" not in result.markdown
    assert any(note.startswith("PDF page(s) 1 are damaged") for note in result.warnings)

def drawn(path, rows, font=None, turn=0, dashes=()):
    """A page of (x, y, value), saved as a picture that lies on its side after a turn."""
    page = Image.new("L", (850, 1100), "white")
    draw = ImageDraw.Draw(page)
    for x, y, value in rows:
        draw.text((x, y), value, fill="black", font=font or ImageFont.load_default(26))
    for y in dashes:
        for x in range(80, 760, 16):
            draw.line((x, y, x + 9, y), fill="black", width=2)
    page.rotate(turn, expand=True).save(path)
    return convert(path).markdown


GOODS = [(80, 80, "Nota penjualan toko bangunan"), *(
    (x, 170 + 60 * number, value) for number, row in enumerate((
        ("No", "Barang", "Jumlah"), ("1", "Semen putih", "7"), ("2", "Paku panjang", "3"), ("3", "Kuas besar", "1"),
        ("4", "Cat tembok", "5"), ("5", "Pipa air", "9"))) for x, value in zip((90, 200, 600), row))]


def test_a_page_on_its_side_keeps_its_lone_digits(tmp_path):
    upright = drawn(tmp_path / "upright.png", GOODS)
    assert re.search(r"1\W+Semen putih\W+7", upright)
    for turn in (90, 270):
        assert drawn(tmp_path / f"turned{turn}.png", GOODS, turn=turn).split("![")[0] == upright.split("![")[0]


def test_letters_that_look_alike_are_told_apart_by_their_word(tmp_path):
    try:
        font = ImageFont.truetype("arial.ttf", 30)  # its capital i and small L are the same stroke
    except OSError:
        pytest.skip("needs the font Arial of Windows")
    rows = ["Kantor: Jl. Merdeka No. 10", "Yth. Bapak/Ibu Guru", "Milik koperasi"]
    markdown = drawn(tmp_path / "letter.png", [(80, 100 + 70 * number, row) for number, row in enumerate(rows)], font)
    for row in rows:
        assert row in markdown


def test_units_and_names_that_are_read_right_stay_as_they_are(tmp_path):
    rows = ["Weight 12 lbs net", "Minyak goreng 5 ltr", "Kertas A4 10 lbr", "Follow us on LinkedIn", "PT BankInfo Nusantara", "Yth. Bapak/Ibu Guru"]
    markdown = drawn(tmp_path / "units.png", [(80, 100 + 70 * number, row) for number, row in enumerate(rows)])
    for row in rows:
        assert row in markdown


def test_chinese_lines_of_an_english_letter_stay(tmp_path):
    try:
        font = ImageFont.truetype("msyh.ttc", 30)
    except OSError:
        pytest.skip("needs the font Microsoft YaHei of Windows")
    letter = ["Dear Sir or Madam, thank you for your order", "of March. The goods left our warehouse and", "will arrive within three weeks. Please check",
              "the packages at once and tell us about any", "damage. The invoice is attached to this letter."]
    rows = ["\u4e2d\u56fd\u5de5\u5546\u94f6\u884c", *letter]
    markdown = drawn(tmp_path / "letter.png", [(80, 100 + 70 * number, row) for number, row in enumerate(rows)], font)
    assert "attached" in markdown
    assert rows[0] in markdown

def test_dashed_lines_of_a_receipt_are_not_read_as_chinese(tmp_path):
    for turn in (0, 90):
        markdown = drawn(tmp_path / f"receipt{turn}.png", GOODS, turn=turn, dashes=(140, 540, 600))
        assert "Cat tembok" in markdown and not re.search("[\u2e80-\u9fff]", markdown)


def test_the_release_installs_only_packages_whose_hash_is_known():
    for name in ("requirements.txt", "requirements-build.txt"):
        pins = re.findall(r"^[\w.-]+==\S+((?: \\\n    --hash=sha256:[0-9a-f]{64})*)$", (ROOT / name).read_text(encoding="utf-8"), re.M)
        assert len(pins) > 5 and all(pins), name
    for name in ("release.yml", "tests.yml"):
        workflow = (ROOT / ".github" / "workflows" / name).read_text(encoding="utf-8")
        installs = [line for line in workflow.splitlines() if "pip install" in line]
        assert installs and all("--require-hashes --only-binary :all:" in line for line in installs), name
    build = (ROOT / ".github" / "workflows" / "release.yml").read_text(encoding="utf-8").partition("\n  publish:")[0]
    assert "contents: read" in build and ": write" not in build  # packages run in this part


def test_letters_that_look_alike_are_only_changed_where_no_word_has_them():
    assert _correct_look_alikes("JI. MiIik lbu di lndonesia") == "Jl. Milik Ibu di Indonesia"
    for word in ("LinkedIn", "McIlroy", "MacIver", "clientId", "byIbn", "lbs", "ltr", "lhe", "ljudi", "l10n", "1o", "S2 2024", "o.k.", "3O2", "25o"):
        assert _correct_look_alikes(word) == word
    assert _correct_look_alikes("2oo6 20O 6o.ooo 92l26 l662. Page l of 3 S250,000") == "2006 200 60.000 92126 1662. Page 1 of 3 $250,000"
    # A digit is a letter only where the reader was not sure of it.
    for text, meant in (("CHICAG0 0UT L0g", "CHICAGO OUT Log"), ("wil1 12 1bs", "will 12 lbs"), ("SPEC1F1CATION C0NTR0L", "SPECIFICATION CONTROL"),
                        ("1st 20 LD50 A1 x1", "1st 20 LD50 A1 x1")):
        assert _correct_look_alikes(text, [0.6] * len(text)) == meant and _correct_look_alikes(text, [0.99] * len(text)) == text


def test_a_layer_that_is_off_is_noticed_over_a_picture_too(tmp_path):
    picture = stream(b"/Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceGray /BitsPerComponent 8", b"\xff" * 64)
    result = pdf(tmp_path / "a.pdf", [lines(10) + b"q 500 0 0 300 40 200 cm /X Do Q\n" + IN_LAYER],
                 resources=b"/XObject << /X 4 0 R >> /Properties << /L1 5 0 R >>", catalog=OFF, extra=picture)
    assert any("text that is not visible" in note for note in result.warnings)


def test_a_blank_page_with_an_empty_stream_is_not_damaged():
    before = fast_pdf_objects.damaged_stream_count[0]
    assert fast_pdf_objects._decompress_damaged(b"\n") == b"" and fast_pdf_objects.damaged_stream_count[0] == before
