"""Values stand where the document shows them, and pictures look as they do there."""
import base64
import io
import re
import time

import pytest
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image, ImageDraw, ImageFont

from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter
from document_converter.services.picture_export import rewrite_image_uris


def convert(path, content=None):
    if content is not None:
        path.write_bytes(content if isinstance(content, bytes) else content.encode())
    options = ConversionOptions(pdf_mode="images", metadata_mode="omit", encoding="auto")
    return ConverterRouter(options=options).convert(path)


def stream(entries, data):
    return b"<< %s /Length %d >>\nstream\n%s\nendstream" % (entries, len(data), data)


def pdf(path, pages, extra=(), page_entries=b""):
    """Pages of drawing commands; ``extra`` are more objects, numbered from 10."""
    kids = [10 + len(extra) + 2 * number for number in range(len(pages))]
    objects = {1: b"<< /Type /Catalog /Pages 2 0 R >>", 3: b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
               2: b"<< /Type /Pages /Kids [%s] /Count %d >>" % (b" ".join(b"%d 0 R" % kid for kid in kids), len(kids)),
               **{10 + number: item for number, item in enumerate(extra)}}
    for kid, content in zip(kids, pages):
        objects[kid] = (b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 800] /Resources << /Font << /F1 3 0 R >> "
                        b"/XObject << /X 10 0 R >> >> /Contents %d 0 R %s >>" % (kid + 1, page_entries))
        objects[kid + 1] = stream(b"", content)
    data, places = bytearray(b"%PDF-1.4\n"), {}
    for number, body in objects.items():
        places[number] = len(data)
        data += b"%d 0 obj\n%s\nendobj\n" % (number, body)
    start = len(data)
    for number, place in places.items():
        data += b"" if number != 1 else b"xref\n0 1\n0000000000 65535 f \n"
        data += b"%d 1\n%010d 00000 n \n" % (number, place)
    path.write_bytes(data + b"trailer << /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF" % (max(objects) + 1, start))
    return convert(path)


def text(x, y, value, matrix="1 0 0 1"):
    return f"BT /F1 11 Tf {matrix} {x} {y} Tm ({value}) Tj ET\n".encode()


PROSE = b"".join(text(60, 560 - 14 * line, "The committee met in spring and agreed on the plan for the year.") for line in range(8))


def test_a_table_row_that_starts_in_a_later_column_stays_there(tmp_path):
    document = Document()
    table = document.add_table(rows=3, cols=4)
    for row, values in zip(table.rows, (("Item", "Jan", "Feb", "Mar"), ("Rent", "1", "2", "3"), ("", "", "20", "30"))):
        for cell, value in zip(row.cells, values):
            cell.text = value
    row = table.rows[2]._tr
    for cell in row.findall(qn("w:tc"))[:2]:
        row.remove(cell)
    properties = row.get_or_add_trPr()
    before, space = OxmlElement("w:gridBefore"), OxmlElement("w:wBefore")
    before.set(qn("w:val"), "2")
    space.set(qn("w:w"), "4000")
    space.set(qn("w:type"), "dxa")
    properties.extend([before, space])
    document.save(tmp_path / "a.docx")
    assert "|  |  | 20 | 30 |" in convert(tmp_path / "a.docx").markdown
    space.set(qn("w:w"), "100")  # an indent of 2 mm is no empty column
    document.save(tmp_path / "b.docx")
    markdown = convert(tmp_path / "b.docx").markdown
    assert re.search(r'colspan="3">\s*(<p>)?20', markdown) and "<td></td>" not in markdown


@pytest.mark.parametrize("left, row", [(4000, "|  |  | 20 |"), (200, None)])  # a row that is only indented gets no empty cell
def test_a_moved_row_of_an_rtf_table(tmp_path, left, row):
    markdown = convert(tmp_path / "a.rtf", r"""{\rtf1\ansi
\trowd\trgaph70\cellx2000\cellx4000\cellx6000\pard\intbl Item\cell Jan\cell Feb\cell\row
\trowd\trgaph70\trleft%d\cellx6000\pard\intbl 20\cell\row
\pard after\par}""" % left).markdown
    assert (row or '<tr><td colspan="4">20</td></tr>') in markdown


def test_raised_and_struck_text_of_a_character_style(tmp_path):
    document = Document()
    raised = document.styles.add_style("Raised", WD_STYLE_TYPE.CHARACTER)
    raised.font.superscript = True
    old = document.styles.add_style("Old", WD_STYLE_TYPE.CHARACTER)
    old.font.strike = True
    paragraph = document.add_paragraph("Capacity 10")
    paragraph.add_run("6", style="Raised")
    paragraph.add_run(" cells, pay ")
    paragraph.add_run("500", style="Old")
    paragraph.add_run(" now ")
    paragraph.add_run("600").font.double_strike = True
    document.save(tmp_path / "a.docx")
    assert "10<sup>6</sup> cells, pay ~~500~~ now ~~600~~" in convert(tmp_path / "a.docx").markdown


def test_contacts_blocks_and_embedded_content_of_a_page(tmp_path):
    result = convert(tmp_path / "a.html", """<!doctype html><meta charset=utf-8><header>Toko Budi</header><nav>Beranda</nav>
<main>Buka jam 8</main><details><summary>Berapa ongkirnya?</summary>Gratis.</details>
<p><a href="mailto:cs@toko.example">layanan kami</a> dan <a href="tel:+628123456">telepon</a>, <a href="tel:08123">0812-3</a></p>
<iframe src="https://video.example/v1" title="Video"></iframe>""")
    lines = result.markdown.splitlines()
    assert {"Toko Budi", "Beranda", "Buka jam 8", "Berapa ongkirnya?", "Gratis."} <= {line.strip() for line in lines}
    assert "[layanan kami](mailto:cs@toko.example) dan telepon (+628123456), 0812-3" in result.markdown
    assert "[Video](https://video.example/v1)" in result.markdown
    assert any("Embedded content" in note for note in result.warnings)


@pytest.mark.parametrize("charset, encoding, content", [
    ("Shift_JIS", "cp932", "東京の天気は晴れです。明日は雨が降るでしょう。"),
    ("windows-1250", "cp1250", "Zażółć gęślą jaźń, a potem łódź i świętość"),
])
def test_one_bad_byte_does_not_change_the_character_set(tmp_path, charset, encoding, content):
    result = convert(tmp_path / "a.html", f"<meta charset={charset}><p>".encode() + content.encode(encoding) + b"</p><p>\x81</p>")
    assert content in result.markdown and any("could not be read" in note for note in result.warnings)


def test_named_character_sets_that_python_does_not_know(tmp_path):
    for charset, encoding, content in (("iso-8859-8-i", "iso8859_8", "שלום עולם"), ("utf-16le", "utf-16-le", "Привет, мир"),
                                       ("x-mac-roman", "mac_roman", "Größe café")):
        body = base64.encodebytes(content.encode(encoding))
        mail = f"Subject: x\nContent-Type: text/plain; charset={charset}\nContent-Transfer-Encoding: base64\n\n".encode() + body
        assert content in convert(tmp_path / "a.eml", mail).markdown


def test_numbers_that_follow_the_page_are_not_always_page_numbers(tmp_path):
    pages = [text(60, 770, f"Invoice No. {1000 + number}") + PROSE + text(60, 200, f"Amount due {number * 17} EUR") + text(280, 20, f"Page {number}")
             for number in range(1, 5)]
    markdown = pdf(tmp_path / "a.pdf", pages, [b"<< >>"]).markdown
    assert all(f"Invoice No. {1000 + number}" in markdown for number in range(1, 5))
    assert not re.search(r"(?m)^Page \d", markdown)
    roman = ("", "VII", "VIII", "IX", "X")
    for head, foot in ((lambda number: f"Patient {2040 + number}", lambda number: f"Page {number}"),
                       (lambda number: "Clinic", lambda number: f"Receipt number: {310 + number}"),
                       (lambda number: f"Receipt INV-000{number}", lambda number: f"Certificate ID: {1000 + number}"),
                       (lambda number: f"DAFTAR SISWA KELAS {roman[number]}", lambda number: f"{1000 + number}/UN/2026 No. Sertifikat")):
        pages = [text(60, 770, head(number)) + PROSE + text(60, 200, f"Result {number * 17}") + text(280, 20, foot(number))
                 for number in range(1, 5)]
        markdown = pdf(tmp_path / "b.pdf", pages, [b"<< >>"]).markdown
        assert all(line in markdown for number in range(1, 5) for line in (head(number), foot(number)) if "Page" not in line)
    for left, right in (("Daily report", "{} March 2026"), ("Invoice No.", "10{}")):
        pages = [text(60, 770, left) + text(400, 770, right.format(9 + number)) + PROSE for number in range(1, 5)]
        markdown = pdf(tmp_path / "c.pdf", pages, [b"<< >>"]).markdown
        assert all(right.format(9 + number) in markdown for number in range(1, 5))


def test_vertical_headings_of_a_table_read_forwards(tmp_path):
    xs, ys = [60, 200, 280, 360], [700, 610, 585, 560]
    lines = b"1 w\n" + b"".join(b"%d 700 m %d 560 l S\n" % (x, x) for x in xs) + b"".join(b"60 %d m 360 %d l S\n" % (y, y) for y in ys)
    body = text(65, 650, "Region") + text(245, 615, "Population", "0 1 -1 0") + text(325, 615, "Income tax", "0 1 -1 0")
    body += b"".join(text(x + 5, y - 17, value) for y, row in zip(ys[1:], (("North", "120", "44"), ("South", "240", "51"))) for x, value in zip(xs, row))
    assert "| Region | Population | Income tax |" in pdf(tmp_path / "a.pdf", [lines + body + PROSE.replace(b"1 0 0 1 60 5", b"1 0 0 1 60 4")], [b"<< >>"]).markdown


def test_what_stamps_and_signatures_of_a_pdf_show(tmp_path):
    looks = [stream(b"/Type /XObject /Subtype /Form /BBox [0 0 220 18] /Resources << /Font << /F1 3 0 R >> >>",
                    b"BT /F1 11 Tf 2 5 Td (%s) Tj ET" % value) for value in (b"Signed by Siti Rahma", b"PAID 24 DEC 2026")]
    marks = [b"<< /Type /Annot /Subtype /Widget /FT /Sig /T (signature) /F 4 /Rect [200 640 420 658] /AP << /N 10 0 R >> >>",
             b"<< /Type /Annot /Subtype /Stamp /F 4 /Rect [200 400 420 418] /AP << /N 11 0 R >> >>",
             b"<< /Type /Annot /Subtype /FileAttachment /Rect [10 10 20 20] /FS << /Type /Filespec /F (annex.xlsx) >> >>"]
    markdown = pdf(tmp_path / "a.pdf", [text(60, 645, "Signature") + text(60, 700, "Contract")], looks + marks, b"/Annots [12 0 R 13 0 R 14 0 R]").markdown
    assert "Signed by Siti Rahma" in markdown and "PAID 24 DEC 2026" in markdown and "annex.xlsx" in markdown


def arrow(mode="RGB", back="white"):
    picture = Image.new(mode, (200, 200), back)
    draw = ImageDraw.Draw(picture)
    draw.polygon([(60, 10), (110, 90), (10, 90)], fill="black")
    draw.rectangle((45, 90, 75, 190), fill="black")
    draw.ellipse((140, 140, 190, 190), fill="black")
    return picture


@pytest.mark.parametrize("kind", ["stencil", "upside down", "masked"])
def test_pictures_of_a_pdf_look_as_on_the_page(tmp_path, kind):
    size, jpeg = b"/Type /XObject /Subtype /Image /Width 200 /Height 200 ", io.BytesIO()
    photo = size + b"/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode "
    matrix = b"200 0 0 200 60 580"
    if kind == "stencil":
        objects = [stream(size + b"/ImageMask true /BitsPerComponent 1", arrow("1", 1).tobytes())]
    elif kind == "upside down":
        arrow().transpose(Image.Transpose.FLIP_TOP_BOTTOM).save(jpeg, "JPEG", quality=90)
        objects, matrix = [stream(photo, jpeg.getvalue())], b"200 0 0 -200 60 780"
    else:
        Image.new("RGB", (200, 200), (0, 0, 60)).save(jpeg, "JPEG", quality=90)
        clear = arrow("L").point(lambda value: 255 - value).tobytes()
        objects = [stream(photo + b"/SMask 11 0 R", jpeg.getvalue()), stream(size + b"/ColorSpace /DeviceGray /BitsPerComponent 8", clear)]
    markdown = pdf(tmp_path / "a.pdf", [b"q %s cm /X Do Q\n" % matrix + PROSE], objects).markdown
    found = re.search(r"data:image/\w+;base64,([A-Za-z0-9+/=]+)", markdown)
    picture = Image.open(io.BytesIO(base64.b64decode(found[1]))).convert("RGBA")
    shown = Image.alpha_composite(Image.new("RGBA", picture.size, "white"), picture).convert("L").resize((20, 20)).tobytes()
    wanted = arrow().convert("L").resize((20, 20)).tobytes()
    assert sum(abs(a - b) for a, b in zip(shown, wanted)) / 400 < 20


def scan(rows, path):
    page = Image.new("RGB", (850, 1100), "white")
    draw = ImageDraw.Draw(page)
    for y, pieces in rows:
        for x, value, size in pieces:
            draw.text((x, y), value, fill="black", font=ImageFont.load_default(size), anchor="ls")
    page.save(path, dpi=(100, 100))
    return convert(path).markdown.splitlines()


def test_a_value_in_larger_print_stays_beside_its_label(tmp_path):
    rows = [("Nama pemesan:", "Siti Rahma"), ("Alamat:", "Bandung"), ("Jumlah bayar:", "2.450.000")]
    page = [(200 + 70 * number, [(80, label, 22), (330, value, 34)]) for number, (label, value) in enumerate(rows)]
    page += [(500 + 40 * number, [(80, "Mohon periksa kembali data di atas sebelum tanda tangan.", 24)]) for number in range(3)]
    lines = scan(page, tmp_path / "a.png")
    assert all(any(label[:-1] in line and value in line for line in lines) for label, value in rows), lines


def test_the_prices_of_a_receipt_stay_beside_the_goods(tmp_path):
    rows = [("AQUA 600ML", "15.500"), ("ROTI TAWAR", "28.500"), ("TEH BOTOL", "4.800"), ("SUSU SEGAR", "22.000"),
            ("TOTAL", "70.800"), ("TUNAI", "100.000"), ("KEMBALI", "29.200")]
    lines = scan([(120 + 45 * number, [(80, label, 24), (640, value, 24)]) for number, (label, value) in enumerate(rows)], tmp_path / "a.png")
    assert all(any(label in line and value in line for line in lines) for label, value in rows), lines


def test_saving_a_line_full_of_brackets_is_quick():
    started = time.process_time()
    data = "![a](data:image/png;base64,QUJD)"
    assert rewrite_image_uris("![" * 40_000 + "\n" + "![" * 4_000 + data, lambda uri: "a.png").endswith("![a](a.png)")
    assert time.process_time() - started < 2


def test_the_note_mark_of_a_book_is_not_part_of_the_number(tmp_path):
    from zipfile import ZipFile
    with ZipFile(tmp_path / "a.epub", "w") as book:
        book.writestr("mimetype", "application/epub+zip")
        book.writestr("META-INF/container.xml", '<container xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles>'
                      '<rootfile full-path="b.opf" media-type="application/oebps-package+xml"/></rootfiles></container>')
        book.writestr("b.opf", '<package xmlns="http://www.idpf.org/2007/opf"><manifest><item id="c" href="c.xhtml" '
                      'media-type="application/xhtml+xml"/></manifest><spine><itemref idref="c"/></spine></package>')
        book.writestr("c.xhtml", '<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops"><body><p>The law of '
                      '1990<a epub:type="noteref" href="#n">1</a> stands.</p><p id="n">Note.</p></body></html>')
    assert "1990<sup>1</sup> stands" in convert(tmp_path / "a.epub").markdown
