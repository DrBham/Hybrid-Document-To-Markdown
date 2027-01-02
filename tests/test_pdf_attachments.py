"""Files attached to a PDF."""
import base64
from hashlib import md5
import re
import tracemalloc
import zlib
from io import BytesIO

import pytest
from pdfminer.arcfour import Arcfour
from PIL import Image

from document_converter.converters import pdf_attachments
from document_converter.converters.embedded_files import MAX_EMBEDDED_FILES
from document_converter.core import progress
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter
from document_converter.services.picture_export import export_with_pictures


def stream(data, more=b"", flate=True):
    data = zlib.compress(data) if flate else data
    return b"<< %s /Length %d %s >>\nstream\n%s\nendstream" % (b"/Filter /FlateDecode" if flate else b"", len(data), more, data)


def spec(name, content, more=b""):
    return b"<< /Type /Filespec /F (%s) /EF << /F %d 0 R >> %s >>" % (name, content, more)


def pdf(objects, names=b"", catalog=b"", page=b"", text=b"Cover"):
    """A PDF of one page; ``names`` is the root of its list of files and ``objects`` start at 10."""
    parts = {1: b"<< /Type /Catalog /Pages 2 0 R /Names << /EmbeddedFiles %s >> %s >>" % (names or b"<< >>", catalog),
             2: b"<< /Type /Pages /Kids [4 0 R] /Count 1 >>", 3: b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
             4: b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 800] /Resources << /Font << /F1 3 0 R >> >> /Contents 5 0 R %s >>" % page,
             5: stream(b"BT /F1 12 Tf 72 700 Td (%s) Tj ET" % text), **objects}
    data, places = bytearray(b"%PDF-1.7\n"), {}
    for number, body in parts.items():
        places[number] = len(data)
        data += b"%d 0 obj\n%s\nendobj\n" % (number, body)
    start = len(data)
    data += b"xref\n0 1\n0000000000 65535 f \n" + b"".join(b"%d 1\n%010d 00000 n \n" % place for place in places.items())
    return bytes(data + b"trailer << /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF" % (max(parts) + 1, start))


def attached(*files):
    """A PDF with these (name, stream) on its list."""
    objects = {}
    for number, (name, content) in enumerate(files):
        objects |= {10 + 2 * number: spec(name, 11 + 2 * number), 11 + 2 * number: content}
    return pdf(objects, b"<< /Names [%s] >>" % b" ".join(b"(%05d) %d 0 R" % (number, number) for number in list(objects)[::2]))


@pytest.fixture
def convert(tmp_path):
    def run(data, password=None):
        (tmp_path / "a.pdf").write_bytes(data)
        options = ConversionOptions(pdf_mode="images", metadata_mode="omit", encoding="auto")
        result = ConverterRouter(options=options, password=password).convert(tmp_path / "a.pdf")
        text, _, files = result.markdown.partition("## Embedded files\n\n")
        return text.removesuffix("\n\n---\n\n"), files, [note for note in result.warnings if not note.startswith(("Small drawings", "Links, filled"))]
    return run


def test_every_attached_file_comes_once(convert):
    inner = attached((b"deep.txt", stream(b"Deep inside")))
    text, files, notes = convert(pdf({
        10: spec(b"C:/Users/Rina/budget.csv", 11, b"/Desc (Numbers\\nof <b>June)"), 11: stream(b"Item,Price\nPen,2500"),
        12: spec(b"setup.exe", 13), 13: stream(b"MZ"), 14: spec(b"Press Quality.joboptions", 15), 15: stream(b"<< >>"),
        16: spec(b"inner.pdf", 17), 17: stream(inner), 18: spec(b"factur-x.xml", 19, b"/Desc (factur-x.xml)"), 19: stream(b"<Invoice/>"),
        20: b"<< /Type /Annot /Subtype /FileAttachment /Rect [9 9 20 20] /Contents (see this) /FS 21 0 R >>",
        21: spec(b"note", 22), 22: stream(b"On the page", b"/Subtype /text#2Fplain"), 23: spec(b"data.csv", 24), 24: stream(b"a,b\n1,2"),
        25: b"<< /Type /Annot /Subtype /FileAttachment /Rect [9 9 20 20] /FS 10 0 R >>"},
        b"<< /Kids [<< /Names [(a) 10 0 R (b) 12 0 R (c) 14 0 R] >> << /Names [(d) 16 0 R] >>] >>",
        b"/AF [18 0 R 10 0 R]", b"/AF [23 0 R] /Annots [20 0 R 25 0 R]"))
    assert text == "<!-- Page 1 -->\n\nCover\n\nComments:\n- Attached file: note (see this)\n- Attached file: budget.csv"
    assert files == ("### budget.csv\n\nDescription: Numbers of \\<b>June\n\n| Item | Price |\n| --- | --- |\n| Pen | 2500 |\n\n"
                     "### setup.exe\n\n[Not converted]\n\n"
                     "### inner.pdf\n\n<!-- Page 1 -->\n\nCover\n\n---\n\n#### Embedded files\n\n##### deep.txt\n\nDeep inside\n\n"
                     "### factur-x.xml\n\n[Not converted]\n\n### data.csv\n\n| a | b |\n| --- | --- |\n| 1 | 2 |\n\n### note\n\nOn the page")
    assert notes == ["Files attached to this PDF were not converted: setup.exe, factur-x.xml."]


def test_a_cover_page_without_text_is_not_a_file_without_text(convert):
    text, files, notes = convert(pdf({10: spec(b"a.txt", 11), 11: stream(b"Words")}, b"<< /Names [(a) 10 0 R] >>", text=b""))
    assert text == "" and files == "### a.txt\n\nWords" and notes == ["No text was found on the pages of this PDF."]


def test_only_the_settings_of_a_print_program_are_not_worth_a_word(convert):
    assert convert(attached((b"Press Quality.joboptions", stream(b"<< >>")))) == ("<!-- Page 1 -->\n\nCover", "", [])


def test_wrong_places_of_objects_cost_neither_the_pages_nor_the_files(convert):
    data = re.sub(rb"\d{10}(?= 00000 n)", lambda place: b"%010d" % (int(place[0]) + 7), attached((b"a.txt", stream(b"Words"))))
    assert convert(data) == ("<!-- Page 1 -->\n\nCover", "### a.txt\n\nWords", [])


@pytest.mark.parametrize("old, new", [(b"/Contents (see", b"/Contents 5 /X (see"), (b"[0 0 600 800]", b"[0 0 600]")])
def test_a_damaged_note_or_page_size_costs_no_text(convert, old, new):
    data = pdf({20: b"<< /Type /Annot /Subtype /Text /Rect [9 9 20 20] /Contents (see this) >>"}, page=b"/Annots [20 0 R]")
    assert "- see this" in convert(data)[0]
    text, _, notes = convert(data.replace(old, new))
    assert "Cover" in text and "plain text was extracted" in notes[0]


@pytest.mark.parametrize("content", [
    stream(b"All words").replace(b"/Length ", b"/Length 9"), stream(b"All words", flate=False).replace(b"/Length 9", b"/Length 3"),
    stream(b"All words", flate=False).replace(b"/Length 9", b"/Length 9000"), stream(b"All words", flate=False).replace(b"/Length 9", b""),
    stream(b"All words", b"/Params << /Size 999999999999 >>"), stream(b"All words", b"/DecodeParms 3 0 R"),
    b"<< /Filter /FlateDecode >>\nstream\n" + zlib.compress(b"All words")[:-4] + b"\nendstream",
], ids=["length", "short", "long", "no length", "size", "settings elsewhere", "no checksum"])
def test_a_file_is_whole_whatever_the_pdf_says_about_it(convert, content):
    assert convert(attached((b"a.txt", content)))[1:] == ("### a.txt\n\nAll words", [])


def test_damage_costs_only_the_file_itself(convert):
    lines = zlib.compress(b"".join(b"Line %d\n" % number for number in range(9000)))
    _, files, notes = convert(attached(
        (b"lost.txt", stream(b"locked with a key", b"/Filter /FlateDecode", flate=False)), (b"cut.txt", stream(lines[:-5000], b"/Filter /FlateDecode", flate=False)),
        (b"rows.txt", stream(b"\2ab\2\1\1", b"/DecodeParms << /Predictor 12 /Columns 2 >>")),
        (b"bad.xlsx", stream(b"PK\3\4 no workbook")), (b"gone.txt", b"<< >>"), (b"good.txt", stream(b"All words"))))
    assert "### lost.txt\n\n[Not converted]\n\n### cut.txt\n\nLine 0" in files and "Line 2000" in files
    assert files.endswith("### rows.txt\n\n[Not converted]\n\n### bad.xlsx\n\n[Not converted]\n\n### gone.txt\n\n[Not converted]\n\n### good.txt\n\nAll words")
    assert [note.partition(":")[0] for note in notes] == ["lost.txt", "cut.txt", "rows.txt", "bad.xlsx", "gone.txt"] and "part of it" in notes[1]
    data = attached((b"away.txt", stream(b"Words")), (b"good.txt", stream(b"All words")))
    data = re.sub(rb"(\n11 1\n)\d{10}", rb"\g<1>-000000009", data)  # a place in front of the file
    assert convert(data)[1] == "### away.txt\n\n[Not converted]\n\n### good.txt\n\nAll words"
    data = pdf({10: b"<< /F (away.txt) /EF 11 0 R >>", 11: b"<< >>", 12: spec(b"good.txt", 13), 13: stream(b"All words")},
               b"<< /Kids [11 0 R << /Names [(a) 10 0 R (b) 11 0 R (c) 12 0 R] >>] >>")
    data = re.sub(rb"(\n11 1\n)\d{10}", rb"\g<1>-000000009", data)
    assert convert(data)[1] == "### away.txt\n\n[Not converted]\n\n### b\n\n[Not converted]\n\n### good.txt\n\nAll words"


def test_a_virus_scanner_can_take_an_attached_file_away(convert, monkeypatch):
    monkeypatch.setattr(pdf_attachments, "_save_attached_files", lambda *given, saved=pdf_attachments._save_attached_files: [file[2].unlink() or file if "bad" in file[0] else file for file in saved(*given)])
    _, files, notes = convert(attached((b"bad.txt", stream(b"Words")), (b"bad.png", stream(b"Words")), (b"good.txt", stream(b"All words"))))
    assert files == "### bad.txt\n\n[Not converted]\n\n### bad.png\n\n[Not converted]\n\n### good.txt\n\nAll words" and len(notes) == 2


@pytest.mark.parametrize("password", ["", "geheim"])
def test_attached_files_of_a_locked_pdf_are_read(convert, password):
    padding = bytes.fromhex("28BF4E5E4E758A4164004E56FFFA01082E2E00B6D0683E802F0CA9FE6453697A")
    user = (password.encode() + padding)[:32]
    owner = Arcfour(md5(padding).digest()[:5]).process(user)
    key = md5(user + owner + (0xFFFFFFFC).to_bytes(4, "little") + bytes(16)).digest()[:5]

    def lock(number, data):
        return Arcfour(md5(key + number.to_bytes(3, "little") + bytes(2)).digest()[:10]).process(data)

    data = pdf({5: stream(lock(5, b"BT /F1 12 Tf 72 700 Td (Cover) Tj ET"), flate=False), 11: stream(lock(11, b"Secret words"), flate=False),
                10: spec(b"x) /UF <%s> /X (" % lock(10, b"secret.txt").hex().encode(), 11)}, b"<< /Names [(a) 10 0 R] >>")
    entry = b"/Encrypt << /Filter /Standard /V 1 /R 2 /P -4 /O <%s> /U <%s> >> /ID [<%s> <%s>] /Root 1 0 R" % (
        owner.hex().encode(), Arcfour(key).process(padding).hex().encode(), *[bytes(16).hex().encode()] * 2)
    assert convert(data.replace(b"/Root 1 0 R", entry), password or None) == ("<!-- Page 1 -->\n\nCover", "### secret.txt\n\nSecret words", [])


def test_attached_files_have_limits(convert, monkeypatch):
    monkeypatch.setattr(pdf_attachments, "MAX_FILE_SIZE_BYTES", 1_000_000)
    _, files, notes = convert(attached((b"bomb.txt", stream(b"\0" * 50_000_000)), *((b"%d.txt" % number, stream(b"Words")) for number in range(60))))
    assert files.count("Words") == MAX_EMBEDDED_FILES - 1 and files.count("[Not converted]") == 12 and "### 59.txt" in files
    assert notes == [pdf_attachments._TOO_LARGE_MESSAGE, "Files attached to this PDF were not converted: bomb.txt, 49.txt, 50.txt, 51.txt, 52.txt, 53.txt, 54.txt, "
                                      "55.txt, 56.txt, 57.txt and 2 more."]
    data = pdf({}, text=b"Level 0")
    for level in range(1, 6):
        data = pdf({10: spec(b"%d.pdf" % (level - 1), 11), 11: stream(data)}, b"<< /Names [(a) 10 0 R] >>", text=b"Level %d" % level)
    _, files, notes = convert(data)
    assert "Level 2" in files and "Level 1" not in files and "3 deep" in notes[0]


def test_the_work_on_files_that_are_too_large_counts(tmp_path):
    (tmp_path / "b.pdf").write_bytes(attached((b"a.txt", stream(b"Words")), (b"b.txt", stream(b"\0" * 3_000_000)), (b"c.txt", stream(b"Words"))))
    def notes():
        return [note for *_, note in pdf_attachments._save_attached_files(tmp_path / "b.pdf", tmp_path, ConversionOptions(max_uncompressed_bytes=1_000_000))]
    progress.start_document()
    assert notes() == ["", pdf_attachments._TOO_LARGE_MESSAGE, pdf_attachments._TOO_LARGE_MESSAGE]
    with progress.inside_embedded_file():
        progress.start_document()
        assert notes() == [pdf_attachments._TOO_LARGE_MESSAGE] * 3  # as a PDF inside that one: ten of them do not unpack ten times as much


def test_a_long_description_is_cut(convert):
    _, files, _ = convert(pdf({10: spec(b"a.txt", 11, b"/Desc 13 0 R"), 11: stream(b"Words"), 13: b"(" + b"word " * 300_000 + b")"}, b"<< /Names [(a) 10 0 R] >>"))
    assert len(files) < 11_000 and files.endswith("word\u2026\n\nWords")


def test_a_list_that_goes_in_circles_ends(convert):
    words = {13: spec(b"a.txt", 14), 14: stream(b"Words")}
    _, files, _ = convert(pdf({10: b"<< /Kids [10 0 R 12 0 R] >>", 12: b"<< /Kids [10 0 R] /Names [(a) 13 0 R] >>", **words}, b"10 0 R", b"/AF [14 0 R null 99 0 R 13 0 R]"))
    assert files == "### a.txt\n\nWords"
    assert convert(pdf({10: b"[<< /Kids 10 0 R >> << /Kids 10 0 R /Names [(a) 13 0 R] >>]", **words}, b"<< /Kids 10 0 R >>"))[1] == "### a.txt\n\nWords"
    assert convert(pdf({10: b"<< /Kids 10 0 R /Names [(a) 13 0 R] >>", **words}, b"10 0 R"))[1] == "### a.txt\n\nWords"
    assert convert(pdf({10: b"10 0 R", 12: b"15 0 R", 15: b"12 0 R", **words}, b"10 0 R", b"/AF [13 0 R]", b"/Annots 12 0 R"))[1] == "### a.txt\n\nWords"


def test_long_names_and_lists_of_notes_cost_little(convert, monkeypatch):
    lengths, real = [], pdf_attachments.decode_pdf_string
    monkeypatch.setattr(pdf_attachments, "decode_pdf_string", lambda text: lengths.append(len(text)) or real(text))
    for start, name in ((b"", b"a/" * 20_000 + b"b.txt"), (b"\xfe\xff", ("a/" * 20_000 + "b.txt").encode("utf-16-be"))):
        assert convert(pdf({10: spec(b"x) /UF <%s> /X (" % (start + name).hex().encode(), 11), 11: stream(b"Words")}, b"<< /Names [(a) 10 0 R] >>"))[1] == "### b.txt\n\nWords"
    assert 0 < max(lengths) <= 4002
    note = b"<< /Type /Annot /Subtype /FileAttachment /Rect [9 9 20 20] /FS 13 0 R >>"
    objects = {12: note, 13: spec(b"a.txt", 14), 14: stream(b"Words"), 15: b"<< /Type /Annot /Subtype /Square /Rect [9 9 20 20] >>"}
    monkeypatch.setattr(pdf_attachments, "MAX_ANNOTATIONS", 3)
    assert [convert(pdf(objects, page=b"/Annots [%s 12 0 R]" % (b"15 0 R " * count)))[1] for count in (2, 3)] == ["### a.txt\n\nWords", ""]


def test_a_damaged_picture_costs_only_itself(convert):
    text, files, _ = convert(attached((b"logo.png", stream(b"<a:b/>")), (b"b.png", stream(b"<svg>\xff<script>alert(1)</script></svg>")), (b"c.txt", stream(b"Words"))))
    assert "Cover" in text and files.endswith("### c.txt\n\nWords") and "### logo.png" in files


def test_files_that_only_pdfium_finds_are_named(convert, monkeypatch):
    monkeypatch.setattr(pdf_attachments, "_find_listed_files", lambda document: iter(()))
    assert convert(attached((b"C:/x/a.txt", stream(b"Words"))))[1:] == ("### a.txt\n\n[Not converted]", ["Files attached to this PDF were not converted: a.txt."])


def test_names_of_attached_files_are_plain_text(convert):
    name = "<feff" + "\u202e[a]\n(javascript:b)<i>.txt".encode("utf-16-be").hex() + ">"
    _, files, _ = convert(attached((b"x) /UF %s /X (" % name.encode(), stream(b"Words")), (b"x" * 250 + b".txt", stream(b"More"))))
    assert files == "### \\[a\\] (javascript:b)\\<i>.txt\n\nWords\n\n### " + "x" * 250 + ".txt\n\nMore"
    text, files, _ = convert(pdf({10: spec(b"x) /UF <fffe%s> /X (" % "r\xe9sum\xe9.txt".encode("utf-16-le").hex().encode(), 11), 11: stream(b"Words"),
                                  12: b"<< /Type /Annot /Subtype /FileAttachment /Rect [9 9 20 20] /FS 13 0 R >>",
                                  13: spec("\xfcber.txt".encode(), 14), 14: stream(b"More")}, b"<< /Names [(a) 10 0 R] >>", page=b"/Annots [12 0 R]"))
    assert text.endswith("- Attached file: \xfcber.txt") and files == "### r\xe9sum\xe9.txt\n\nWords\n\n### \xfcber.txt\n\nMore"


def test_attached_pictures_in_the_file_and_beside_it(convert, tmp_path):
    photo, scan, notes = BytesIO(), BytesIO(), Image.Exif()
    notes[0x10F] = "Rina's camera"
    Image.new("RGB", (30, 30), "red").save(photo, "JPEG", exif=notes)
    Image.new("L", (30, 30), 255).save(scan, "TIFF", save_all=True, append_images=[Image.new("L", (30, 30), 200)])
    _, files, _ = convert(attached((b"my photo.jpg", stream(photo.getvalue())), (b"scan.tif", stream(scan.getvalue())), (b"end.txt", stream(b"The end"))))
    picture = re.search(r"### my photo.jpg\n\n!\[my photo.jpg\]\(data:image/jpeg;base64,([^)]+)\)\n\n### scan.tif", files)
    assert b"Rina" in photo.getvalue() and b"Rina" not in base64.b64decode(picture[1])
    assert files.count("![Page ") == 2 and files.endswith("### end.txt\n\nThe end")
    assert export_with_pictures(files, tmp_path / "out.md") == 3
    assert "![my photo.jpg](out_files/image1.jpg)" in (tmp_path / "out.md").read_text("utf-8")


def test_an_attached_file_is_not_held_in_memory_and_keeps_the_page_count(convert, tmp_path):
    (tmp_path / "b.pdf").write_bytes(attached((b"a.txt", stream(b"x" * 20_000_000, flate=False))))
    told = []
    tracemalloc.start()
    try:
        (_, _, path, note), = pdf_attachments._save_attached_files(tmp_path / "b.pdf", tmp_path, ConversionOptions())
        peak = tracemalloc.get_traced_memory()[1]
        tracemalloc.stop()
        progress.listen(lambda *step: told.append(step))
        convert(attached((b"a.txt", stream(b"Words")), (b"b.txt", stream(b"Words"))))
    finally:
        tracemalloc.stop()
        progress.listen(None)
    assert note == "" and path.stat().st_size == 20_000_000 and peak < 5_000_000
    assert len(told) > 2 and set(told) == {(1, 1)}
