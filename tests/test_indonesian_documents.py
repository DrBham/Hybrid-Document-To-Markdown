"""Layouts of Indonesian laws, decrees, letters, forms and theses."""
from zipfile import ZipFile

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pdfminer.fontmetrics import FONT_METRICS

from test_legacy_word import word

from document_converter.converters.layout_pdf import _line_facts
from document_converter.converters.pdf_tables import _repair_cell_text
from document_converter.converters.pdf_text import _finish, _font_style, _join_lines
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter
from tools.q5_corpus import make_pdf

WIDTHS = FONT_METRICS["Helvetica"][1]
LEFT, RIGHT = 72, 523


def width(text, size=12):
    return sum(WIDTHS[c] for c in text) * size / 1000


class Page:
    """Sets justified text word by word, as Word does."""

    def __init__(self, y=740, step=16):
        self.y, self.step, self.commands = y, step, []

    def at(self, x, text, y=None):
        text = text.replace("(", r"\(").replace(")", r"\)")
        self.commands.append(f"BT /F1 12 Tf {x:.2f} {self.y if y is None else y} Td ({text}) Tj ET")

    def row(self, *cells):
        for x, text in cells:
            self.at(x, text)
        self.y -= self.step

    def centre(self, *lines):
        for line in lines:
            self.row(((LEFT + RIGHT - width(line)) / 2, line))

    def text(self, text, x=LEFT, first=None):
        line, start = [], x if first is None else first
        words = text.split()
        for word, after in zip(words, words[1:] + [None]):
            line.append(word)
            natural = sum(map(width, line)) + 3.4 * (len(line) - 1)
            if after and start + natural + 3.4 + width(after) <= RIGHT:
                continue
            space = (RIGHT - start - sum(map(width, line))) / (len(line) - 1) if after and len(line) > 1 else 3.4
            for part in line:
                self.at(start, part)
                start += width(part) + space
            line, start = [], x
            self.y -= self.step

    def item(self, mark, text, x=LEFT, hang=28):
        self.at(x, mark)
        self.text(text, x + hang)


def convert(path, *pages):
    if pages:
        make_pdf(path, ["\n".join(page.commands) for page in pages])
    return ConverterRouter(options=ConversionOptions(pdf_mode="text", metadata_mode="omit", text_mode="readable")).convert(path).markdown


def test_divisions_of_a_law_are_headings_and_a_reference_stays_in_its_sentence(tmp_path):
    page = Page()
    page.centre("BAB I", "KETENTUAN UMUM", "Bagian Kesatu", "Umum", "Pasal 1")
    page.text("Peraturan ini mengatur pengelolaan arsip.")
    page.centre("Pasal 2")
    page.item("(1)", "Setiap kantor wajib mengelola arsip.")
    page.item("(2)", "Laporan pengelolaan arsip kantor kecamatan sebagaimana dimaksud pada ayat (1) disampaikan setiap tahun.")
    markdown = convert(tmp_path / "law.pdf", page)
    assert [line for line in markdown.splitlines() if line.startswith("#")] == [
        "## BAB I KETENTUAN UMUM", "## Bagian Kesatu Umum", "## Pasal 1", "## Pasal 2"]
    assert "\n\nPeraturan ini mengatur" in markdown
    assert "dimaksud pada ayat (1) disampaikan" in markdown


def test_text_beside_a_label_hangs_below_its_own_first_word(tmp_path):
    page = Page()
    for label, text in (("Mengingat", "Undang-Undang Nomor 43 Tahun 2009 tentang Kearsipan yang berlaku di Seluruh Wilayah Negara;"),
                        ("Menetapkan", "KEPUTUSAN BUPATI TENTANG TATA CARA PENGELOLAAN ARSIP DINAMIS DAERAH.")):
        page.at(LEFT, label)
        page.at(150, ":")
        page.text(text, 162)
    markdown = convert(tmp_path / "label.pdf", page)
    assert "  \n" not in markdown
    assert "TATA CARA PENGELOLAAN ARSIP" in markdown


def test_page_marks_catchwords_and_tall_heads_leave_the_text(tmp_path):
    pages = []
    for number in range(1, 5):
        page = Page(785)
        page.centre("PRESIDEN", "REPUBLIK INDONESIA")
        page.y = 735
        if number > 1:
            page.centre(f"- {number} -")
        page.y = 690
        page.centre(f"Pasal {number + 10}")
        for part in "ABCD"[number - 1:]:
            page.text(f"Bagian {part}. Setiap orang berhak memperoleh informasi yang benar mengenai pelaksanaan kegiatan di daerahnya.")
        if number < 4:
            page.at(440, f"Pasal {number + 11} . . .", 60)
        pages.append(page)
    markdown = convert(tmp_path / "act.pdf", *pages)
    assert markdown.count("REPUBLIK INDONESIA") == 1
    assert "- 2 -" not in markdown and ". . ." not in markdown
    assert [f"## Pasal {number}" in markdown for number in range(11, 15)] == [True] * 4


def test_double_spaced_text_is_joined(tmp_path):
    page = Page(step=28)
    page.text("Kegiatan pembinaan dilakukan secara berkala oleh pemerintah daerah bersama masyarakat dan pelaku usaha di "
              "wilayah masing-masing sesuai dengan kebutuhan dan kemampuan keuangan daerah yang tersedia setiap tahunnya.", first=108)
    page.text("Pendanaan kegiatan bersumber dari anggaran daerah.", first=108)
    paragraphs = convert(tmp_path / "thesis.pdf", page).split("\n\n")[1:]
    assert len(paragraphs) == 2 and "\n" not in paragraphs[0]


def test_signatures_beside_each_other_are_a_table_and_below_each_other_are_not_columns(tmp_path):
    page = Page()
    page.row((80, "PIHAK KESATU,"), (340, "PIHAK KEDUA,"))
    page.y -= 50
    page.row((80, "Siti Rahmawati"), (340, "Joko Susilo"))
    markdown = convert(tmp_path / "contract.pdf", page)
    assert "| PIHAK KESATU, | PIHAK KEDUA, |" in markdown and "| Siti Rahmawati | Joko Susilo |" in markdown

    page = Page()
    page.text("Agar setiap orang mengetahuinya, memerintahkan pengundangan Peraturan ini dalam Berita Daerah Kabupaten.")
    right = ["Ditetapkan di Sukamaju", "pada tanggal 1 Maret", "BUPATI SUKAMAJU,", "ttd.", "RATNA PERMATA"]
    left = ["Diundangkan di Sukamaju", "pada tanggal 2 Maret", "SEKRETARIS DAERAH,", "ttd.", "HENDRA GUNAWAN"]
    for x, lines in ((330, right), (LEFT, left)):
        for line in lines:
            page.row((x, line))
    markdown = convert(tmp_path / "decree.pdf", page)
    assert markdown.index("Berita Daerah Kabupaten.") < markdown.index("RATNA") < markdown.index("Diundangkan")


def test_labels_keep_their_values_and_the_table_ends_with_them(tmp_path):
    page = Page()
    for label, value in (("Nama", "Siti Rahmawati"), ("Jabatan", "Direktur"), ("Alamat", "Jalan Kenanga Nomor 8")):
        page.row((94, label), (160, ":"), (170, value))
    page.row((170, "Bandung"))
    page.row((94, "selanjutnya disebut PIHAK KESATU."))
    page.y -= 10
    page.centre("PASAL 1", "Ruang Lingkup")
    markdown = convert(tmp_path / "party.pdf", page)
    assert "| Nama | : Siti Rahmawati |" in markdown and "| Alamat | : Jalan Kenanga Nomor 8 Bandung |" in markdown
    assert "\n\nselanjutnya disebut PIHAK KESATU." in markdown and "\n\n## PASAL 1 Ruang Lingkup" in markdown

    page = Page()
    for number, label in enumerate(("Nama lengkap", "Tempat lahir", "Jenis kelamin", "Alamat rumah", "Asal sekolah", "Agama",
                                    "Nama ayah", "Nama ibu"), 1):
        page.row((72, f"{number}."), (90, label), (300, ":" + "." * 60))
    assert "Nama lengkap | :...." in convert(tmp_path / "form.pdf", page)


def test_repeated_words_keep_their_hyphen_at_a_line_end():
    lines = (("setiap undang-", "undang"), ("perundang-", "undangan"), ("sebaik-", "baiknya"), ("ibu-", "ibu"), ("pelak-", "sanaan"))
    assert [_finish(_join_lines(*pair)) for pair in lines] == [
        "setiap undang-undang", "perundang-undangan", "sebaik-baiknya", "ibu-ibu", "pelaksanaan"]
    assert _repair_cell_text("masing-\nmasing") == ("masing-masing", 1)
    assert _repair_cell_text("Rp 5.000,-\nper bulan") == ("Rp 5.000,-\nper bulan", 0)


def test_symbol_and_weight_in_font_names():
    chars = [{"text": c, "x0": x, "x1": x + 5, "size": 10, "fontname": "ABCDEF+SegoeUISymbol"} for x, c in ((0, ":"), (5, " "), (10, "x"))]
    facts = _line_facts({"chars": chars, "text": ": x", "x0": 0, "x1": 15, "top": 0, "bottom": 10})
    assert facts["text"] == ": x" and "bullet" not in facts
    chars = [{"text": c, "x0": 5 * x, "x1": 5 * x + 5, "size": 10, "fontname": "OCR"} for x, c in enumerate("1.Daerah")]
    facts = _line_facts({"chars": chars, "text": "1.Daerah", "x0": 0, "x1": 40, "top": 0, "bottom": 10})
    assert facts["text"] == "1. Daerah"  # text recognition loses the small space
    assert _font_style("QDBAAA+Arial-0-700")[0] and not _font_style("QDBAAA+Arial-0-400")[0]


def test_centred_section_names_are_headings_in_every_word_format(tmp_path):
    document = docx.Document()
    for text in ("BAB I\nKETENTUAN UMUM", "Bagian Kesatu", "Pasal 1"):
        document.add_paragraph(text).alignment = WD_ALIGN_PARAGRAPH.CENTER
    document.add_paragraph("Pasal 5")
    document.save(tmp_path / "law.docx")
    (tmp_path / "law.rtf").write_text(
        r"{\rtf1\ansi{\stylesheet{\s1 heading 1;}}\pard\s1\par\pard\qc BAB I\line KETENTUAN UMUM\par Bagian Kesatu\par Pasal 1\par\pard Pasal 5\par}", "ascii")
    names = " ".join(f'xmlns:{key}="urn:oasis:names:tc:opendocument:xmlns:{value}:1.0"' for key, value in (
        ("office", "office"), ("text", "text"), ("style", "style"), ("fo", "xsl-fo-compatible")))
    centred = "".join(f'<text:p text:style-name="C">{text}</text:p>' for text in (
        "BAB I<text:line-break/>KETENTUAN UMUM", "Bagian Kesatu", "Pasal 1"))
    with ZipFile(tmp_path / "law.odt", "w") as package:
        package.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        package.writestr("content.xml", (
            f'<office:document-content {names}><office:automatic-styles><style:style style:name="C" style:family="paragraph">'
            '<style:paragraph-properties fo:text-align="center"/></style:style></office:automatic-styles>'
            f"<office:body><office:text>{centred}<text:p>Pasal 5</text:p></office:text></office:body></office:document-content>"))
    centre = (0, b"\x61\x24\1")
    (tmp_path / "law.doc").write_bytes(word(
        ["BAB I\vKETENTUAN UMUM\r", "Bagian Kesatu\r", "Pasal 1\r", "Pasal 5\r"], paragraphs=(centre, centre, centre, (0, b""))))
    for name in ("law.docx", "law.rtf", "law.odt", "law.doc"):
        assert convert(tmp_path / name).strip() == "## BAB I KETENTUAN UMUM\n\n## Bagian Kesatu\n\n## Pasal 1\n\nPasal 5", name


def test_letters_and_numbers_of_lists_stay(tmp_path):
    page = tmp_path / "list.html"
    page.write_text('<ol type="a" start="2"><li>tertib<ol><li>rapi</li></ol></li><li>lengkap</li></ol><ol type="I"><li>Umum</li></ol>', "utf-8")
    markdown = convert(page)
    assert "- b. tertib\n  1. rapi\n- c. lengkap" in markdown and "- I. Umum" in markdown
    text = tmp_path / "rules.txt"
    text.write_text("(1) Pemohon mengisi formulir.\n(2) Formulir sebagaimana dimaksud pada ayat\n(1) tidak dipungut biaya:\na. gratis;\nb. mudah.\n", "utf-8")
    assert "formulir.  \n(2) Formulir sebagaimana dimaksud pada ayat\n(1) tidak dipungut biaya:  \na. gratis;  \nb." in convert(text)
