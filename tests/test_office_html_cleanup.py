"""Pages saved by Word, Excel, LibreOffice and Google Docs."""
import pytest

from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter


def convert(tmp_path, page, **options):
    (tmp_path / "a.htm").write_text(page, encoding="utf-8")
    return ConverterRouter(options=ConversionOptions(metadata_mode="omit", **options)).convert(tmp_path / "a.htm")


def item(label, text, level=1, font="Calibri", name="MsoListParagraph"):
    return (f"<p class={name} style='mso-list:l0 level{level} lfo1'><![if !supportLists]><span style='font-family:{font}'>"
            f"<span style='mso-list:Ignore'>{label}<span style='font:7.0pt \"Times New Roman\"'>&nbsp;&nbsp; </span></span></span>"
            f"<![endif]>{text}</p>\n")


def test_lists_of_word_keep_their_labels_and_levels(tmp_path):
    page = "<div class=WordSection1><p class=MsoTitle>Kontrak</p>" + item("1.", "Definisi") + item("1.1", "Istilah", 2) + item(
        "(a)", "Hari", 3) + item("2.", "Harga") + "<p class=MsoNormal>Lalu</p>" + item("·", "Satu", font="Symbol") + item(
        "·", "Dua", font="Symbol", name="MsoListBullet2") + item("3.", "Bab").replace("<p", "<h2").replace("</p", "</h2") + "</div>"
    assert convert(tmp_path, page).markdown == (
        "# Kontrak\n\n1. Definisi\n   - 1.1 Istilah\n     - (a) Hari\n2. Harga\n\nLalu\n\n- Satu\n  - Dua\n\n## 3. Bab")


def test_lists_of_a_filtered_page(tmp_path):
    line = ("<p class=MsoListParagraph style='margin-left:{0};text-indent:-18.0pt'>{1}<span style='font:7.0pt \"Times New Roman\"'>"
            "&nbsp;&nbsp; </span></span>{2}</p>\n")
    page = (line.format("36.0pt", "<span>1.", "Satu") + line.format("2.54cm", "<span style='font-family:Symbol'>·", "Anak")
            + line.format("36.0pt", "<span>2.", "<b>Dua</b>") + "<p class=MsoToc1>Awal<span>......</span><span>.. 12</span></p>")
    assert convert(tmp_path, page).markdown == "1. Satu\n   - Anak\n2. **Dua**\n\n- Awal"


def test_contents_lose_page_numbers_and_keep_links(tmp_path):
    page = ("<p class=MsoToc1><a href='#_Toc1'>Awal 7<span style='mso-tab-count:1 dotted'>...... </span>12</a></p>"
            "<p class=MsoToc2>Isi<span style='mso-tab-count:1'> </span>tabel</p><h1><a name='_Toc1'>Awal 7</a></h1>")
    result = convert(tmp_path, page)
    assert result.markdown == '- [Awal 7](#_Toc1)\n  - Isi\u2003tabel\n\n# <a id="_Toc1"></a>Awal 7'
    assert any("Page numbers" in warning for warning in result.warnings)


def test_notes_and_comments_of_word(tmp_path):
    page = """<p class=MsoNormal><a style='mso-comment-reference:DR_1'>Harga</a><span class=MsoCommentReference><a class=msocomanchor
        href="#_msocom_1" name="_msoanchor_1">[DR1]</a></span> naik<a href="#_ftn1" name="_ftnref1"><span>[1]</span></a>.</p>
        <div style='mso-element:footnote-list'><hr><div style='mso-element:footnote' id=ftn1><p class=MsoFootnoteText><a
        href="#_ftnref1" name="_ftn1">[1]</a> Lihat <b>&lt;img src=x&gt;</b> <a href="javascript:x()">sini</a></p></div></div>
        <div style='mso-element:comment-list'><hr class=msocomoff><div style='mso-element:comment'><div class=msocomtxt><span
        style='mso-comment-author:"Rina"'><a name="_msocom_1"></a></span><p class=MsoCommentText><a href="#_msoanchor_1"
        class=msocomoff>[DR1]</a>Cek [ini](javascript:x)</p></div></div></div>"""
    assert convert(tmp_path, page).markdown == (
        'Harga naik<sup><a href="#footnote-1" id="footnote-ref-1">[1]</a></sup>.\n\n<ol><li id="footnote-1"> Lihat '
        '<strong>&lt;img src=x&gt;</strong> sini <a href="#footnote-ref-1">↑</a></li>\n</ol>\n\n---\n\n## Comments\n\n'
        '- On "Harga" (Rina): Cek [ini\\](javascript:x)')


def test_a_note_that_holds_its_own_call_stays_text(tmp_path):
    page = '<p class=MsoNormal>A<a href="#_ftn1">[1]</a> B <a name="_ftn1">[1]</a> C</p>'
    assert "C" in convert(tmp_path, page).markdown


def test_changes_hidden_text_symbols_and_office_tags(tmp_path):
    page = ("<p class=MsoNormal>Tiba <ins cite='mailto:R' datetime='2026'>9 April</ins><del cite='mailto:R' datetime='2026'>5 Maret"
            "</del><span style='mso-hide:all'> rahasia</span> di <st1:City>Medan</st1:City><o:p></o:p> "
            "<span style='font-family:Wingdings;mso-char-type:symbol'>ü</span></p>")
    result = convert(tmp_path, page)
    assert result.markdown == "Tiba 9 April di Medan ✓"
    assert any("Tracked deletions" in warning for warning in result.warnings)
    assert "rahasia" in convert(tmp_path, page, include_hidden=True).markdown


def test_tables_of_word_are_plain(tmp_path):
    cell = "<td{0}><p class=MsoNormal>{1}<o:p></o:p></p></td>"
    rows = "<tr>" + cell.format(" colspan=2", "<b>A</b>") + "</tr><tr>" + cell.format("", "1") + cell.format("", "2") + "</tr>"
    assert convert(tmp_path, f"<table class=MsoTableGrid border=1><thead>{rows}</thead></table>").markdown == (
        '<table><thead><tr><th colspan="2"><strong>A</strong></th></tr>\n<tr><th>1</th><th>2</th></tr>\n</thead></table>')


def test_text_placed_by_tables_keeps_its_paragraphs(tmp_path):
    inner = "<table><tr><td><p class=MsoNormal>Kiri</p></td><td><p class=MsoNormal>Kanan</p></td></tr></table>"
    assert convert(tmp_path, f"<table><tr><td>{inner}</td></tr></table>").markdown == "Kiri\n\nKanan"


def test_worksheets_saved_as_a_page(tmp_path):
    page = """<meta name=ProgId content=Excel.Sheet><table border=0><col><col style='display:none'><col span=2>
        <tr><td colspan=4 class=xl65>Laporan</td></tr>
        <tr><td>Kota<a href="#_msocom_1">[1]</a></td><td>rahasia</td><td>Jum<span style='display:none'>lah</span></td><td>Total</td></tr>
        <tr height=0 style='display:none'><td>baris</td></tr>
        <tr><td>Medan</td><td></td><td x:num="1234567.5">#####</td><td x:num x:fmla="=C3*2">14</td></tr>
        <tr><td colspan=4 style='mso-ignore:colspan'></td></tr></table><div style='mso-element:comment-list'>
        <div style='mso-element:comment'><a href="#_msoanchor_1" name="_msocom_1">[1]</a><div class=shape>Cek</div></div></div>"""
    result = convert(tmp_path, page)
    assert result.markdown == ("| Laporan |  |  |\n| --- | --- | --- |\n| Kota | Jumlah | Total |\n"
                               "| Medan | 1234567.5 | =C3\\*2 → 14 |\n\n---\n\n## Comments\n\n- On \"Kota\": Cek")
    assert "Hidden columns were skipped." in result.warnings


def test_lists_of_absurd_depth(tmp_path):
    page = "".join(f"<p class=MsoListParagraph style='margin-left:{margin}pt'><span>1.<span style='font:7.0pt x'>&nbsp;</span></span>x</p>"
                   for margin in range(1000))
    assert convert(tmp_path, page).markdown.count("x") == 1000


def test_a_table_of_absurd_size_stays_small(tmp_path):
    cells = "<td class=xl65 colspan=9999999 rowspan=9999999>1</td>"
    page = f"<meta name=ProgId content=Excel.Sheet><table><col span=99999999>{f'<tr>{cells}</tr>' * 300}</table>"
    assert len(convert(tmp_path, page).markdown) < 100_000


def test_tabs_part_columns_and_words(tmp_path):
    tab = "<span style='mso-tab-count:1'>&nbsp;&nbsp; </span>"
    page = (f"<p class=MsoNormal>Nama{tab}Kota{tab}Umur</p><p class=MsoNormal><span lang=IN>Budi{tab}Medan{tab}31</span></p>"
            f"<p class=MsoNormal>Nomor{tab}: 12</p><p class=MsoNormal>Kiri{tab}Kanan</p>"
            f"<p class=MsoNormal>OPTS{tab}- {tab}Pilih</p>")
    assert convert(tmp_path, page).markdown == "| Nama | Kota | Umur |\n| --- | --- | --- |\n| Budi | Medan | 31 |\n\nNomor : 12\n\nKiri\u2003Kanan\n\nOPTS\u2003- Pilih"


def test_pages_of_libreoffice(tmp_path):
    page = """<meta name="generator" content="LibreOffice 7.6"/><p class="title">Laporan</p>
        <p><a href="#__RefHeading___1">Bab satu\t12</a></p><h1><a name="__RefHeading___1"></a>Bab satu</h1>
        <p>Isi<a class="sdfootnoteanc" name="sdfootnote1anc" href="#sdfootnote1sym"><sup>1</sup></a></p><ol><li><p>Satu</p></li><li><p>Dua</p></li></ol>
        <div id="sdfootnote1"><p class="sdfootnote"><a class="sdfootnotesym" name="sdfootnote1sym" href="#sdfootnote1anc">1</a>Catatan</p></div>"""
    assert convert(tmp_path, page).markdown == (
        '# Laporan\n\n- [Bab satu](#__RefHeading___1)\n\n# <a id="__RefHeading___1"></a>Bab satu\n\n'
        'Isi<sup><a href="#footnote-1" id="footnote-ref-1">[1]</a></sup>\n\n1. Satu\n2. Dua\n\n'
        '<ol><li id="footnote-1"> Catatan <a href="#footnote-ref-1">↑</a></li>\n</ol>')


def test_code_by_its_font(tmp_path):
    mono = "<p class=MsoNormal><span style='font-family:\"Courier New\"'>{}</span></p>"
    page = ("<p class=MsoNormal>Jalankan <span style='font-family:Consolas'>a_b()</span> dulu</p>" + mono.format("def f():")
            + mono.format("&nbsp;&nbsp;return 1") + "<p class=MsoNormal>Selesai</p><p class=MsoNormal>Akhir</p>")
    assert convert(tmp_path, page).markdown == "Jalankan `a_b()` dulu\n\n```\ndef f():\n  return 1\n```\n\nSelesai\n\nAkhir"


def test_google_docs_lists_and_emphasis(tmp_path):
    page = """<style>.lst-kix_ab-0>li{}.c1{font-weight:700}.c2{font-style:italic}.c3{font-weight:400}</style>
        <p class="c4 title"><span class="c3">Rapat</span></p>
        <p><span class="c1">Pen</span><span class="c1 c2">ting</span><span class="c3"> sekali</span></p>
        <ol class="c5 lst-kix_ab-0 start" start="1"><li><span>Satu</span></li></ol>
        <ul class="c5 lst-kix_ab-1"><li><span>Anak</span></li></ul>
        <ol class="c5 lst-kix_ab-0" start="2"><li><span>Dua</span></li></ol>"""
    assert convert(tmp_path, page).markdown == "# Rapat\n\n**Pen*ting*** sekali\n\n1. Satu\n   - Anak\n2. Dua"


def test_a_page_of_frames_says_where_its_content_is(tmp_path):
    result = convert(tmp_path, "<html><frameset rows='*,39'><frame src='sheet001.htm'></frameset></html>")
    assert any("frames" in warning for warning in result.warnings)


def test_a_comment_in_the_page_joins_no_words(tmp_path):
    assert convert(tmp_path, "<p>Diubah: <!-- x -->Senin<b> pagi</b><!-- y --> ini</p>").markdown == "Diubah: Senin **pagi** ini"
    assert convert(tmp_path, "<ul> <!-- x --> <li>satu</li></ul><div>\n <!-- a -->\n <!-- b -->\n<a href='https://e.org'>dua</a></div>"
                   ).markdown == "- satu\n\n[dua](https://e.org)"


@pytest.mark.parametrize("page", [
    "<style>.x{font-weight:700}</style><p><span class=x>a</span> <del datetime=2026>b</del></p>",
    "<p style='mso-line-height-rule:exactly'><span style='font-weight:bold'>a</span> <del>b</del></p>"])
def test_other_pages_are_left_alone(tmp_path, page):
    assert convert(tmp_path, page).markdown == "a ~~b~~"
