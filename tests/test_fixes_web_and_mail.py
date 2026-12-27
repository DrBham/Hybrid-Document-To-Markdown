"""Pages, mails and plain text say what their readers saw, and a picture that comes back is written once."""
import base64
import io
import random
import re
import time
import zipfile
from hashlib import sha256

import pytest
from PIL import Image

from document_converter.converters.local_html_converter import HtmlSoup, LocalHtmlConverter, tidy_text
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter
from document_converter.services.asset_package import export_with_folder

DEFINITION = re.compile(r"^\[(hybrid-media-[^\]\n]+)\]: data:image/png;base64,\S+$", re.M)


def convert(path, content, **options):
    path.write_bytes(content if isinstance(content, bytes) else content.encode())
    options = ConversionOptions(pdf_mode="images", metadata_mode="omit", encoding="auto", **options)
    return ConverterRouter(options=options).convert(path)


def web(tmp_path, body):
    return convert(tmp_path / "page.html", "<!doctype html><meta charset=utf-8>" + body)


def png(side=8):
    """A picture of coloured noise, which PNG cannot make smaller."""
    data = io.BytesIO()
    Image.frombytes("RGB", (side, side), random.Random(1).randbytes(side * side * 3)).save(data, "PNG")
    return data.getvalue()


# Lists, marks and forms of a page

@pytest.mark.parametrize("body, expected", [
    ("<ol><li value=5>five<li>six<li value=10>ten</ol>", "- 5. five\n- 6. six\n- 10. ten"),
    ("<ol reversed><li>bronze<li>silver<li>gold</ol>", "- 3. bronze\n- 2. silver\n- 1. gold"),
    ("<ol reversed start=9><li>nine<li>eight</ol>", "- 9. nine\n- 8. eight"),
    ("<ol type=a><li value=3>third<li value=5>fifth</ol>", "- c. third\n- e. fifth"),
    ("<ol><li value=0>none<li>one</ol>", "0. none\n1. one"),
    # Numbers that count up stay a list of Markdown, also after a paragraph in between.
    ("<ol><li>one</ol><p>between</p><ol><li value=2>two<li>three</ol>", "1. one\n\nbetween\n\n2. two\n3. three"),
    ("<table><tr><th>A<th>B<tr><td><ol><li value=4>four<li value=9>nine</ol><td>x</table>",
     "| A | B |\n| --- | --- |\n| - 4. four<br>- 9. nine | x |"),
])
def test_lists_keep_the_numbers_of_the_page(tmp_path, body, expected):
    assert web(tmp_path, body).markdown.strip() == expected


@pytest.mark.parametrize("body, expected", [
    ("<b>Name:</b>Ann", "**Name**:Ann"),
    ("total<b>(net)</b>5", "total(**net**)5"),
    ("<b>「注意」</b>です。", "**「注意**」です。"),
    ("<b>Na</b><b>me</b> of <i>the</i><em>se</em>", "**Name** of *these*"),
    ("<b>one</b><strong>two</strong>", "**onetwo**"),
])
def test_bold_text_right_before_a_letter_shows_no_asterisks(tmp_path, body, expected):
    assert web(tmp_path, f"<p>{body}</p>").markdown.strip() == expected


@pytest.mark.parametrize("body, expected", [
    ("<b><table><tr><th>Item<th>Value<tr><td>Rebate<td>50%</table></b>Note", "| Rebate | 50% |"),
    ("<b><table><tr><th>Item<th>Value<tr><td>Loss<td>(500)</table></b>Note", "| Loss | (500) |"),
    ("<p>one<b><br>(two)</b></p>", "**(two)**"),
])
def test_a_sign_inside_bold_text_stays_in_its_cell_and_line(tmp_path, body, expected):
    assert expected in web(tmp_path, body).markdown


def test_a_sign_before_a_picture_in_bold_text_stays_before_it(tmp_path):
    (tmp_path / "p.png").write_bytes(png())
    assert web(tmp_path, "<p><b>Picture:<img src=p.png></b>text</p>").markdown.startswith("**Picture:![](data:")


@pytest.mark.parametrize("word, after", [
    ("\u0e17\u0e35\u0e48", "\u0e19\u0e35\u0e48"),  # Thai, which writes no spaces between words
    ("\u0939\u093f\u0928\u094d\u0926\u0940", "\u092d\u093e\u0937\u093e"),  # Hindi
    ("cafe\u0301", "s"),  # an accent that is a character of its own
])
def test_vowel_signs_and_accents_stay_with_their_bold_word(tmp_path, word, after):
    assert web(tmp_path, f"<p><b>{word}</b>{after}</p>").markdown.strip() == f"**{word}**{after}"


def test_bold_tags_that_a_page_never_closes_are_tidied_quickly():
    page = HtmlSoup("".join(f"<b>head {number}<br>" for number in range(290)) + "text <a href=#x>word</a> " * 12_000, "html.parser")
    start = time.perf_counter()
    tidy_text(page)
    assert time.perf_counter() - start < 2
    assert page.get_text().count("text word") == 12_000


def test_the_chosen_entry_of_a_list_box_is_marked(tmp_path):
    result = web(tmp_path, "<p>Region: <select><option>North<option selected>East<option>West</select></p>")
    assert result.markdown.strip() == "Region: North ☑ East West"


def test_an_empty_chosen_entry_marks_no_other_entry(tmp_path):
    result = web(tmp_path, "<p>Region: <select><option value='' selected></option><option>North<option>East</select></p>")
    assert result.markdown.strip() == "Region: North East"


def test_links_of_a_page_follow_its_base_address(tmp_path):
    result = web(tmp_path, "<base href='https://shop.example/goods/'><p><a href='tea.html'>Tea</a> <a href='/help'>Help</a> "
                           "<a href='?page=2'>More</a> <a href='#top'>Top</a> <a href='mailto:a@shop.example'>Mail</a></p>")
    assert result.markdown.strip() == (
        "[Tea](https://shop.example/goods/tea.html) [Help](https://shop.example/help) "
        "[More](https://shop.example/goods/?page=2) [Top](#top) [Mail](mailto:a@shop.example)")
    assert not result.warnings  # none of these leads to a file beside the page


def test_a_base_address_makes_no_link_active(tmp_path):
    links = ("<p><a href='tea.html'>Tea</a> <a href='java&#10;script:alert(1)'>one</a> <a href='&#1;javascript:alert(1)'>two</a> "
             "<a href='da&#9;ta:text/html,x'>three</a> <a href='file:///c:/x'>four</a></p>")
    for base, address in (("https://shop.example/", "https://shop.example/tea.html"), ("javascript:alert(1)//", "tea.html"),
                          ("data:text/html,", "tea.html"), ("file:///c:/", "tea.html"), ("\\\\server\\share\\", "tea.html")):
        assert web(tmp_path, f"<base href='{base}'>{links}").markdown.strip() == f"[Tea]({address}) one two three four"


# A picture that comes back

def book(chapters, picture):
    data = io.BytesIO()
    with zipfile.ZipFile(data, "w") as archive:
        archive.writestr("mimetype", "application/epub+zip")
        archive.writestr("META-INF/container.xml", (
            '<container xmlns="urn:oasis:names:tc:opendocument:xmlns:container" version="1.0"><rootfiles>'
            '<rootfile full-path="book.opf" media-type="application/oebps-package+xml"/></rootfiles></container>'))
        items = "".join(f'<item id="c{number}" href="c{number}.xhtml" media-type="application/xhtml+xml"/>' for number in range(len(chapters)))
        order = "".join(f'<itemref idref="c{number}"/>' for number in range(len(chapters)))
        archive.writestr("book.opf", (
            '<package xmlns="http://www.idpf.org/2007/opf" version="3.0"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/">'
            f'<dc:title>Book</dc:title></metadata><manifest>{items}<item id="p" href="p.png" media-type="image/png"/></manifest>'
            f"<spine>{order}</spine></package>"))
        for number, chapter in enumerate(chapters):
            archive.writestr(f"c{number}.xhtml", f'<html xmlns="http://www.w3.org/1999/xhtml"><body>{chapter}</body></html>')
        archive.writestr("p.png", picture)
    return data.getvalue()


def novel(picture, uses):
    parts = "".join(f'<section><p>part {number}</p><image l:href="#p.png"/></section>' for number in range(uses))
    return ('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink"><description><title-info>'
            f'<book-title>Book</book-title></title-info></description><body>{parts}</body><binary id="p.png" content-type="image/png">'
            f"{base64.b64encode(picture).decode()}</binary></FictionBook>")


def letter(picture, uses):
    return (b"From: a@example.org\nTo: b@example.org\nSubject: News\nMIME-Version: 1.0\nContent-Type: multipart/related; boundary=XX\n\n"
            b"--XX\nContent-Type: text/html; charset=utf-8\n\n" + b"<p>news <img src='cid:p'></p>" * uses
            + b"\n--XX\nContent-Type: image/png\nContent-ID: <p>\nContent-Transfer-Encoding: base64\n\n"
            + base64.encodebytes(picture) + b"--XX--\n")


@pytest.mark.parametrize("kind", ["html", "epub", "eml", "fb2"])
def test_a_picture_used_many_times_is_written_once(tmp_path, kind):
    picture, uses = png(100), 40  # 30 KB; 40 copies are far more than the limit below
    (tmp_path / "p.png").write_bytes(picture)
    content = {"html": lambda: "<p>text <img src='p.png' alt='Mark'></p>" * uses, "fb2": lambda: novel(picture, uses), "eml": lambda: letter(picture, uses),
               "epub": lambda: book([f"<h1>Chapter {number}</h1><p><img src='p.png'/></p>" for number in range(uses)], picture)}[kind]()
    result = convert(tmp_path / f"file.{kind}", content, max_output_bytes=200_000)
    [name] = DEFINITION.findall(result.markdown)
    assert result.markdown.count(f"][{name}]") == uses
    assert result.markdown.count("data:image/png;base64,") == 1
    assert not result.warnings


def test_a_picture_that_comes_back_keeps_its_places(tmp_path):
    (tmp_path / "p.png").write_bytes(png())
    (tmp_path / "copy.png").write_bytes(png())  # the same picture under another name
    result = web(tmp_path, "<h2>Seal <img src=p.png alt=seal></h2><p><a href='https://a.example/'><img src=copy.png alt=logo></a></p>"
                           "<table><tr><th>A<th>B<tr><td><img src=p.png><td>x</table><pre>code</pre>")
    [name] = DEFINITION.findall(result.markdown)
    assert DEFINITION.sub("", result.markdown).strip() == (
        f"## Seal ![seal][{name}]\n\n[![logo][{name}]](https://a.example/)\n\n| A | B |\n| --- | --- |\n| ![][{name}] | x |\n\n```\ncode\n```")
    target = tmp_path / "saved.md"
    assert export_with_folder(result.markdown, target) == 1  # one file, which all three places show
    text = target.read_text("utf-8")
    assert text.count("](saved_files/image1.png)") == 3 and "hybrid-media" not in text and "base64" not in text
    assert (tmp_path / "saved_files" / "image1.png").read_bytes().startswith(b"\x89PNG")


def test_pictures_in_merged_tables_and_those_used_once_stay_in_place(tmp_path):
    (tmp_path / "p.png").write_bytes(png())
    (tmp_path / "q.png").write_bytes(png(9))
    result = web(tmp_path, "<table><tr><td colspan=2>wide<tr><td><img src=p.png><td><img src=q.png></table><p><img src=p.png> <img src=p.png></p>")
    table, _, rest = result.markdown.partition("</table>")
    assert len(re.findall(r'<img src="data:image/png;base64,[^"]+"/>', table)) == 2
    [name] = DEFINITION.findall(rest)
    assert rest.count(f"![][{name}]") == 2 and "HYBRIDPICTURE" not in result.markdown


def test_a_picture_with_a_title_is_written_once_and_saved_as_a_file(tmp_path):
    (tmp_path / "p.png").write_bytes(png())
    result = web(tmp_path, "<p><img src=p.png alt=Logo title=Logo> <img src=p.png alt=Logo title='Our shop'> <img src=p.png title=Mark></p>")
    [name] = DEFINITION.findall(result.markdown)
    assert DEFINITION.sub("", result.markdown).strip() == f"![Logo][{name}] ![Logo - Our shop][{name}] ![Mark][{name}]"
    result = web(tmp_path, "<img src=p.png title=Mark>")
    assert export_with_folder(result.markdown, tmp_path / "saved.md") == 1


def test_a_page_cannot_link_to_the_data_of_its_picture(tmp_path):
    (tmp_path / "p.png").write_bytes(png())
    picture = "<p><img src=p.png></p>"
    digest = sha256(re.search(r"data:[^)]+", web(tmp_path, picture).markdown)[0].encode()).hexdigest()  # its author can compute it too
    link = f"<a href='HYBRIDPICTURE{digest}'>click</a>"
    assert f"[click](HYBRIDPICTURE{digest})" in web(tmp_path, f"<p>{link}</p>{picture}").markdown  # a dead link
    assert f'<a href="HYBRIDPICTURE{digest}">' in web(tmp_path, f"<table><tr><td colspan=2>{link}<tr><td>a<td>b</table>{picture}").markdown
    for label in (f"hybrid-media-{digest}", f"HYBRID-MEDIA-{digest.upper()}"):
        markdown = web(tmp_path, f"<p>[click][{label}]</p>{picture}{picture}").markdown
        [name] = DEFINITION.findall(markdown)
        assert f"[click][{label}]" in markdown and name != label.lower() and markdown.count(f"![][{name}]") == 2


def test_many_different_pictures_are_put_in_quickly():
    converter, tokens = LocalHtmlConverter(ConversionOptions()), []
    converter._pictures, converter._mark = {}, "HYBRIDPICTURE"
    for number in range(1200):
        address = "data:image/png;base64," + base64.b64encode(random.Random(number).randbytes(9000)).decode()
        tokens.append("HYBRIDPICTURE" + sha256(address.encode()).hexdigest())
        converter._pictures[number] = tokens[-1], address
    start = time.perf_counter()
    markdown = converter._with_pictures("\n\n".join(f"![]({token})" for token in tokens))
    assert time.perf_counter() - start < 2
    assert markdown == "\n\n".join(f"![]({address})" for _, address in converter._pictures.values())


# Mails and invitations

def test_an_invitation_shows_its_length_link_and_cancelled_days(tmp_path):
    markdown = convert(tmp_path / "meeting.eml", (
        "From: a@example.org\nTo: b@example.org\nSubject: Meeting\nContent-Type: text/calendar; charset=utf-8\n\n"
        "BEGIN:VCALENDAR\nBEGIN:VEVENT\nSUMMARY:Meeting\nDTSTART;TZID=Asia/Jakarta:20240205T100000\nDURATION:PT1H30M\n"
        "RRULE:FREQ=WEEKLY;COUNT=4\nEXDATE;TZID=Asia/Jakarta:20240212T100000,20240219T100000\nURL:https://meet.example/abc\n"
        "BEGIN:VALARM\nDURATION:PT5M\nEND:VALARM\nEND:VEVENT\nEND:VCALENDAR\n")).markdown
    assert "**Duration:** PT1H30M  \n" in markdown  # and not that of the alarm
    assert "**Except:** 2024-02-12 10:00 (Asia/Jakarta), 2024-02-19 10:00 (Asia/Jakarta)  \n" in markdown
    assert "**Link:** <https://meet.example/abc>" in markdown


def test_the_address_for_replies_is_shown_when_it_differs(tmp_path):
    mail = "From: Office <office@example.org>\nReply-To: {}\nTo: b@example.org\nSubject: Hello\n\nText\n"
    assert "**Reply-To:** desk@example.org" in convert(tmp_path / "one.eml", mail.format("desk@example.org")).markdown
    assert "Reply-To" not in convert(tmp_path / "two.eml", mail.format("Office <office@example.org>")).markdown


def test_an_address_for_replies_that_is_the_senders_is_not_repeated(tmp_path):
    mail = "From: Office <office@example.org>\nReply-To: {}\nTo: b@example.org\nSubject: Hello\n\nText\n"
    for number, address in enumerate(("office@example.org", "<Office@Example.org>", '"The office" <office@example.org>')):
        assert "Reply-To" not in convert(tmp_path / f"{number}.eml", mail.format(address)).markdown
    assert "**Reply-To:** office@example.org, desk@example.org" in convert(
        tmp_path / "more.eml", mail.format("office@example.org, desk@example.org")).markdown


@pytest.mark.parametrize("text, end", [("note\n```\ncode", "```"), ("note\n~~~\n```\ncode", "~~~"), ("note\n````\n```\ncode", "````")])
def test_open_code_in_an_attached_text_hides_no_picture_of_the_mail(tmp_path, text, end):
    data = (b"From: a@example.org\nTo: b@example.org\nSubject: News\nMIME-Version: 1.0\nContent-Type: multipart/mixed; boundary=YY\n\n--YY\n"
            + letter(png(), 2).partition(b"MIME-Version: 1.0\n")[2]
            + b"\n--YY\nContent-Type: text/plain\nContent-Disposition: attachment; filename=note.txt\n\n" + text.encode() + b"\n--YY--\n")
    markdown = convert(tmp_path / "mail.eml", data).markdown
    [name] = DEFINITION.findall(markdown)
    assert markdown.count(f"][{name}]") == 2
    assert f"\n\n{text}\n{end}\n\n[{name}]: data:" in markdown  # the code ends before the picture
    assert export_with_folder(markdown, tmp_path / "saved.md") == 1


# Plain text

def test_a_file_of_settings_is_not_taken_for_markdown(tmp_path):
    settings = "# main server\nhost = 10.0.0.1\nport = 80\nshare = \\\\nas\\data\n# spare\nhost = 10.0.0.2\nport = 81\n"
    assert convert(tmp_path / "server.txt", settings, text_mode="readable").markdown == f"```\n{settings}```\n"
    page = "# Notes\n\nThe host = the main server.\n\n# More\n\nText\n"
    assert convert(tmp_path / "notes.txt", page, text_mode="readable").markdown == page


def test_a_very_long_line_of_program_text_is_quick(tmp_path):
    text = "first line\n" * 5 + "f(a);x" * 20_000 + "\n" + "last line\n" * 3
    start = time.perf_counter()
    assert "f(a);x" in convert(tmp_path / "script.txt", text, text_mode="readable").markdown
    assert time.perf_counter() - start < 3


def test_a_list_of_requirements_is_not_taken_for_markdown(tmp_path):
    text = "# web\nflask==2.0\nrequests>=2.31\nurllib3~=2.0\nidna<=3.7\n# data\nsqlalchemy!=1.4\n"
    assert convert(tmp_path / "requirements.txt", text, text_mode="readable").markdown == f"```\n{text}```\n"


def test_a_very_long_line_of_dashes_is_quick(tmp_path):
    text = "a line of text\n" * 6 + "-" * 40_000 + "x\n" + "more text\n" * 3
    start = time.perf_counter()
    assert "-x" in convert(tmp_path / "rule.txt", text, text_mode="readable").markdown
    assert time.perf_counter() - start < 2


def test_a_bold_text_that_ends_with_a_line_break_shows_no_asterisks(tmp_path):
    markdown = web(tmp_path, "<p><b>Ready?<br></b>Then go.</p><p><b>Name:<span></span></b>Ann</p>").markdown
    assert re.search(r"\*\*Ready\?\*\*\s*\n\s*Then go\.", markdown) and "**Name**:Ann" in markdown


def test_a_fence_in_a_list_of_an_attached_text_does_not_hide_the_rest_of_the_mail(tmp_path):
    mail = ("From: a@example.org\nSubject: Two\nMIME-Version: 1.0\nContent-Type: multipart/mixed; boundary=X\n\n--X\nContent-Type: text/plain\n\nHello\n"
            '--X\nContent-Type: text/plain; name="one.txt"\nContent-Disposition: attachment; filename="one.txt"\n\n'
            "- ```\n  run\n  ```\n- done\n"
            '--X\nContent-Type: text/plain; name="two.txt"\nContent-Disposition: attachment; filename="two.txt"\n\nLast words\n--X--\n')
    markdown = convert(tmp_path / "a.eml", mail).markdown
    assert markdown.count("```") == 2 and markdown.index("```\n- done") < markdown.index("Last words")


def test_a_reply_address_without_an_at_sign_is_named(tmp_path):
    mail = "From: Office <office@example.org>\nReply-To: desk at example.org\nTo: b@example.org\nSubject: Hello\n\nText\n"
    assert "desk at example.org" in convert(tmp_path / "a.eml", mail).markdown
