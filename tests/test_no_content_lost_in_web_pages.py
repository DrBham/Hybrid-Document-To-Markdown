"""Every place of a page, mail, book or data file that shows something to its reader has its words in the Markdown."""
import io
import re
import struct
import time
import zipfile

import pytest

from compound_file import compound_file

from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter
from test_mail_reader import PNG, fixed, substance


def convert(path, content):
    path.write_bytes(content if isinstance(content, bytes) else content.encode())
    options = ConversionOptions(pdf_mode="images", metadata_mode="omit", encoding="auto", text_mode="readable")
    return ConverterRouter(options=options).convert(path)


@pytest.mark.parametrize("body, expected", [
    # Text that stands in an attribute.
    ("<p>Name <input placeholder='KATA'></p>", "Name [KATA]"),
    ("<p>Note <textarea placeholder='KATA'></textarea></p>", "Note [KATA]"),
    ("<p>x <input type=image alt='KATA' src='a.gif'></p>", "x KATA"),
    ("<select><optgroup label='KATA1'><option>KATA2<option label='KATA3'></option></optgroup></select>", "KATA1: KATA2 KATA3"),
    ("<datalist id=a><option value='KATA1'><option value='x' label='KATA2'></datalist>", "KATA1 KATA2"),
    ("<p>Done <progress value=30 max=100></progress> <meter value=0.6></meter> <meter value=1>KATA</meter></p>", "Done 30/100 0.6 KATA"),
    ("<p><abbr title='KATA long'>KL</abbr>, <abbr title='KATA long'>KL</abbr> <abbr title='2012-01-02T03:04'>May</abbr></p>", "KL (KATA long), KL May"),
    ("<p><abbr title='World Fund'>WF</abbr> is the World Fund</p>", "WF is the World Fund"),
    ("<p>go <a href='https://e.org/f' aria-label='KATA1'><i class=icon></i></a> <a href='https://e.org/g' title='KATA2'><i></i></a></p>",
     "go [KATA1](https://e.org/f) [KATA2](https://e.org/g)"),
    ("<p>x<a href='https://e.org/g' title='KATA'></a></p>", "x"),  # browsers show nothing of it
    ("<p>x <span role=img aria-label='KATA1'></span> <svg aria-label='KATA2'><path d='M0'/></svg></p>", "x KATA1 KATA2"),
    ("<map><area href='https://e.org/a' alt='KATA1'><area href='https://e.org/a' alt='KATA1'><area href='/b' title='KATA2'>"
     "<area href='/c.html'><area href='/d?x=1'><area alt='no link'></map>", "[KATA1](https://e.org/a) [KATA2](/b) [/c.html](/c.html)"),
    ("<video src='https://e.org/v.mp4' title='KATA'></video>", "[Video: KATA](https://e.org/v.mp4)"),
    ("<img src='https://e.org/a.png' title='KATA1'> <img src='https://e.org/b.png' alt='b' title='KATA2'>",
     "[Picture: KATA1](https://e.org/a.png) [Picture: b - KATA2](https://e.org/b.png)"),
    ("<img srcset='https://e.org/a.png 1x, https://e.org/b.png 2x' alt='KATA'>", "[Picture: KATA](https://e.org/a.png)"),
    ("<p><a href='ftp://e.org/KATA.zip'>file</a> <a href='ftp://e.org/x'>e.org/x</a> <a href='javascript:void(0)'>open</a></p>",
     "file (ftp://e.org/KATA.zip) e.org/x open"),
    # Pages, components and pictures inside other elements.
    ("<p>a</p><iframe srcdoc='<title>t</title><p>KATA</p><script>x</script>'></iframe>", "a\n\nKATA"),
    ("<div><template shadowrootmode=open><p>KATA</p></template></div><template><p>draft</p></template>", "KATA"),
    ("<div><template shadowmode=open><p>KATA</p></template></div>", "KATA"),
    ("<style>.n::before, i:after {content: 'KATA1 '} /* .n:before {content: 'no'} */ p:after {content: '\\e900'} @media print {.n:before {content: 'no'}}"
     " b:after {content: ' /'}</style><p class=n>x</p><p><i>y </i><b>z</b></p>", "KATA1 x\n\n*y KATA1* **z**"),
    ("<object data='https://e.org/a.svg'>KATA</object>", "[Picture: KATA](https://e.org/a.svg)"),
    ("<svg><image href='https://e.org/a.png'/><a xlink:href='https://e.org/b'><text>KATA</text></a></svg>",
     "[Picture](https://e.org/a.png) [KATA](https://e.org/b)"),
    ("<svg><text>Jan</text><text>Feb</text><text>1<tspan>0</tspan><tspan x=5>20</tspan></text><metadata>image/svg+xml</metadata></svg>", "Jan Feb 10 20"),
    ("<p>go <a href='https://e.org'><svg><title>KATA</title></svg></a></p>", "go [KATA](https://e.org)"),  # not the title of the page
    # Text that would join the words, lines or items beside it.
    ("<textarea>KATA1\nKATA2</textarea>", "KATA1  \nKATA2"),
    ("<p>a<ul><li>b</ul>KATA1</p>KATA2", "a\n\n- b\n\nKATA1\n\nKATA2"),
    ("<p>KATA1<span style='display:block'>KATA2</span>KATA3</p>", "KATA1 KATA2 KATA3"),
    ("KATA1<p></p>KATA2<div></div>KATA3", "KATA1\n\nKATA2\n\nKATA3"),
    ("<ul><li>a<ul><li>b</li></ul>KATA</li><li>c<ol><li>d</li></ol></li></ul>", "- a\n  - b\n\n  KATA\n- c\n  1. d"),
    ("<ul>KATA1<li>a</li>KATA2 <b>x</b><li>b</li></ul>", "KATA1\n\n- a\n\nKATA2 **x**\n\n- b"),
    ("<ruby>A<rt>KATA1<rb>B<rt>KATA2</ruby> <ruby>C<rp>(<rt>KATA3<rp>)</ruby>", "A(KATA1)B(KATA2) C(KATA3)"),
    # Numbers and signs with a meaning.
    ("<ol style='list-style-type:lower-alpha'><li>a<li>b</ol><ol><li style='list-style: upper-roman'>c</ol><ol start=-1><li>d<li>e</ol>",
     "- a. a\n- b. b\n\n- I. c\n\n- -1. d\n- 0. e"),
    ("<p>e<sup>x<sup>2</sup></sup> a<sub>i<sub>j</sub></sub></p>", "e<sup>x<sup>2</sup></sup> a<sub>i<sub>j</sub></sub>"),
    ("<p>x<sup>[a]<i>(javascript:b)</i><sup>|</sup></sup></p>", "x<sup>[a&#93;(javascript:b)<sup>&#124;</sup></sup>"),
    ("<pre>10<sup>5</sup> H<sub>2</sub>O</pre>", "```\n10^5 H_2O\n```"),
    ("<pre>a <a href='https://e.org/KATA'>b</a> <a href='https://e.org/c'>e.org/c</a> <a href='#d'>d</a><img src='https://e.org/i.png' alt='i'></pre>",
     "```\na b e.org/c d\n```\n\n[Picture: i](https://e.org/i.png)\n\n- [b](https://e.org/KATA)"),
    ("<pre><table><tr><td>a</td><td>b</td></tr><tr><td>c</td></tr></table></pre>", "```\na\tb\t\nc\t\n\n```"),
    # Formulas.
    ("<math><mroot><mi>x</mi><mn>3</mn></mroot><mo>=</mo><mfrac linethickness=0><mi>n</mi><mi>k</mi></mfrac></math>", "(x)^(1/3)=(n over k)"),
    ("<math><mi>f</mi><mfenced><mi>a</mi><mi>b</mi></mfenced><mfenced open='{' close='}' separators=';'><mi>c</mi><mi>d</mi></mfenced></math>", "f(a,b){c;d}"),
    ("<math><munder><mi>lim</mi><mi>n</mi></munder><mover><mi>x</mi><mo>¯</mo></mover></math>", r"lim\_nx¯"),
    ("<math><mmultiscripts><mi>C</mi><mn>1</mn><none/><mprescripts/><mn>6</mn><mn>14</mn></mmultiscripts></math>", r"\_6^14C\_1"),
    ("<math><mtable><mlabeledtr><mtd>(1)</mtd><mtd><mi>x</mi></mtd></mlabeledtr></mtable></math>", "(1), x"),
    ("<math alttext='KATA'></math>", "KATA"),
    ("<m:math><m:mfrac><m:mn>1</m:mn><m:mn>2</m:mn></m:mfrac></m:math>", "1/2"),
    # What browsers show beside other words, or not at all.
    ("<div><h2>KATA</h2><a class=anchor aria-label='Permalink: KATA' href='#kata'><svg><path/></svg></a></div>", "## KATA"),
    ("<h2>KATA<a href='#a' title='Direct link'>&#8203;</a></h2>", "## KATA"),
    ("<a href='https://e.org'><svg aria-label='KATA'><path/></svg> Kata</a>", "[Kata](https://e.org)"),
    ("<map><area href='javascript:x(1)'><area href='//e.org/a'></map>", "[//e.org/a](https://e.org/a)"),
    ("<object data='a.svg'><img src='https://e.org/a.png' alt='KATA'></object>", "[Picture: KATA](https://e.org/a.png)"),
    ("<pre>10<sup></sup> a<sub> </sub><sup>2</sup></pre>", "```\n10 a ^2\n```"),
    ("<pre><a href='https://e.org/s'>a</a></pre><pre><a href='https://e.org/s'>a</a></pre>", "```\na\n```\n\n- [a](https://e.org/s)\n\n```\na\n```"),
    ("<p>a <input type=hidden placeholder=KATA></p>", "a"),
    ("<img src='![a](https://e.org/p.png)' alt=K>", "![K](!%5Ba%5D(https://e.org/p.png))"),
    # Old tags.
    ("<p>KATA1</br>KATA2<br>KATA3</br >KATA4<br></br>KATA5</p>", "KATA1  \nKATA2  \nKATA3  \nKATA4  \nKATA5"),
    ("<b>KATA1<p></b>KATA2", "**KATA1**\n\nKATA2"),
    ("<xmp><b>KATA1</b> &amp;</xmp><listing>KATA2\n  x</listing><xmp>a", "```\n<b>KATA1</b> &amp;\n```\n\n```\nKATA2\n  x\n```\n\na"),
    # The name of a linked file, never its folder or server.
    ("<p><a href='file:///C:/Users/Rina/KATA%201.doc#x'>a</a> <a href='\\\\srv\\share\\KATA2.xls'>b</a> <a href='C:\\Rina\\KATA3.txt'>c</a></p>",
     "a (KATA 1.doc) b (KATA2.xls) c (KATA3.txt)"),
    ("<p><a href='file:///C:/x/KATA.htm#_Toc1'>Chapter</a></p>", "Chapter"),  # Word writes this for its own contents
    ("<p><a href='file://srv.org/'>a</a> <a href='\\\\srv.org'>b</a> <a href='file:///C:/Users/Rina'>c</a> <a href='C:/b.doc'>B.doc</a></p>", "a b c B.doc"),
    ("<map><area href='file://srv/x/KATA.html'><area href='/b' alt='C:\\Rina\\KATA.html'></map>", "KATA.html [KATA.html](/b)"),
    # Comments end where browsers end them.
    ("<p>a</p><!--> <p>KATA1</p> <!-- b --!> <p>KATA2</p> <!--[if !IE]><!--><p>KATA3</p><!--<![endif]-->", "a\n\nKATA1\n\nKATA2\n\nKATA3"),
])
def test_places_of_a_page(tmp_path, body, expected):
    assert convert(tmp_path / "page.html", "<!doctype html><meta charset=utf-8>" + body).markdown == expected


def test_a_page_is_read_in_the_encoding_of_its_xml_declaration(tmp_path):
    page = '<?xml version="1.0" encoding="iso-8859-2"?><html><body><p>zażółć gęślą</p></body></html>'
    assert convert(tmp_path / "page.xhtml", page.encode("iso-8859-2")).markdown == "zażółć gęślą"


DTD = """<!DOCTYPE html [<!-- isn't --><!ENTITY firm "PT Maju's"><!ENTITY dash '&#8212;'><!ENTITY far SYSTEM "file:///C:/a.txt">
<!ENTITY tag "<img src=x onerror=x>"><!ENTITY two "&firm;&firm;">]>"""


@pytest.mark.parametrize("name", ["a.xhtml", "a.epub"])
def test_only_plain_words_of_the_doctype_are_filled_in(tmp_path, name):
    page = DTD + "<html><body><p>&firm; &dash; KATA</p><p>&far; &tag; &two;</p></body></html>"
    data = io.BytesIO(book({"a": ""}))
    with zipfile.ZipFile(data, "a") as package, pytest.warns(UserWarning):  # the same name again: readers take the last one
        package.writestr("a.xhtml", page)
    markdown = convert(tmp_path / name, page if name == "a.xhtml" else data.getvalue()).markdown
    assert "PT Maju's — KATA" in markdown and "]>" not in markdown
    assert "PT Maju" not in markdown.partition("KATA")[2] and "a.txt" not in markdown and "<img" not in markdown


def test_entities_and_stray_tags_cost_no_time_or_memory(tmp_path):
    page = f'<!DOCTYPE html [<!ENTITY a "{"x" * 200}">]><p>' + "&a;" * 100_000
    assert len(convert(tmp_path / "a.xhtml", page).markdown) < 1_000_000
    started = time.perf_counter()
    convert(tmp_path / "a.html", "</p> " * 30_000 + "<xmp " * 50_000 + "</xmp>")
    assert time.perf_counter() - started < 8


@pytest.mark.parametrize("pictures", ["<img src='bar.gif'>" * 9, "<img src='file.gif' alt='[TXT]'>" * 2, "".join(f"<img src='{n}.gif'>" for n in range(4))])
def test_icons_in_preformatted_text_are_named_and_no_list_of_pictures(tmp_path, pictures):
    result = convert(tmp_path / "page.html", f"<pre>a{pictures}</pre>")
    assert result.markdown == "```\na\n```"
    assert result.warnings == ("Small pictures inside preformatted text were left out.",)


@pytest.mark.parametrize("body", [
    "<iframe srcdoc='<a href=&quot;javascript:x&quot;>a</a><img src=x onerror=x>&amp;lt;img src=x onerror=y>'></iframe>",
    "<input placeholder='<img src=x onerror=x>[a](javascript:x)'><abbr title='<img src=x onerror=x>'>a</abbr>",
    "<map><area href='javascript:x' alt='a'><area href='https://e.org' alt='](javascript:x)<img src=x onerror=x>'></map>",
    "<svg><a xlink:href='javascript:x' aria-label='<svg onload=x>'></a></svg><math alttext='<img src=x onerror=x>'></math>",
    "<pre><a href='javascript:x'>a</a><a href='https://e.org/&quot;)<img src=x onerror=x>'>](javascript:x)</a></pre>",
])
def test_words_from_attributes_never_become_active(tmp_path, body):
    markdown = re.sub(r"```.*?```", "", convert(tmp_path / "page.html", body).markdown, flags=re.S)
    assert re.search(r"(?<!\\)<(?:img|svg|script)", markdown) is None
    assert re.search(r"(?<!\\)\]\(<?javascript", markdown) is None


# Mail

HEAD = "From: Ani <ani@e.org>\n{}Subject: S\n"


def mixed(*parts, kind="mixed", mark="XX"):
    return f"Content-Type: multipart/{kind}; boundary={mark}\n\n" + "".join(f"--{mark}\n{part}\n" for part in parts) + f"--{mark}--\n"


@pytest.mark.parametrize("fields, shown", [
    ("Sender: Budi <budi@e.org>\n", "**Sender:** Budi"),
    ("Newsgroups: comp.text\n", "**Newsgroups:** comp.text"),
    ("Importance: High\nSensitivity: Private\n", "**Importance:** High  \n**Sensitivity:** Private"),
    ("Resent-From: Cici <c@e.org>\nResent-To: d@e.org\nResent-Date: Tue, 2 Jan 2024 10:00:00 +0700\n",
     "**Resent-From:** Cici \\<c@e.org>  \n**Resent-To:** d@e.org  \n**Resent-Date:** Tue, 2 Jan 2024 10:00:00 +0700"),
])
def test_headers_that_mail_programs_show(tmp_path, fields, shown):
    assert shown in convert(tmp_path / "a.eml", HEAD.format(fields) + "\nbody").markdown


@pytest.mark.parametrize("fields", ["Sender: ani@e.org\n", "Sender: list-bounces@e.org\n", "Sender: l@e.org\nList-Id: <l.e.org>\n", "Sender: A-L@LIST.E.ORG\n", "Importance: normal\n"])
def test_headers_that_tell_a_reader_nothing_stay_away(tmp_path, fields):
    assert convert(tmp_path / "a.eml", HEAD.format(fields) + "\nbody").markdown == "# S\n\n**From:** Ani \\<ani@e.org>\n\nbody"


@pytest.mark.parametrize("body, shown", [
    (mixed("Content-Type: message/disposition-notification\n\nFinal-Recipient: rfc822; b@e.org\nDisposition: manual; displayed\n", kind="report"),
     "### Read receipt\n\nFinal-Recipient: rfc822; b@e.org  \nDisposition: manual; displayed"),
    (mixed("Content-Type: message/news\n\nFrom: b@e.org\nSubject: KATA\n\ninside"), "### KATA\n\n**From:** b@e.org\n\ninside"),
    (mixed('Content-Type: message/external-body; access-type=URL; URL="https://e.org/KATA"\n\nContent-Type: image/png\n\n'),
     "- File kept elsewhere (https://e.org/KATA)"),
    (mixed('Content-Type: message/external-body; access-type=anon-ftp; site=ftp.e.org; directory=pub; name="KATA.txt"\n\nContent-Type: text/plain\n\n'),
     "- KATA.txt (ftp.e.org/pub/KATA.txt)"),
    (mixed('Content-Type: message/external-body; access-type=local-file; name="C:\\\\Users\\\\KATA.txt"\n\nContent-Type: text/plain\n\n'), "- KATA.txt (message"),
    (mixed('Content-Type: message/external-body; access-type=x; URL="file://srv/a/KATA.txt"\n\nContent-Type: text/plain\n\n'), "- KATA.txt (message"),
    (mixed("Content-Type: application/x-a\nContent-Description: C:\\Users\\KATA.x\n\nx"), "- KATA.x (application/x-a, 1 bytes)"),
    (mixed("Content-Type: text/html\n\nKATA1</br>KATA2"), "KATA1  \nKATA2"),
    (mixed("Content-Type: text/calendar\n\nBEGIN:VEVENT\nATTACH:file:///C:/Users/KATA.pdf\nATTACH;FILENAME=\"C:\\Users\\b.pdf\":x\nEND:VEVENT\n"), "**Attached:** KATA.pdf, b.pdf"),
    (mixed("Content-Type: application/x-a\nContent-Description: KATA\n\nx"), "- KATA (application/x-a, 1 bytes)"),
    # The files of the version that is not shown.
    (mixed(mixed("Content-Type: text/plain\n\nplain", "Content-Type: application/x-a; name=KATA.bin\nContent-Disposition: attachment\n\nx", mark="YY"),
           "Content-Type: text/html\n\n<b>rich</b>", kind="alternative"), "**rich**\n\n## Attachments\n\n- KATA.bin"),
])
def test_parts_of_a_mail(tmp_path, body, shown):
    assert shown in convert(tmp_path / "a.eml", HEAD.format("") + body).markdown


def test_every_field_of_an_invitation(tmp_path):
    event = """SUMMARY:S
RDATE:20240109T030000Z,20240110
RECURRENCE-ID:20240108T030000Z
CONFERENCE;VALUE=URI:https://e.org/meet
RESOURCES:Beamer
CONTACT:Desk
ATTENDEE;CN="Budi; IT";PARTSTAT=DECLINED:mailto:b@e.org
ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:c@e.org
CATEGORIES:Team
ATTACH:https://e.org/a.pdf
ATTACH;FILENAME=b.pdf;ENCODING=BASE64;VALUE=BINARY:AAAA
COMMENT:Late
X-ALT-DESC;FMTTYPE=text/html:<p>Bring <b>cake</b></p><script>x</script>"""
    markdown = convert(tmp_path / "a.eml", HEAD.format("") + "Content-Type: text/calendar\n\nBEGIN:VEVENT\n" + event + "\nEND:VEVENT\n").markdown
    assert markdown.partition("**Event:** ")[2] == (
        "S  \n**Also on:** 2024-01-09 03:00 UTC, 2024-01-10  \n**Changed date:** 2024-01-08 03:00 UTC  \n**Conference:** <https://e.org/meet>  \n"
        "**Resources:** Beamer  \n**Contact:** Desk  \n**Attendees:** Budi; IT \\<b@e.org> (declined), c@e.org  \n**Categories:** Team  \n"
        "**Attached:** <https://e.org/a.pdf>, b.pdf  \n**Comment:** Late\n\nBring  \ncake")


def test_properties_that_outlook_shows(tmp_path):
    words = "Keywords".encode("utf-16-le")
    cloud = "__attach_version1.0_#00000000/"
    data = compound_file({
        "__properties_version1.0": fixed((0x17, 3, 2), (0x36, 3, 3)),
        "__nameid_version1.0/__substg1.0_00030102": struct.pack("<IHH", 0, 5, 0),
        "__nameid_version1.0/__substg1.0_00040102": struct.pack("<I", len(words)) + words,
        **substance(p001A001F="IPM.Note", p0042001F="Ani", p5D02001F="ani@e.org", p0C1A001F="Budi", p5D01001F="budi@e.org", p0050001F="Desk",
                    p1000001F="body"),
        "__substg1.0_8000101F-00000000": "Red\0".encode("utf-16-le"), "__substg1.0_8000101F-00000001": "Blue\0".encode("utf-16-le"),
        cloud + "__properties_version1.0": fixed((0x3705, 3, 7), head=8), **substance(cloud, p3707001F="KATA.docx", p370D001F="https://e.org/KATA"),
    })
    assert convert(tmp_path / "a.msg", data).markdown == (
        "**From:** Ani \\<ani@e.org>  \n**Sender:** Budi \\<budi@e.org>  \n**Reply-To:** Desk  \n**Importance:** High  \n**Sensitivity:** Confidential  \n"
        "**Categories:** Red, Blue\n\nbody\n\n## Attachments\n\n- KATA.docx (https://e.org/KATA)")


def test_what_stands_behind_the_end_of_a_name_is_no_name(tmp_path):
    data = compound_file({"__properties_version1.0": fixed(), **substance(
        p001A001F="IPM.Note", p0042001F="Ani\0\0\u4d53", p5D02001F="ani@e.org", p0C1A001F="\0\u8100\u1f2b\u4100", p1000001F="body\0more")})
    assert convert(tmp_path / "a.msg", data).markdown == "**From:** Ani \\<ani@e.org>\n\nbodymore"


def test_every_phone_of_a_contact(tmp_path):
    numbers = {0x3A02: "Callback", 0x3A19: "Office", 0x3A1A: "Primary phone", 0x3A1D: "Radio phone", 0x3A1E: "Car phone", 0x3A21: "Pager",
               0x3A23: "Other fax", 0x3A2C: "Telex", 0x3A2D: "ISDN", 0x3A2E: "Assistant's phone", 0x3A2F: "Home phone 2", 0x3A4B: "TTY", 0x3A57: "Company phone"}
    data = compound_file({"__properties_version1.0": fixed(), **substance(
        p001A001F="IPM.Contact", **{f"p{number:04X}001F": f"KATA{number}" for number in numbers})})
    markdown = convert(tmp_path / "a.msg", data).markdown
    assert [label for number, label in numbers.items() if f"**{label}:** KATA{number}" not in markdown] == []


def test_every_kind_of_frame_in_a_web_archive(tmp_path):
    page = "<frameset><frame src='a.xhtml'><frame src='b.txt'><frame src='gone.html'></frameset>"
    parts = [f"Content-Type: {kind}\nContent-Location: http://e.org/{name}\n\n{text}" for kind, name, text in (
        ("text/html", "", page), ("application/xhtml+xml", "a.xhtml", "<p>KATA1</p>"), ("text/plain", "b.txt", "KATA2 <b>"))]
    result = convert(tmp_path / "a.mht", "From: <Saved by Blink>\nSubject: S\n" + mixed(*parts, kind="related"))
    assert result.markdown == "# S\n\nKATA1\n\nKATA2 \\<b>"
    assert result.warnings == ("A frame of this page is not in the file, or it shows no page.",)


def test_a_page_that_no_frame_of_a_web_archive_shows_is_told(tmp_path):
    parts = [f"Content-Type: text/html\nContent-Location: http://e.org/{name}\n\n{text}" for name, text in (
        ("", "<p>a</p><iframe src='dot.html' width=1 height=1></iframe>"), ("dot.html", "x"), ("slide2.html", "<p>b</p>"))]
    result = convert(tmp_path / "a.mht", "From: <Saved by Blink>\nSubject: S\n" + mixed(*parts, kind="related"))
    assert "1 page(s) of this web archive that no frame shows were left out." in result.warnings


# Books

def book(pages, metadata="<dc:title>B</dc:title>", spine=("a",), more="", files=()):
    data = io.BytesIO()
    with zipfile.ZipFile(data, "w") as package:
        package.writestr("META-INF/container.xml", "<container><rootfiles><rootfile full-path='p.opf'/></rootfiles></container>")
        package.writestr("p.opf", "<package xmlns:dc='d'><metadata>" + metadata + "</metadata><manifest>" + more + "".join(
            f"<item id='{name}' href='{name}.xhtml' media-type='application/xhtml+xml'/>" for name in pages)
            + "</manifest><spine>" + "".join(f"<itemref idref='{name}'/>" for name in spine) + "</spine></package>")
        for name, body in pages.items():
            package.writestr(name + ".xhtml", f"<html><body>{body}</body></html>")
        for name, content in files:
            package.writestr(name, content)
    return data.getvalue()


@pytest.mark.parametrize("pages, expected", [
    ({"a": "<p>x</p><aside epub:type='footnote' hidden='hidden'>KATA</aside><li role='doc-endnote' style='display:none'>KATA2</li>"}, "x\n\nKATA\n\n- KATA2"),
    ({"a": "<p>see <a href='n.xhtml#n1'>note</a></p>", "n": "<p>KATA</p>", "unused": "<p>draft</p>"}, "see note\n\nKATA"),
    ({"a": "<pre><![CDATA[if a < b: <i>KATA</i>]]></pre>"}, "```\nif a < b: <i>KATA</i>\n```"),
    ({"a": "<p>half <m:math><m:mfrac><m:mn>1</m:mn><m:mn>2</m:mn></m:mfrac></m:math></p>"}, "half 1/2"),
    ({"a": "<p>one<span epub:type='pagebreak' role='doc-pagebreak' aria-label='13'/>word</p>"}, "oneword"),
])
def test_places_of_a_book(tmp_path, pages, expected):
    assert convert(tmp_path / "a.epub", book(pages)).markdown == "# B\n\n" + expected


def test_a_page_that_nothing_in_a_book_leads_to_is_told(tmp_path):
    pages = {"a": "<p>see <a href='n.xhtml'>n</a></p>", "n": "<p>b</p>", "unused": "<p>draft</p>"}
    assert "1 page(s) of this book that neither its reading order nor a link leads to were left out." in convert(tmp_path / "a.epub", book(pages)).warnings


def test_titles_cover_and_drawings_of_a_book(tmp_path):
    cover = "<item id='c' href='c.png' media-type='image/png'/><item id='s' href='s.png' media-type='image/png'/>"
    metadata = "<dc:title>B</dc:title><dc:title>KATA</dc:title><dc:creator>Ani</dc:creator><meta name='cover' content='c'/>"
    files = [("c.png", PNG), ("s.png", PNG)]
    markdown = convert(tmp_path / "a.epub", book({"a": "<object data='s.png' type='image/png'>drawing</object>"}, metadata, more=cover, files=files)).markdown
    assert re.sub(r"\(data:.*?\)", "()", markdown).startswith("# B\n\nKATA\n\nAni\n\n![Cover]") and "![drawing]" in markdown
    shown = convert(tmp_path / "b.epub", book({"a": "<img src='c.png' alt='front'/>"}, metadata, more=cover, files=files)).markdown
    assert "Cover" not in shown
