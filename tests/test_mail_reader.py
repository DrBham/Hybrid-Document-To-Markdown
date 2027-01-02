"""E-mail messages (.eml, .msg, winmail.dat) and web archives under the name of an Office file."""
import base64
import re
import struct
import time

import pytest

from compound_file import compound_file
from document_converter.converters.outlook_reader import decompress_rtf
from document_converter.core.models import UnsupportedSource
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter

PNG = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==")
HEAD = b"From: Rina <rina@example.org>\nSubject: Laporan\nMIME-Version: 1.0\n"


@pytest.fixture
def convert(tmp_path):
    def run(data, name="mail.eml"):
        path = tmp_path / name
        path.write_bytes(data)
        result = ConverterRouter(options=ConversionOptions(metadata_mode="omit", encoding="auto")).convert(path)
        return result.markdown, result.warnings
    return run


def parts(kind, *items):
    """A multipart body; each item is its headers, an empty line and its content."""
    return b"Content-Type: multipart/" + kind + b"; boundary=XX\n\n" + b"".join(b"--XX\n" + item + b"\n" for item in items) + b"--XX--\n"


def encoded(data):
    return b"Content-Transfer-Encoding: base64\n\n" + base64.encodebytes(data)


def test_headers_as_people_read_them(convert):
    markdown, _ = convert(
        b'Received: from x\nFrom: "Budi" <budi@example.org>\nTo: <a@example.org>,\n "Sari, Dewi" <b@example.org>\n'
        b"Subject: =?utf-8?B?" + base64.b64encode("é".encode()[:1]).rstrip(b"=") + b"?= =?utf-8?Q?=A9_tarif?=\n"
        b"Date: Tue, 4 Mar 2025 09:00:00 +0700\n\nHalo\n")
    assert markdown.splitlines() == [
        "# é tarif", "", r"**From:** Budi \<budi@example.org>  ", r'**To:** a@example.org, "Sari, Dewi" \<b@example.org>  ',
        "**Date:** Tue, 4 Mar 2025 09:00:00 +0700", "", "Halo"]


def test_plain_text_keeps_lines_quotes_and_columns(convert):
    markdown, _ = convert(HEAD + b"Content-Type: text/plain; format=flowed\n\nSatu \ndua.\nTiga\n\n> kutipan\n>> dalam\n\n"
                          b"Apel      10\nJeruk     20\nMangga    30\n\n-- \nRina\nsee http://example.org/a_b.\n")
    assert "Satu dua.  \nTiga" in markdown
    assert "> kutipan\n>\n> > dalam" in markdown
    assert "```\nApel      10\nJeruk     20\nMangga    30\n```" in markdown
    assert "Rina  \nsee <http://example.org/a_b>." in markdown


def test_document_text_never_becomes_active(convert):
    markdown, _ = convert(b'From: "<script>x</script>" <a@b>\nSubject: [x](javascript:x) <img src=x onerror=x>\n\n'
                          b"[x](javascript:alert(1)) <script>alert(1)</script>\n")
    assert not re.search(r"(?<!\\)<(?:script|img)|(?<!\\)\]\(javascript", markdown)


def test_html_body_pictures_and_attachments(convert):
    body = (b'Content-Type: text/html; charset=utf-8\n\n<p>Halo <b>Budi</b> <img src="cid:p1@x" alt="Logo">'
            b'<img src="https://example.org/a.png" alt="Promo"><img src="https://example.org/t.gif" width="1" height="1">'
            b'<a href="javascript:x">klik</a><pre><!-- <title>')
    picture = b"Content-Type: image/png; name=logo.png\nContent-ID: <p1@x>\n" + encoded(PNG)
    text = b"Content-Type: text/plain; name=\"catatan.txt\"\nContent-Disposition: attachment\n" + encoded(b"Isi catatan")
    other = b"Content-Type: application/zip\nContent-Disposition: attachment; filename*=utf-8''..%2Fdata%20%C3%A9.zip\n\nPK"
    markdown, warnings = convert(HEAD + parts(b"mixed", parts(b"related", body, picture).replace(b"XX", b"YY"), text, other))
    assert "Halo **Budi** ![Logo](data:image/png;base64," in markdown
    assert r"[[Picture: Promo]](https://example.org/a.png)" in markdown and "t.gif" not in markdown
    assert "javascript" not in markdown and "logo.png" not in markdown
    assert "- catatan.txt (text/plain, 11 bytes)\n- data é.zip (application/zip, 2 bytes)" in markdown
    assert markdown.rstrip().endswith("### catatan.txt\n\nIsi catatan")
    assert "Pictures on the web are only named: they were not fetched." in warnings


def test_alternatives_show_one_body(convert):
    plain, page = b"Content-Type: text/plain\n\nTeks saja", b"Content-Type: text/html\n\n<p>Halaman</p>"
    assert "Teks" not in convert(HEAD + parts(b"alternative", plain, page))[0]
    assert "Teks saja" in convert(HEAD + parts(b"alternative", plain, b"Content-Type: text/html\n\n<html><body>&nbsp;</body></html>"))[0]


def test_wrong_character_sets_and_broken_parts(convert):
    page = "Почта России работает".encode("cp1251")
    assert "Почта России работает" in convert(HEAD + b"Content-Type: text/html; charset=windows-1251\n\n" + page)[0]
    assert "café" in convert(HEAD + b"Content-Type: text/plain; charset=x-unknown\n\n" + "café".encode())[0]
    name = b'Content-Type: application/zip; name="ci\xc3\xableo.zip"\n\nPK'
    markdown, warnings = convert(HEAD + parts(b"mixed", b"Content-Type: text/plain\n" + encoded(b"Terpotong di sini")[:-5], name)[:-9])
    assert "Terpotong di" in markdown and "ciëleo.zip" in markdown
    assert "This message breaks off before its end; its last part may be incomplete." in warnings


def test_attached_messages_and_reports(convert):
    inner = b"Content-Type: message/rfc822\n\nSubject: Dalam\nFrom: x@example.org\n\nIsi dalam"
    status = b"Content-Type: message/delivery-status\n\nTidak terkirim\n\nAction: failed\nStatus: 5.1.1\n"
    markdown, _ = convert(HEAD + parts(b"report", b"Content-Type: text/plain\n\nLuar", status, inner))
    assert "- Dalam (message)" in markdown
    assert "### Dalam\n\n**From:** x@example.org\n\nIsi dalam" in markdown
    assert "Tidak terkirim" in markdown and "Action: failed  \nStatus: 5.1.1" in markdown
    deep = HEAD + b"".join(b"Content-Type: message/rfc822\n\nSubject: s%d\n" % number for number in range(9)) + b"\nakhir"
    assert "Messages nested more than 5 deep are not converted." in convert(deep)[1]


def test_headings_of_an_attached_file_stand_below_its_name(convert):
    page = b"Content-Type: text/html\nContent-Disposition: attachment; filename=plan.html\n\n<h1>Plan</h1><p>One<h2>Cost</h2><p>Two"
    markdown, _ = convert(HEAD + parts(b"mixed", page))
    assert markdown.rstrip().endswith("### plan.html\n\n#### Plan\n\nOne\n\n##### Cost\n\nTwo")


def test_invitation(convert):
    calendar = (b"Content-Type: text/calendar; charset=utf-8\n\nBEGIN:VCALENDAR\nBEGIN:VEVENT\nSUMMARY:Rapat\\, tim\n"
                b"DTSTART;TZID=Asia/Jakarta:20250304T090000\nDTEND:20250304T030000Z\nLOCATION:Ruang\n  2\n"
                b"ORGANIZER;CN=Rina:mailto:rina@example.org\nBEGIN:VALARM\nDESCRIPTION:Reminder\nEND:VALARM\nEND:VEVENT\nEND:VCALENDAR")
    assert ("**Event:** Rapat, tim  \n**Start:** 2025-03-04 09:00 (ASIA/JAKARTA)  \n**End:** 2025-03-04 03:00 UTC  \n"
            "**Place:** Ruang 2  \n**Organizer:** Rina \\<rina@example.org>") in convert(HEAD + calendar)[0].replace("Asia/Jakarta", "ASIA/JAKARTA")


def ber(tag, *content):
    content = b"".join(content)
    return bytes([tag, 0x82]) + len(content).to_bytes(2) + content


def test_signed_and_encrypted_messages(convert):
    head = HEAD + b"Content-Type: application/pkcs7-mime; name=smime.p7m\n"
    inner = b"Content-Type: text/plain\n\nIsi bertanda tangan"
    signed = ber(0x30, b"\6\x09\x2a\x86\x48\x86\xf7\x0d\1\7\2", ber(0xA0, ber(
        0x30, b"\2\1\1", b"\x31\0", b"\x30\x80\6\x09\x2a\x86\x48\x86\xf7\x0d\1\7\1\xa0\x80\x24\x80", ber(4, inner[:9]), ber(4, inner[9:]), bytes(6))))
    markdown, warnings = convert(head + encoded(signed))
    assert "Isi bertanda tangan" in markdown and warnings == ("This message has a digital signature; it was not checked.",)
    for data in (signed.replace(b"\1\7\2", b"\1\7\3"), signed[:20], b""):
        assert "This message is encrypted." in convert(head + encoded(data))[0]


def test_web_archive_with_frames_and_pictures(convert):
    page = (b'Content-Type: text/html\nContent-Location: http://example.org/a/i.html\n\n<html><head><title>Judul</title></head><body>'
            b'<p>Atas <a href="../b.html">b</a></p><img src="p.png" alt="P"><iframe src="cid:f@x"></iframe><iframe src="cid:f@x"></iframe><p>Bawah</p>')
    frame = b"Content-Type: text/html\nContent-ID: <f@x>\n\n<title>T</title><b>Bingkai<iframe src='http://example.org/a/i.html'>"
    picture = b"Content-Type: image/png\nContent-Location: http://example.org/a/p.png\n" + encoded(PNG)
    markdown, _ = convert(b"MIME-Version: 1.0\nSubject: S\n" + parts(b"related", page, frame, picture), "page.doc")
    assert markdown.startswith("# Judul\n\nAtas [b](http://example.org/b.html)\n\n![P](data:image/png;base64,")
    assert markdown.count("Bingkai") == 1 and markdown.count("Atas") == 1 and markdown.endswith("Bawah")


def test_workbook_archive_has_a_section_per_sheet(convert):
    names = b"".join(b'<x:ExcelWorksheet><x:Name>%s</x:Name>%s<x:WorksheetSource HRef="b_files/s%d.htm"/></x:ExcelWorksheet>' % item for item in (
        (b"A &amp; B", b"", 1), (b"Rahasia", b"<x:Visible>SheetHidden</x:Visible>", 2), (b"C", b"", 3)))
    root = b"Content-Type: text/html\nContent-Location: file:///C:/1/b.htm\n\n<html><!--[if gte mso 9]>" + names + b'<![endif]--><frameset><frame src="b_files/s1.htm">'
    sheets = [b"Content-Type: text/html\nContent-Location: file:///C:/1/b_files/s%d.htm\n\n<table><tr><td>k%d<td>1<tr><td>x<td>2</table>" % (n, n)
              for n in (3, 2, 1)]
    markdown, warnings = convert(b"MIME-Version: 1.0\n" + parts(b"related", root, *sheets), "book.xls")
    assert re.findall(r"^## .*|\bk\d", markdown, re.M) == ["## A & B", "k1", "## C", "k3"]
    assert "Hidden worksheet skipped: Rahasia" in warnings


def fixed(*values, head=32):
    """A property stream; values are (number, type, eight bytes or an integer)."""
    return bytes(head) + b"".join(struct.pack("<HHIQ", kind, number, 6, value) for number, kind, value in values)


def substance(prefix="", **texts):
    return {f"{prefix}__substg1.0_{name[1:]}": value.encode("utf-16-le") if isinstance(value, str) else value for name, value in texts.items()}


def test_outlook_message(convert):
    names = struct.pack("<IHH", 0x820D, 6, 0) + struct.pack("<IHH", 0x8208, 6, 1)
    start = 133_855_200_000_000_000  # 2025-03-04 00:00 UTC
    data = compound_file({
        "__properties_version1.0": fixed((0x3FFD, 3, 1251), (0x3FDE, 3, 1251), (0x39, 0x40, start), (0x8000, 0x40, start)),
        "__nameid_version1.0/__substg1.0_00030102": names,
        **substance(p001A001F="IPM.Appointment", p0037001E="Отчёт".encode("cp1251"), p0042001F="Rina", p5D02001F="rina@example.org",
                    p8001001F="Ruang 2", p1000001F="teks",
                    p10130102='<p>Привет <img src="cid:i1"></p>'.encode("cp1251")),
        "__recip_version1.0_#00000000/__properties_version1.0": fixed((0x0C15, 3, 2), head=8),
        **substance("__recip_version1.0_#00000000/", p3001001F="Budi", p39FE001F="budi@example.org"),
        "__attach_version1.0_#00000000/__properties_version1.0": fixed((0x3705, 3, 1), head=8),
        **substance("__attach_version1.0_#00000000/", p3712001F="i1", p3707001F="i.png", p37010102=PNG),
        "__attach_version1.0_#00000001/__properties_version1.0": fixed((0x3705, 3, 5), head=8),
        "__attach_version1.0_#00000001/__substg1.0_3701000D/__properties_version1.0": fixed(head=24),
        **substance("__attach_version1.0_#00000001/__substg1.0_3701000D/", p0037001F="Lampiran", p1000001F="Isi lampiran"),
    })
    markdown, warnings = convert(data, "mail.msg")
    assert re.sub(r"base64,[\w+/=]+", "", markdown) == (
        "# Отчёт\n\n**From:** Rina \\<rina@example.org>  \n**Cc:** Budi \\<budi@example.org>  \n**Date:** 2025-03-04 00:00 UTC  \n"
        "**Start:** 2025-03-04 00:00 UTC  \n**Place:** Ruang 2\n\nПривет ![Image](data:image/png;)\n\n"
        "## Attachments\n\n- Lampiran (message)\n\n### Lampiran\n\nIsi lampiran")
    assert warnings == ()


def test_compressed_rich_text():
    """The example of MS-OXRTFCP 3.1."""
    packed = bytes.fromhex("2d0000002b0000004c5a4675f1c5c7a703000a007263706731323542320af32068656c090020627705b06c647d0a800fa0")
    assert decompress_rtf(packed) == rb"{\rtf1\ansi\ansicpg1252\pard hello world}" + b"\r\n"
    assert decompress_rtf(packed[:30]).startswith(rb"{\rtf1") and decompress_rtf(b"") == b""


def test_winmail_dat(convert):
    def attribute(level, name, data):
        return struct.pack("<BII", level, name, len(data)) + data + b"\0\0"

    def text(number, value):
        value = value.encode("utf-16-le")
        return struct.pack("<HHII", 0x1F, number, 1, len(value)) + value.ljust(-(-len(value) // 4) * 4, b"\0")

    properties = struct.pack("<I", 3) + text(0x1A, "IPM.Note") + struct.pack("<HHQ", 0x40, 0x39, 133_855_200_000_000_000) + text(0x1000, "Isi rapat")
    data = b"\x78\x9f\x3e\x22\1\0" + attribute(1, 0x69003, properties) + attribute(2, 0x69002, bytes(14)) \
        + attribute(2, 0x6800F, b"Isi berkas") + attribute(2, 0x69005, struct.pack("<I", 1) + text(0x3707, "berkas.txt"))
    head = HEAD + b"Content-Type: application/ms-tnef; name=winmail.dat\n"
    markdown, _ = convert(head + encoded(data))
    assert "Isi rapat\n\n## Attachments\n\n- berkas.txt (10 bytes)\n\n### berkas.txt\n\nIsi berkas" in markdown
    for end in range(0, len(data), 7):
        convert(head + encoded(data[:end]))
    assert "- winmail.dat" in convert(head + encoded(b"broken"))[0]


@pytest.mark.parametrize("name, data", [
    ("a.eml", bytes(range(256)) * 20), ("a.eml", b""), ("a.eml", bytes(3000)), ("a.msg", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(600)),
    ("a.msg", compound_file({"__properties_version1.0": bytes(32)})), ("a.eml", HEAD + b"Content-Type: message/rfc822\n\n" * 3000)])
def test_damaged_files_are_named(convert, name, data):
    with pytest.raises(UnsupportedSource, match="damaged"):
        convert(data, name)


def test_hostile_headers_stay_quick(convert):
    begin = time.process_time()
    for line in (b"=?utf-8?Q?a" * 20000, b'"a\\"' * 40000, b"<" * 50000):
        convert(b"From: " + line + b"\n\nhttp://a.b/" + b"(" * 20000 + b")" * 30000)
    assert time.process_time() - begin < 10
