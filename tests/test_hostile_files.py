"""Files made to attack the reader of the Markdown, the computer or the converter."""
import base64
import html
import io
import json
import re
import struct
import time
import zipfile
import zlib
from pathlib import Path

import docx
import openpyxl
import pytest
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from PIL import Image
from pdfminer.cmapdb import CMapDB
from pptx import Presentation

from document_converter.converters.office_package import DAMAGED, real_format
from document_converter.converters.pdf_text import _finish, _literal
from document_converter.core.models import UnsupportedSource
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter
from document_converter.core.serialization import escape_active, escape_behind_addresses, escape_inline, markdown_link, still_formulas
from document_converter.embedded_media.pictures import without_metadata
from document_converter.services.asset_package import AssetPackageExporter, export_with_folder
from tools.q5_corpus import make_pdf

IMAGE = "<img src=x onerror=alert(1)>"
LINK = "[a](javascript:alert(1))"
TEXTS = [IMAGE, "\\" + IMAGE, "\\\\" + IMAGE, LINK, "\\[a\\](javascript:alert(1))", "[r]: javascript:alert(1)", "`", "a ` " + IMAGE + " `",
         "```\n" + IMAGE, "~~~ " + IMAGE, "&lt;img&gt;", "[a](&#106;avascript:alert(1))", "</pre></table>" + IMAGE, "<javascript:alert(1)>",
         "https://a.example/x" + IMAGE, "www.a.example/`" + IMAGE + "`", "https://a.example/`" + IMAGE]
WORD = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"')

NS = {
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
    "presentation": "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0",
    "fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
    "svg": "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
    "chart": "urn:oasis:names:tc:opendocument:xmlns:chart:1.0",
    "manifest": "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0",
    "math": "http://www.w3.org/1998/Math/MathML",
    "xlink": "http://www.w3.org/1999/xlink",
    "dc": "http://purl.org/dc/elements/1.1/",
}


def unsafe(address):
    return re.match(r"(?!https?:|mailto:|data:image/)[a-z][a-z0-9+.-]*:|\\\\|/\\|//", address, re.I)


def active(markdown):
    """What a careless viewer (raw HTML on, every link scheme allowed) would run or load by itself."""
    found, block, fence = [], [], None
    for line in markdown.split("\n") + [""]:
        mark = re.match(r"[ >]*(?:[-*+] )?(`{3,}|~{3,})([^`]*)$", line)
        if fence:
            fence = None if mark and mark[1].startswith(fence) and not mark[2].strip(" \t") else fence
        elif mark and not (block and block[0].startswith("<")):
            fence = mark[1]
        elif line.strip():
            block.append(line)
            continue
        text, block = "\n".join(block), []
        # A bare address becomes a link up to the next space or "<", with every escape in it.
        text = re.sub(r"(?<![<(])(?:https?://|www\.)[^\s<]*", "address", text) if not text.startswith("<") else text
        if not text.startswith("<"):  # code spans, then escaped characters
            text = re.sub(r"\\([!-/:-@\[-`{-~])|(?<!`)(`+)(?!`)(?:.*?[^`])??\2(?!`)", " ", text, flags=re.S)
            found += re.findall(r"!\[[^\]]*\]\(<?https?:.*", text)
            for target in re.findall(r"(?:\]\(|^(?:[-*+] )?\[[^\]]*\]:)\s*<?([^\s>)]*)", text, re.M):
                if unsafe(html.unescape(target)):
                    found.append(target)
        found += re.findall(r"<(?:script|iframe|svg|javascript:|file:)[^>]*>", text)
        for inside in re.findall(r"<[a-z]+\s((?:[^<>\"']|\"[^\"]*\"|'[^']*')*)>", text):
            for name, value in re.findall(r"([\w:-]+)=(\"[^\"]*\"|'[^']*'|[^\s>]+)", inside):
                value = html.unescape(value.strip("\"'"))
                if name.startswith("on") or name in {"href", "src"} and unsafe(value) or name == "src" and value.startswith("http"):
                    found.append(f"{name}={value}")
    return found


def convert(path, **options):
    options = {"metadata_mode": "omit", "encoding": "auto", "text_mode": "readable", **options}
    return ConverterRouter(options=ConversionOptions(**options)).convert(path)


def write(tmp_path, name, content):
    path = tmp_path / name
    path.write_bytes(content if isinstance(content, bytes) else content.encode())
    return path


def package(tmp_path, name, parts):
    with zipfile.ZipFile(tmp_path / name, "w", zipfile.ZIP_DEFLATED) as archive:
        for part, data in parts.items():
            archive.writestr(part, data)
    return tmp_path / name


def opened(tmp_path, name, kind, body, **parts):
    spaces = " ".join(f'xmlns:{prefix}="{uri}"' for prefix, uri in NS.items())
    return package(tmp_path, name, {"content.xml": f"<office:document-content {spaces}><office:body><office:{kind}>{body}</office:{kind}>"
                                                   "</office:body></office:document-content>", **parts})


def png():
    def chunk(kind, data):
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0)) + chunk(
        b"IDAT", zlib.compress(b"\0\0\0\0")) + chunk(b"IEND", b"")


def test_the_viewer_of_these_tests_sees_attacks():
    for text in (IMAGE, LINK, "\\\\" + IMAGE, "[r]: javascript:x", "![a](https://t.example/p.png)", "<javascript:alert(1)>", "a ` b `" + IMAGE):
        assert active(text), text
    for text in ("\\" + IMAGE, "`" + IMAGE + "`", "```\n" + IMAGE + "\n```", "[a](https://t.example)"):
        assert not active(text), text


# Text -------------------------------------------------------------------------------


@pytest.mark.parametrize("text", TEXTS + [
    "```\n```\u00a0\n```\n" + IMAGE,          # a no-break space does not close a fence
    "  ```\nx\n```\n" + IMAGE,                 # an indented fence that a line at the margin closes
    "$$\n```\n$$\n" + IMAGE, "---\n```\n---\n" + IMAGE,  # fences inside a formula or front matter
    "[a](\njavascript:alert(1))", "[a](<java\tscript:alert(1)>)", "![a](https://t.example/p.png)", "[a](\\\\server\\share)"])
def test_plain_text_and_tables(tmp_path, text):
    for name, content in (("a.txt", "Halo.\n\n" + text + "\n"), ("a.csv", f'"{text}"\na,b,c\n1,"{text}",3\n4,5,6\n')):
        for mode in ("omit", "embedded"):
            assert not active(convert(write(tmp_path, name, content), metadata_mode=mode).markdown), (name, mode)


def test_text_without_attacks_stays_as_it_is():
    text = "# T\n\n[a](https://e.org) ![p](pic.png) ![d](data:image/png;base64,AA==)\n\n```html\n<b>x</b>\n```\n\nC:\\temp 1 < 2\n"
    assert escape_active(text) == text
    assert escape_inline(r"C:\temp & R&D <3") == r"C:\temp & R&D <3"


# Web pages --------------------------------------------------------------------------


@pytest.mark.parametrize("text", TEXTS)
def test_web_page_text(tmp_path, text):
    shown, first, rest = html.escape(text), html.escape(text[:1]), html.escape(text[1:])
    page = (f"<title>{shown}</title><p>{shown}</p><p>{first}<span></span>{rest}</p><p>{first}<!-- -->{rest}</p>"
            f"<p>{shown} b <code>{html.escape(IMAGE)}</code></p><h2>{shown}</h2><ul><li>{shown}</ul><p>x<sup>{shown}</sup></p>"
            f"<table><tr><td colspan=2><pre>a\n\n{shown}\n\nb</pre><tr><td>{shown}<td>c</table><math><mi>{shown}</mi></math>"
            f"<img src=a.png alt='{shown}' title='{shown}'><a href='https://e.org/)(' title='{shown}'>{shown}</a>")
    assert not active(convert(write(tmp_path, "a.html", page)).markdown)


def test_split_link_text_stays_text(tmp_path):
    assert not active(convert(write(tmp_path, "a.html", "<p>[a]<span></span>(javascript:alert(1))</p>")).markdown)


@pytest.mark.parametrize("address", ["javascript:alert(1)", "java\nscript:alert(1)", "javascript&colon;alert(1)", "javascript\\:alert(1)",
                                     "https://t.example/\"><img src=x onerror=alert(1)>", "\\\\t.example\\share\\p.png", "/\\t.example/p.png"])
def test_web_page_addresses(tmp_path, address):
    shown = html.escape(address)
    page = (f'<p><a href="{shown}">k</a> <img src="{shown}" alt=q></p><video src="{shown}" poster="{shown}"></video>'
            f'<table><tr><td colspan=2><a href="{shown}">c</a><img src="{shown}"></table>')
    markdown = convert(write(tmp_path, "a.html", page)).markdown
    assert not active(markdown) and "server" not in markdown


def test_pictures_on_the_web_are_links_in_every_format(tmp_path):
    remote = "https://t.example/p.png"
    wanted = f"[Picture: Logo]({remote})"
    page = convert(write(tmp_path, "a.html", f'<p><img src="{remote}" alt="Logo"> <img src="{remote}?id" width=1 height=1>'
                                             f'<a href="https://e.org/"><img src="{remote}" alt="Shop"></a></p>'))
    assert page.markdown == f"{wanted} [Shop](https://e.org/) ([Picture]({remote}))"
    assert any("not loaded" in warning for warning in page.warnings)

    frame = f'<text:p><draw:frame><draw:image xlink:href="{remote}"/><svg:title>Logo</svg:title></draw:frame></text:p>'
    assert wanted in convert(opened(tmp_path, "a.odt", "text", frame)).markdown

    relation = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
    for target, shown in ((remote, wanted), ("file:///C:/Users/rina/Logo.png", "[Picture not included: Logo")):
        document = docx.Document()
        document.add_picture(io.BytesIO(png()))
        document.inline_shapes[0]._inline.docPr.set("descr", "Logo")
        blip = next(document.element.iter(qn("a:blip")))
        del blip.attrib[qn("r:embed")]
        blip.set(qn("r:link"), document.part.relate_to(target, relation, is_external=True))
        document.save(tmp_path / "a.docx")
        assert shown in (word := convert(tmp_path / "a.docx")).markdown and "rina" not in word.markdown + str(word.warnings)

        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        picture = slide.shapes.add_picture(io.BytesIO(png()), 0, 0)
        picture._element._nvXxPr.cNvPr.set("descr", "Logo")
        blip = next(picture._element.iter(qn("a:blip")))
        del blip.attrib[qn("r:embed")]
        blip.set(qn("r:link"), slide.part.relate_to(target, relation, is_external=True))
        deck.save(tmp_path / "a.pptx")
        assert shown.replace("(h", "(<h").replace("g)", "g>)") in (slides := convert(tmp_path / "a.pptx")).markdown and "rina" not in slides.markdown


def test_no_path_of_a_page_reaches_another_computer(tmp_path, monkeypatch):
    asked = []
    resolve = Path.resolve
    monkeypatch.setattr(Path, "resolve", lambda self, *rest: asked.append(str(self)) or resolve(self, *rest))
    monkeypatch.setattr(Path, "is_file", lambda self: asked.append(str(self)) or "server" not in str(self))
    for address in ("\\\\server\\share\\p.png", "/%5cserver/share/p.png", "%5c%5cserver/share/p.png", "//server/share/p.png",
                    "file://server/share/p.png", "../../server/p.png"):
        convert(write(tmp_path, "a.html", f'<img src="{address}" alt=q>'))
    assert not [path for path in asked if "server" in path]


def test_unsafe_and_malformed_addresses():
    assert markdown_link("a", "http://[x") is None and markdown_link("a", "javascript:x") is None
    assert markdown_link("a", "https://e.org/?a&copy;") == "[a](<https://e.org/?a&amp;copy;>)"


# Office and OpenDocument --------------------------------------------------------------


@pytest.mark.parametrize("text", TEXTS)
def test_word_text(tmp_path, text):
    document = docx.Document()
    document.add_paragraph(text)
    document.add_heading(text, 1)
    paragraph = document.add_paragraph(text + " b ")
    paragraph.add_run(IMAGE).font.name = "Consolas"
    paragraph = document.add_paragraph(text[:1])  # the bookmark between the runs disappears
    mark = OxmlElement("w:bookmarkStart")
    mark.set(qn("w:id"), "1")
    mark.set(qn("w:name"), "b")
    paragraph._p.append(mark)
    paragraph.add_run(text[1:])
    paragraph = document.add_paragraph("m ")
    paragraph._p.append(parse_xml(f"<m:oMath {WORD}><m:r><m:t>{html.escape(text)}</m:t></m:r></m:oMath>"))
    numbers = document.part.numbering_part._element
    numbers.insert(0, parse_xml(f'<w:abstractNum {WORD} w:abstractNumId="77"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
                                f'<w:lvlText w:val="{html.escape(text)}"/></w:lvl></w:abstractNum>'))
    numbers.append(parse_xml(f'<w:num {WORD} w:numId="77"><w:abstractNumId w:val="77"/></w:num>'))
    for holder in (document.add_paragraph("one"), document.add_table(1, 2).cell(0, 0).paragraphs[0]):
        holder._p.get_or_add_pPr().append(parse_xml(f'<w:numPr {WORD}><w:ilvl w:val="0"/><w:numId w:val="77"/></w:numPr>'))
    document.sections[0].header.add_paragraph(text)
    document.save(tmp_path / "a.docx")
    assert not active(convert(tmp_path / "a.docx").markdown)


@pytest.mark.parametrize("text", TEXTS)
def test_open_document_text(tmp_path, text):
    shown = html.escape(text)
    body = (f'<text:h text:outline-level="1">{shown}</text:h><text:p>a<text:note><text:note-body><text:p>{shown}</text:p></text:note-body>'
            f"</text:note>{html.escape(text[:1])}<text:span></text:span>{html.escape(text[1:])}<office:annotation><dc:creator>{shown}</dc:creator>"
            f"<text:p>{shown}</text:p></office:annotation></text:p>")
    markdown = convert(opened(tmp_path, "a.odt", "text", body)).markdown
    assert not active(markdown) and 'id="footnote-ref-1"' in markdown and 'href="#footnote-ref-1"' in markdown


def test_sheet_and_part_names(tmp_path):
    book = openpyxl.Workbook()
    book.active.title = IMAGE
    book.active["A1"] = "x"
    book.save(tmp_path / "a.xlsx")
    with zipfile.ZipFile(tmp_path / "a.xlsx", "a") as archive:
        archive.writestr(f"xl/media/{IMAGE}.png", png())
    assert not active(convert(tmp_path / "a.xlsx").markdown)


def test_a_malformed_address_costs_only_the_link(tmp_path):
    body = '<text:p>Isi <text:a xlink:href="http://[x">tautan</text:a></text:p>'
    assert "Isi tautan" in convert(opened(tmp_path, "a.odt", "text", body)).markdown
    book = ('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink"><body><section>'
            '<p>Isi</p><image l:href="http://[x"/></section></body></FictionBook>')
    assert "Isi" in convert(write(tmp_path, "a.fb2", book)).markdown
    page = "MIME-Version: 1.0\nContent-Type: text/html\nContent-Location: http://[x\n\n<p>Isi <a href=b.html>tautan</a></p>"
    assert "Isi" in convert(write(tmp_path, "a.mht", page)).markdown


def test_picture_descriptions_do_not_name_folders(tmp_path):
    document = docx.Document()
    document.add_picture(io.BytesIO(png()))
    document.inline_shapes[0]._inline.docPr.set("descr", r"C:\Users\rina\Pictures\logo.png")
    document.save(tmp_path / "a.docx")
    markdown = convert(tmp_path / "a.docx").markdown
    assert "logo.png" in markdown and "rina" not in markdown


# Size ---------------------------------------------------------------------------------


def sheet(tmp_path, change):
    book = openpyxl.Workbook()
    book.active["A1"], book.active["B2"] = "Judul", 5
    book.save(tmp_path / "source.xlsx")
    with zipfile.ZipFile(tmp_path / "source.xlsx") as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    parts["xl/worksheets/sheet1.xml"] = change(parts["xl/worksheets/sheet1.xml"])
    return package(tmp_path, "a.xlsx", parts)


def test_huge_ranges_in_a_sheet_are_not_written_out(tmp_path):
    merged = sheet(tmp_path, lambda xml: xml.replace(
        b"</sheetData>", b'</sheetData><mergeCells><mergeCell ref="A1:XFD1048576"/></mergeCells>'))
    assert "Judul" in convert(merged).markdown and len(convert(merged).markdown) < 100
    hidden = sheet(tmp_path, lambda xml: xml.replace(b"<sheetData>", b'<cols><col min="3" max="2000000000" hidden="1"/></cols><sheetData>'))
    assert "Judul" in convert(hidden).markdown


def test_too_many_cells_are_refused_before_they_are_read(tmp_path):
    with pytest.raises(UnsupportedSource, match="more than 4 cells"):
        convert(sheet(tmp_path, lambda xml: xml.replace(b"</sheetData>", b"<row>" + b"<c><v>1</v></c>" * 9 + b"</row></sheetData>")), max_cells=1)


def test_one_long_csv_row_does_not_widen_the_others(tmp_path):
    result = convert(write(tmp_path, "a.csv", ",".join("a" * 20000) + "\n" + "b,c\n" * 20000))
    assert len(result.markdown) < 500_000 and "```" in result.markdown


def test_list_letters_stop_where_word_stops(tmp_path):
    document = docx.Document()
    numbers = document.part.numbering_part._element
    numbers.insert(0, parse_xml(f'<w:abstractNum {WORD} w:abstractNumId="77"><w:lvl w:ilvl="0"><w:start w:val="2000000000"/>'
                                '<w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>'))
    numbers.append(parse_xml(f'<w:num {WORD} w:numId="77"><w:abstractNumId w:val="77"/></w:num>'))
    document.add_paragraph("one")._p.get_or_add_pPr().append(
        parse_xml(f'<w:numPr {WORD}><w:ilvl w:val="0"/><w:numId w:val="77"/></w:numPr>'))
    document.save(tmp_path / "a.docx")
    assert len(convert(tmp_path / "a.docx").markdown) < 100


# Time -----------------------------------------------------------------------------------


def seconds(work):
    start = time.process_time()
    work()
    return time.process_time() - start


@pytest.mark.parametrize("unit, length", [
    ("<!-- <p>a</p>", 300_000), ("</", 300_000), ("<a ", 60_000), ("<a b='", 60_000), ("<b>a", 60_000), ("<code>`", 60_000), ("<pre>a", 60_000),
    ("<ruby>a<rt>b", 60_000), ("<table><tr><td>a", 60_000), ("x<sup>2</sup> ", 240_000), ("<dt>a<dd>b", 120_000), ("<ol>" + "<li>a" * 24_000, 0)])
def test_a_page_of_one_repeated_piece_takes_linear_time(tmp_path, unit, length):
    page = write(tmp_path, "a.html", "<p>" + unit * max(1, length // len(unit)) + ";")
    assert seconds(lambda: convert(page)) < 12  # about 3 now, 15 to 400 when each piece searched all the others


@pytest.mark.parametrize("name, content", [
    ("a.txt", "." * 100_000 + "!"), ("a.html", "<p>a" + "&nbsp;" * 50_000 + "b</p>"),
    ("a.html", "<table><tr><td>a<td>b" + "&nbsp;" * 50_000 + "\\" * 50_000 + "c</table>"),
    ("a.xls", "<!---->" * 60 + "Isi\tsel\n1\t2\n")])  # 25 comments took 7 seconds, 26 took 14
def test_long_runs_take_linear_time(tmp_path, name, content):
    page = write(tmp_path, name, content)
    assert seconds(lambda: real_format(page, page.suffix) if name == "a.xls" else convert(page)) < 2


@pytest.mark.parametrize("text", [" " * 40_000, "\n" * 10_000, " \n" * 6_000])
def test_long_runs_in_office_files_take_linear_time(tmp_path, text):
    document, deck = docx.Document(), Presentation()
    document.add_paragraph("a" + text.replace("\n", " ") + "b")
    document.add_table(1, 2).cell(0, 0).text = "a" + text + "b"
    document.save(tmp_path / "a.docx")
    slide = deck.slides.add_slide(deck.slide_layouts[1])
    slide.placeholders[1].text = "a" + text.replace("\n", " ") + "b"
    deck.save(tmp_path / "a.pptx")
    for name in ("a.docx", "a.pptx"):
        assert seconds(lambda: convert(tmp_path / name)) < 5  # 15 to 60 when each space or break searched the rest


def test_line_breaks_in_cells_keep_their_places(tmp_path):
    document = docx.Document()
    for cell, text in zip(document.add_table(1, 3).rows[0].cells, ("a  \n  b", "a \n \n", "\n a\n\nb")):
        cell.text = text
    document.save(tmp_path / "a.docx")
    assert convert(tmp_path / "a.docx").markdown.splitlines()[0] == "| a<br>b | a |<br>a<br><br>b |"


def test_long_slides_take_linear_time(tmp_path):
    deck = Presentation()
    deck.slides.add_slide(deck.slide_layouts[6]).shapes.add_textbox(0, 0, 9, 9)
    deck.save(tmp_path / "source.pptx")
    with zipfile.ZipFile(tmp_path / "source.pptx") as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    line = b'<a:p><a:r><a:rPr><a:latin typeface="Consolas"/></a:rPr><a:t>x</a:t></a:r></a:p>'
    parts["ppt/slides/slide1.xml"] = parts["ppt/slides/slide1.xml"].replace(b"<a:p/>", line * 24_000)
    deck = package(tmp_path, "a.pptx", parts)
    assert seconds(lambda: convert(deck)) < 10  # 2 now, 25 before


def test_deep_pages_keep_their_text_and_what_follows(tmp_path):
    result = convert(write(tmp_path, "a.html", "<b>a " * 3000 + "</b>" * 3000 + "<h2>Judul</h2><ul><li>satu</ul>"))
    assert result.markdown.count("a") >= 3000 and "\n## Judul\n\n- satu" in result.markdown
    assert any("too deeply" in warning for warning in result.warnings)


@pytest.mark.parametrize("text", ["<![]>", "<![ x ]>", "<![foo[ x ]]>"])
def test_odd_declarations_do_not_refuse_the_page(tmp_path, text):
    markdown = convert(write(tmp_path, "a.html", f"<p>Halo {text} dunia</p>")).markdown
    assert "Halo" in markdown and "dunia" in markdown and not active(markdown)


# PDF ------------------------------------------------------------------------------------


@pytest.mark.parametrize("text", TEXTS)
def test_pdf_text(tmp_path, text):
    shown = re.sub(r"([\\()])", r"\\\1", text).replace("\n", " ")
    make_pdf(tmp_path / "a.pdf", [f"BT /F1 12 Tf 72 700 Td ({shown}) Tj ET BT /F1 20 Tf 72 600 Td ({shown}) Tj ET "
                                  f"BT /F1 12 Tf 72 500 Td (1. {shown}) Tj 0 -40 Td (a b c) Tj ET"])
    assert not active(convert(tmp_path / "a.pdf", pdf_mode="text").markdown)


def test_files_attached_to_a_pdf_are_named(tmp_path):
    import pypdfium2
    make_pdf(tmp_path / "a.pdf", ["BT /F1 12 Tf 72 700 Td (Halo dunia) Tj ET"])
    assert not [warning for warning in convert(tmp_path / "a.pdf").warnings if "attached" in warning]
    document = pypdfium2.PdfDocument(tmp_path / "a.pdf")
    for name in ("C:/Users/Rina/faktur.xml", *(f"z{number}.txt" for number in range(10))):
        document.new_attachment(name).set_data(b"x")
    document.save(str(tmp_path / "b.pdf"))
    document.close()
    note, = [warning for warning in convert(tmp_path / "b.pdf").warnings if "attached" in warning]
    assert "faktur.xml" in note and "Rina" not in note and note.endswith(" and 1 more.")


def test_private_marks_in_pdf_text_cannot_hide_a_tag():
    for text in ("<\ufdd2\ufdd1img src=x onerror=alert(1)>", "<\ufdd0img src=x onerror=alert(1)>", "[a]\ufdd4\ufdd3(javascript:alert(1))"):
        assert not active(_finish(_literal(text)))
    assert _finish("x\ufdd12\ufdd2\ufdd13\ufdd2") == "x<sup>23</sup>"


@pytest.mark.parametrize("page", ['<ol start="\u00b2"><li>Isi</ol>', '<table><tr><td colspan="\u00b2">Isi<td>b</table>',
                                  '<table><tr><td rowspan="' + "9" * 5000 + '">Isi<td>b</table>'])
def test_odd_numbers_in_attributes_do_not_fail_the_page(tmp_path, page):
    assert "Isi" in convert(write(tmp_path, "a.html", page)).markdown


# The computer -----------------------------------------------------------------------------


def test_a_character_map_name_in_a_pdf_opens_no_path(monkeypatch):
    from document_converter.converters import pdf_speed  # noqa: F401 -- puts its guard in front of pdfminer
    # /Encoding /#5C#5Cserver#5Cshare#5Cx: only asking for that path signs in to the server with the user's password hash.
    monkeypatch.setattr("os.path.realpath", lambda path: pytest.fail(f"asked for {path}"))
    for name in (r"\\server\share\x", "//server/share/x", r"..\x", "C:x"):
        with pytest.raises(CMapDB.CMapNotFound):
            CMapDB._load_data(name)


def test_external_entities_and_includes_are_not_read(tmp_path):
    secret = write(tmp_path, "secret.txt", "KENARI").as_uri()
    head = f'<!DOCTYPE a [<!ENTITY x SYSTEM "{secret}"><!ENTITY % p SYSTEM "{secret}"> %p;]>'
    include = f'<xi:include xmlns:xi="http://www.w3.org/2001/XInclude" href="{secret}" parse="text"/>'
    odt = opened(tmp_path, "a.odt", "text", f"<text:p>Isi &x;{include}</text:p>")
    with zipfile.ZipFile(odt) as archive:
        content = archive.read("content.xml").decode()
    odt = package(tmp_path, "a.odt", {"content.xml": head + content})
    book = package(tmp_path, "a.epub", {
        "META-INF/container.xml": "<container><rootfiles><rootfile full-path='o.opf'/></rootfiles></container>",
        "o.opf": head + "<package><metadata><title>T &x;</title></metadata><manifest><item id='a' href='a.xhtml'/></manifest>"
                        "<spine><itemref idref='a'/></spine></package>",
        "a.xhtml": head + f"<html><body>Isi &x;{include}</body></html>"})
    for source in (odt, book, write(tmp_path, "a.xhtml", head + f"<html><body>Isi &x;{include}</body></html>")):
        markdown = convert(source).markdown
        assert "Isi" in markdown and "KENARI" not in markdown


# Privacy ----------------------------------------------------------------------------------


def test_pictures_lose_place_and_author_but_not_their_turn(tmp_path):
    from PIL import Image
    exif = Image.Exif()
    exif[0x0112], exif[0x010F], exif[0x8825] = 6, "Kamera Rina", {1: "S", 2: (6.0, 10.0, 30.0)}
    photo, picture = io.BytesIO(), Image.effect_noise((40, 30), 60).convert("RGB")
    picture.save(photo, "JPEG", exif=exif, comment=b"Rina")
    plain = without_metadata(photo.getvalue() + photo.getvalue())
    with Image.open(io.BytesIO(plain)) as kept, Image.open(photo) as original:
        assert dict(kept.getexif()) == {0x0112: 6} and kept.tobytes() == original.tobytes()
    assert b"Rina" not in plain and len(plain) < len(photo.getvalue())
    drawn = png()
    assert without_metadata(drawn[:33] + struct.pack(">I", 4) + b"tEXtRina\0\0\0\0" + drawn[33:] + b"Rina") == drawn
    for cut in range(0, len(plain), 7):
        assert without_metadata(plain[:cut]) == plain[:cut]
    document = docx.Document()
    document.add_picture(photo)
    document.save(tmp_path / "a.docx")
    assert base64.b64encode(plain).decode() in convert(tmp_path / "a.docx").markdown


def test_drawings_run_load_and_tell_nothing_when_their_file_is_opened():
    drawn = without_metadata(b"""<?xml version="1.0"?><?xml-stylesheet href="https://t.example/a.css"?>
<!DOCTYPE svg [<!ENTITY near "kept"><!ENTITY far SYSTEM "file:///C:/Windows/win.ini">]>
<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" onload="alert(1)"
 xmlns:sodipodi="http://sodipodi.sourceforge.net/DTD/sodipodi-0.dtd" sodipodi:docname="C:/Users/Rina/x.svg"><!-- Rina -->
<script>alert(1)</script><metadata>Rina</metadata><style>@import "https://t.example/b.css"; .a{fill:url(https://t.example/c)} .b{fill:url(#ok)}</style>
<image href="https://t.example/x.png"/><image xlink:href="data:image/png;base64,AAAA"/><use href="#ok" fill="url('#ok')"/>
<a href="java&#10;script:alert(1)"><set attributeName="href" to="javascript:alert(1)"/><text>&near;&far;</text></a><a href="https://e.example"/></svg>""").decode()
    assert not re.search("alert|t[.]example|Rina|win[.]ini|<!|fonts", drawn), drawn
    for part in ("<text>kept", "url(#ok)", "url('#ok')", 'href="#ok"', "data:image/png;base64,AAAA", 'href="https://e.example"'):
        assert part in drawn
    assert b"alert" not in without_metadata('<svg xmlns="http://www.w3.org/2000/svg"><script>alert(1)</script><b></svg>'.encode("utf-16"))
    page = b'<html xmlns="http://www.w3.org/1999/xhtml"><script>alert(1)</script><svg xmlns="http://www.w3.org/2000/svg"/></html>'
    assert b"alert" not in without_metadata(page) and without_metadata(b"\xff\xfe\0") == b"\xff\xfe\0"


@pytest.mark.parametrize("inside", ["<!-- x -->t" * 50_000, "<script/>t" * 50_000, "<g style='" + "url(" * 100_000 + "'/>",
                                    "<g style='url(" + " " * 100_000 + "x'/>", "<g>" * 50_000])
def test_drawings_are_cleaned_in_linear_time(inside):
    assert seconds(lambda: without_metadata(f'<svg xmlns="http://www.w3.org/2000/svg">{inside}</svg>'.encode())) < 3


def test_webp_photos_lose_place_and_author(tmp_path):
    from PIL import Image
    exif, photo = Image.Exif(), io.BytesIO()
    exif[0x0112], exif[0x010F] = 6, "Kamera Rina"
    Image.effect_noise((40, 30), 60).convert("RGB").save(photo, "WEBP", exif=exif, xmp=b"<x>Rina</x>")
    plain = without_metadata(photo.getvalue())
    with Image.open(io.BytesIO(plain)) as kept, Image.open(photo) as original:
        assert dict(kept.getexif()) == {0x0112: 6} and kept.tobytes() == original.tobytes()
    assert b"Rina" in photo.getvalue() and b"Rina" not in plain
    for cut in range(12, len(plain), 7):
        without_metadata(plain[:cut])


def test_text_behind_a_picture_that_is_missing_makes_no_link(tmp_path):
    document = docx.Document()
    paragraph = document.add_paragraph()
    paragraph.add_run().add_picture(io.BytesIO(png()))
    paragraph.add_run("(javascript:alert(1))")
    document.save(tmp_path / "a.docx")
    with zipfile.ZipFile(tmp_path / "a.docx") as archive:
        parts = {name.replace(".png", ".pcx"): b"broken" if name.endswith(".png") else archive.read(name).replace(b".png", b".pcx").replace(
            b'Extension="png" ContentType="image/png"', b'Extension="pcx" ContentType="image/x-pcx"') for name in archive.namelist()}
    markdown = convert(package(tmp_path, "b.docx", parts)).markdown
    assert "[Unsupported image" in markdown and active(markdown) == []


def test_attached_text_is_not_escaped_twice(tmp_path):
    mail = ('From: a@b.example\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary="q"\r\n\r\n--q\r\nContent-Type: text/plain\r\n'
            'Content-Disposition: attachment; filename="a.txt"\r\n\r\n<javascript:alert(1)> [a](file:///C:/x)\r\n--q--\r\n')
    markdown = convert(write(tmp_path, "a.eml", mail)).markdown
    assert r"\<javascript:" in markdown and active(markdown) == []


@pytest.mark.parametrize("formula", ["$x ![a](https://t.example/p.png)$", "$x <javascript:alert(1)>$", "$$x <file:///C:/x>$$",
                                     "`$![a](https://t.example/p.png)$`"])
def test_formulas_of_a_notebook_hold_nothing_active(tmp_path, formula):
    assert active(notebook(tmp_path, formula).replace("`", "")) == []
    assert notebook(tmp_path, "`std::vector<std::string> | $x`") == "`std::vector<std::string> | $x`"


def notebook(tmp_path, *cells):
    return convert(write(tmp_path, "a.ipynb", json.dumps({"nbformat": 4, "nbformat_minor": 5, "metadata": {}, "cells": [
        {"cell_type": "markdown", "metadata": {}, "source": cell} for cell in cells]}))).markdown


@pytest.mark.parametrize("cell, expected", [
    ("[![b](https://i.e/p.png)](https://e.org) x", "[b](https://e.org) ([Picture](https://i.e/p.png)) x"),
    ("![](https://i.e/p.png)", "[Picture](https://i.e/p.png)"),
    ("[ ![b](//i.e/p.png)", "[ b ([Picture](//i.e/p.png))"),
    ("[![b][i]][l] ![i]\n\n[i]: https://i.e/p.png\n[l]: https://e.org",
     "[b][l] ([Picture][i]) [i]\n\n[i]: https://i.e/p.png\n[l]: https://e.org"),
    ("![b](img/p.png) [![b](img/p.png)](https://e.org)", "![b](img/p.png) [![b](img/p.png)](https://e.org)"),
    ("![b](\\\\\\\\host\\share\\p.png)", "![b\\](\\\\\\\\host\\share\\p.png)"),
])
def test_pictures_of_a_notebook_are_not_loaded(tmp_path, cell, expected):
    assert notebook(tmp_path, cell) == expected


def test_a_notebook_cell_cannot_name_the_picture_of_another(tmp_path):
    assert notebook(tmp_path, "![b][i]", "[i]: https://i.e/p.png").startswith("!\\[b][i]")


@pytest.mark.parametrize("sign", ["\x01", "\x7f", "\0", "\x0c"])
def test_removed_control_characters_join_nothing(tmp_path, sign):
    texts = [text.replace("@", sign) for text in (
        "<@img src=x onerror=alert(1)>", "\\@" + IMAGE, "[a]@(javascript:alert(1))", "[a](javascript&co@lon;alert(1))",
        "[a](java@script:alert(1))", "!@[a](https://t.example/p.png)", "``@`\n" + IMAGE)]
    page = "".join(f"<p>{html.escape(text)}</p>" for text in texts) + (
        f"<table><tr><td rowspan=2><a href='java{sign}script:alert(1)'>k</a><td>v<tr><td>w</table><img src='java{sign}script:alert(1)' alt=k>")
    assert active(convert(write(tmp_path, "a.html", page)).markdown) == []
    for text in texts:
        assert active(convert(write(tmp_path, "a.txt", text)).markdown) == []


# Damage -----------------------------------------------------------------------------------


def damaged(tmp_path, name, part, change, checksum=True):
    """A small Word or Excel file with one part changed; without ``checksum`` its checksum stays the old one."""
    source = tmp_path / "sound"
    if name.endswith(".docx"):
        document = docx.Document()
        document.add_paragraph("First words")
        document.add_paragraph("Last words")
    else:
        document = openpyxl.Workbook()
        document.active.append(["First words", 12])
    document.save(source)
    with zipfile.ZipFile(source) as archive:
        parts = {entry: archive.read(entry) for entry in archive.namelist()}
    sound = parts[part]
    if checksum:
        return package(tmp_path, name, {**parts, part: change(sound)})
    with zipfile.ZipFile(tmp_path / name, "w") as archive:  # not compressed: the text can be changed in place
        for entry, data in parts.items():
            archive.writestr(entry, data)
    return write(tmp_path, name, (tmp_path / name).read_bytes().replace(sound, change(sound)))


@pytest.mark.parametrize("name, part, change, checksum, kept", [
    ("cut.docx", "word/document.xml", lambda data: data[:data.index(b"Last words") + 4], True, "First words"),
    ("crc.docx", "word/document.xml", lambda data: data.replace(b"Last", b"Lost"), False, "First words"),
    ("rels.docx", "_rels/.rels", lambda data: data[:-10], True, "First words"),
    ("cut.xlsx", "xl/worksheets/sheet1.xml", lambda data: data[:data.index(b"</sheetData>")], True, "12"),
])
def test_a_damaged_part_does_not_cost_the_document(tmp_path, name, part, change, checksum, kept):
    result = convert(damaged(tmp_path, name, part, change, checksum))
    assert kept in result.markdown and any("damaged" in warning for warning in result.warnings)


def test_a_document_without_readable_parts_is_called_damaged(tmp_path):
    with pytest.raises(UnsupportedSource) as told:
        convert(damaged(tmp_path, "lost.docx", "word/document.xml", lambda data: b"\0" * len(data)))
    assert str(told.value) == DAMAGED


@pytest.mark.parametrize("suffix", ["png", "tif", "jpg"])
def test_a_picture_file_with_postscript_starts_no_other_program(tmp_path, monkeypatch, suffix):
    # Pillow gives PostScript to Ghostscript, which Windows looks for in the current folder first.
    asked = []
    monkeypatch.setattr("shutil.which", lambda name, *more, **options: asked.append(name))
    monkeypatch.setattr("PIL.EpsImagePlugin.gs_binary", None)
    monkeypatch.setattr("PIL.EpsImagePlugin.gs_windows_binary", None)
    page = write(tmp_path, "scan." + suffix, "%!PS-Adobe-3.0 EPSF-3.0\n%%BoundingBox: 0 0 100 100\n%%EndComments\nshowpage\n%%EOF\n")
    with pytest.raises(UnsupportedSource, match="damaged"):
        convert(page)
    assert not asked


def test_a_long_picture_name_does_not_cost_the_document(tmp_path):
    document = docx.Document()
    document.add_paragraph("kept")
    document.save(tmp_path / "plain.docx")
    with zipfile.ZipFile(tmp_path / "plain.docx", "a") as archive:
        archive.writestr("word/media/" + "a" * 300 + ".png", png())
    result = convert(tmp_path / "plain.docx").markdown
    assert "kept" in result and "data:image/png" in result


def test_the_longest_file_name_has_a_folder_for_its_pictures(tmp_path):
    output = tmp_path / ("x" * 251 + ".md")
    assert export_with_folder("![a](data:image/png;base64," + base64.b64encode(png()).decode() + ")", output) == 1
    assert Path("\\\\?\\" + str(output)).read_text() == "![a](" + "x" * 249 + "_files/image1.png)"


@pytest.mark.parametrize("payload", ["A", "A=A=", "AAAAA", "AA="])
def test_text_that_looks_like_a_picture_can_be_saved(tmp_path, payload):
    text = f"![x](data:image/png;base64,{payload})\n![y](data:image/png;base64,{base64.b64encode(png()).decode()})\n"
    assert export_with_folder(text, tmp_path / "a.md") == 1
    assert (tmp_path / "a.md").read_text() == text.split("\n")[0] + "\n![y](a_files/image1.png)\n"
    AssetPackageExporter().export(text, tmp_path / "a.zip")


@pytest.mark.parametrize("suffix", ["png", "webp", "jpg"])
@pytest.mark.parametrize("exif", [b"Exif\0\0garbage", b"Exif\0\0II*\0", b"Exif\0\0II*\0\xff\xff\xff\x7f"])
def test_damaged_notes_do_not_cost_the_photo(tmp_path, suffix, exif):
    Image.new("RGB", (60, 40), "red").save(tmp_path / f"photo.{suffix}", exif=exif)
    result = convert(tmp_path / f"photo.{suffix}")
    assert "data:image/" in result.markdown and not any("damaged" in warning for warning in result.warnings)


def test_a_tiff_with_very_many_pages_is_refused_at_once(tmp_path):
    entries = struct.pack("<H", 9) + b"".join(struct.pack("<HHII", tag, 4, 1, value) for tag, value in (
        (256, 1), (257, 1), (258, 8), (259, 1), (262, 1), (273, 8), (277, 1), (278, 1), (279, 1)))
    size = len(entries) + 4
    pages = b"".join(entries + struct.pack("<I", 10 + size * number) for number in range(1, 30_000))
    path = write(tmp_path, "pages.tif", b"II*\0" + struct.pack("<I", 10) + b"\0\0" + pages + entries + bytes(4))
    begin = time.perf_counter()
    with pytest.raises(UnsupportedSource, match="more than 500 pages"):
        convert(path)
    assert time.perf_counter() - begin < 2


def test_a_tiff_that_breaks_off_keeps_its_first_pages(tmp_path):
    pages, file = [Image.effect_noise((40, 40), 60) for _ in range(3)], io.BytesIO()
    pages[0].save(file, "TIFF", save_all=True, append_images=pages[1:])
    data = bytearray(file.getvalue())
    result = convert(write(tmp_path, "whole.tif", bytes(data)))
    assert result.markdown.count("data:image/png") == 3 and not any("damaged" in warning for warning in result.warnings)
    first, = struct.unpack_from("<I", data, 4)
    count, = struct.unpack_from("<H", data, first)
    struct.pack_into("<I", data, first + 2 + 12 * count, 0x7FFFFFFF)  # where the second page is
    result = convert(write(tmp_path, "cut.tif", bytes(data)))
    assert result.markdown.count("data:image/png") == 1 and "Page 2 and the pages after it are damaged" in result.warnings[0]


# Formulas and marks of our own ----------------------------------------------------------------


@pytest.mark.parametrize("formula", [
    r"\href{javascript:alert(1)}{x}", "\\url \n{file://server/x}", r"\style{background:url(https://t.example/p.png)}{x}", r"\class{menu}{x}",
    r"\cssId{menu}{x}", r"\htmlStyle{color:red}{x}", r"\require{[tex]/../x}", r"\mmlToken{mi}[href='file://server/x']{x}",
    r"\bbox[background:url(https://t.example/p.png)]{x}", r"\includegraphics[height=1em]{https://t.example/p.png}",
    r"\def\a{\href}\a{javascript:alert(1)}{x}", r"\let\a\href\a{javascript:alert(1)}{x}", "\\href%\n{javascript:alert(1)}{x}",
    r"\\href{javascript:alert(1)}{x}"])
def test_formulas_follow_and_load_nothing(tmp_path, formula):
    """A viewer with all of MathJax or KaTeX knows these commands, whatever format the formula came from."""
    document = docx.Document()
    document.add_paragraph(f"a ${formula}$ b")
    document.add_paragraph("m ")._p.append(parse_xml(f"<m:oMath {WORD}><m:r><m:t>{html.escape(formula)}</m:t></m:r></m:oMath>"))
    document.add_table(1, 1).cell(0, 0).text = f"${formula}$"
    document.save(tmp_path / "a.docx")
    notebook = {"nbformat": 4, "nbformat_minor": 5, "metadata": {}, "cells": [
        {"cell_type": "markdown", "metadata": {}, "source": "\\begin{align}" + formula + "\\end{align}"}]}
    for path in (tmp_path / "a.docx", write(tmp_path, "a.txt", f"a $${formula}$$ b"), write(tmp_path, "a.ipynb", json.dumps(notebook)),
                 write(tmp_path, "a.html", f"<p>a \\({html.escape(formula)}\\) b</p>")):
        markdown = convert(path).markdown
        assert "x" in markdown and not re.search(
            r"\\(?:href|url|style|class|cssId|html[A-Z]|mmlToken|bbox|includegraphics|require\{\[)", markdown), (path.suffix, markdown)


@pytest.mark.parametrize("text", [
    r"$\frac{a}{b}$, $\href{https://example.com/}{x}$, $\require{cancel}\cancel{x}$, $\bbox[5px, border: 2px solid red]{x}$, $\color{red}{x}$",
    r"$\hrefs{a}$ costs $5 in C:\style\main.css and C:\class\a", r"\style{a} and \url{example.com} without a formula"])
def test_ordinary_formulas_and_paths_stay_as_they_are(text):
    assert still_formulas(text) == text


@pytest.mark.parametrize("mark", ["EMBEDDEDPART", "HYBRIDIMAGE", "HYBRIDPAGE", "PRESERVED", "OFFICEBLOCK", "OFFICEREFERENCE", "HDMLIST"])
def test_a_document_that_holds_a_mark_of_ours_is_not_refused(tmp_path, mark):
    text = f"before {mark}{'0123456789ABCDEF' * 2} after"
    document = docx.Document()
    document.add_paragraph(text)
    document.save(tmp_path / "a.docx")
    for path in (tmp_path / "a.docx", write(tmp_path, "a.html", f"<p>{text}</p>"), write(tmp_path, "a.txt", text)):
        assert " ".join(convert(path).markdown.split()) == text


# Found by the hunt after 0.1.0-beta.8 -------------------------------------------------


def cells(*sources, output=None):
    found = [{"cell_type": "markdown", "metadata": {}, "source": source} for source in sources]
    if output:
        found.append({"cell_type": "code", "metadata": {}, "execution_count": 1, "source": "x", "outputs": [
            {"output_type": "display_data", "metadata": {}, "data": {"text/html": output}}]})
    return json.dumps({"nbformat": 4, "nbformat_minor": 5, "metadata": {}, "cells": found})


def test_code_and_addresses_without_attacks_stay_readable():
    code = "`https://a.example/x` and `a` [https://a.example](<https://a.example>)`b`"
    assert escape_behind_addresses(code) == code
    assert escape_behind_addresses("https://a.example/\\<id>/x") == "https://a.example/&lt;id>/x"


@pytest.mark.parametrize("page", ["<samp><pre>one\n# IMG</pre></samp>", "<kbd>a<br>\n\n* IMG</kbd>", "<code>a<caption>b</caption>IMG</code>",
                                  "<h2><code>a\n\n# IMG</code></h2>"])
def test_code_with_line_breaks_stays_code(tmp_path, page):
    markdown = convert(write(tmp_path, "a.html", "<p>x</p>" + page.replace("IMG", html.escape(IMAGE)))).markdown
    assert not active(markdown) and "onerror" in markdown


@pytest.mark.parametrize("sources", [
    ["[docs]: https://t.example/\n<br>\nuse \\" + IMAGE], ["`" + IMAGE + "\n`| a | b |\n|---|---|"], ["![`" + IMAGE + "`  `"],
    ["https://a.example/`" + IMAGE + "`"]])
def test_notebook_text_is_safe_where_viewers_disagree(tmp_path, sources):
    markdown = convert(write(tmp_path, "a.ipynb", cells(*sources))).markdown
    assert not re.search(r"(?<!\\)<img", markdown), markdown
    assert "/\n<br>" not in markdown


@pytest.mark.parametrize("notebook", [
    cells("[r]: https://t.example/p.png", "<div>![photo][r]</div>"), cells("[r]: https://t.example/p.png", output="<b>![r]</b>"),
    cells("text\n[r]: a.png\n\n- [r]: https://t.example/p.png\n\n![r]"), cells("[r]:\nhttps://t.example/p.png\n\n![r]"),
    cells("[r]: <https://t.example/p.png>\n\n![r]")])
def test_notebook_pictures_by_name_do_not_load(tmp_path, notebook):
    markdown = convert(write(tmp_path, "a.ipynb", notebook)).markdown
    assert not re.search(r"(?<!\\)!\[", markdown), markdown


@pytest.mark.parametrize("style", ["background:url(https://t.example/a)", "background:u\\72l(https://t.example/a)",
                                   "background:image-set('https://t.example/a' 1x)"])
def test_pictures_inside_a_page_are_cleaned(tmp_path, style):
    drawing = f'<svg xmlns="http://www.w3.org/2000/svg" style="{style}"><script>alert(1)</script><style>a{{{style}}}</style><path d="M0 0"/></svg>'
    address = "data:image/svg+xml;base64," + base64.b64encode(drawing.encode()).decode()
    for name, content in (("a.html", f'<p>x</p><img src="{address}">'), ("a.ipynb", cells(f"![a]({address})", f'<img src="{address}">'))):
        kept = re.findall(r"data:image/svg\+xml;base64,([\w+/=]+)", convert(write(tmp_path, name, content)).markdown)
        assert kept
        for data in map(base64.b64decode, kept):
            assert b"path" in data and b"script" not in data and b"t.example" not in data


def test_a_drawing_that_names_a_picture_on_the_web_is_plain_code(tmp_path):
    for body, language in (('A@{ img: "https://t.example/a.png" }', "```\n"), ("A --> B", "```mermaid\n")):
        text = f"# a\n\n```mermaid\nflowchart LR\n{body}\n```\n"
        assert language in convert(write(tmp_path, "a.txt", text)).markdown
