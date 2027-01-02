"""Rich Text Format (.rtf): every fixture is RTF written here."""
from io import BytesIO
from pathlib import Path
import re
import struct
import time

import pytest

from document_converter.converters.rtf_reader import extract_wrapped_html
from document_converter.core.models import UnsupportedSource
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter

HEAD = (r"{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0\fswiss\fcharset0 Arial;}{\f1\fnil\fcharset204 Arial CYR;}"
        r"{\f2\fnil\fcharset128 MS Mincho;}{\f3\fnil\fcharset2 Symbol;}}"
        r"{\stylesheet{\ql Normal;}{\s1\b heading 1;}{\s2 toc 1;}{\*\cs3 Default Paragraph Font;}}"
        r"{\info{\title Not in the text}}")


def convert(folder, body, head=HEAD, **options):
    path = Path(folder) / "sample.rtf"
    path.write_bytes(body if isinstance(body, bytes) else (head + body + "}").encode("latin-1"))
    return ConverterRouter(options=ConversionOptions(metadata_mode="omit", **options)).convert(path)


def test_characters_of_every_code_page(tmp_path):
    result = convert(tmp_path, r"caf\'e9 \f1\'cf\'f0\'e8 \f2\'82\'b1\'82\'f1 \f3\'62 \f0\uc1\u8364? \uc2\u-10187\'3f\'3f\u-9216\'3f\'3f "
                               r"{\upr{old}{\*\ud{new}}}\~a\_b\-c \emdash  \ldblquote q\rdblquote\par\{x\}\par\f2\'83\\\'83\{\par")
    assert result.markdown.strip() == "café При こん β € 𝐀 new\xa0a\u2011bc — “q”\n\n{x}\n\nソボ"  # a second byte may be a brace


def test_structure_follows_groups_and_styles(tmp_path):
    result = convert(tmp_path, r"\pard\s1\b Chapter\par\pard\plain a {\b bold {\i both}} c\super 2\nosupersub  {\v secret}{\deleted gone}"
                               r"{\*\unknown {\b lost}}{\*\cs3 kept}\par\pard\outlinelevel1 Part\par")
    assert result.markdown.strip() == "# Chapter\n\na **bold *both*** c<sup>2</sup> kept\n\n## Part"
    assert len([warning for warning in result.warnings if "Hidden" in warning or "deletions" in warning]) == 2


def test_lists_keep_the_labels_word_shows(tmp_path):
    tables = (r"{\*\listtable{\list{\listlevel\levelnfc0\levelstartat3{\leveltext\'02\'00.;}{\levelnumbers\'01;}}"
              r"{\listlevel\levelnfc4\levelstartat1{\leveltext\'02\'01);}{\levelnumbers\'01;}}\listid7}"
              r"{\list{\listlevel\levelnfc23{\leveltext\'01\u8226 ?;}{\levelnumbers;}}\listid8}}"
              r"{\*\listoverridetable{\listoverride\listid7\listoverridecount0\ls1}{\listoverride\listid8\listoverridecount0\ls2}}")
    numbered = convert(tmp_path, tables + r"\pard\ls1 a\par\pard\ls1\ilvl1 b\par\pard\ls1 c\par\pard x\par\pard\ls2 d\par").markdown
    assert numbered.strip() == "3. a\n   - a) b\n4. c\n\nx\n\n- d"
    old = convert(tmp_path, r"{\pntext 1.\tab}\pard{\*\pn\pnlvlbody\pndec\pnstart1{\pntxta .}}a\par b\par"
                            r"\pard{\pntext\f3\'b7\tab}{\*\pn\pnlvlblt\pnf3{\pntxtb\'b7}}c\par").markdown
    assert old.strip() == "1. a\n2. b\n\n- c"
    counted = convert(tmp_path, r"{\*\pn\pnlvlbody\pnlcltr{\pntxtb (}{\pntxta )}}\pard{\*\pn\pnlvlbody\pnlcltr{\pntxtb (}{\pntxta )}}a\par b\par")
    assert counted.markdown.strip() == "(a) a\n\n(b) b"


def test_tables_with_merged_and_nested_cells(tmp_path):
    simple = convert(tmp_path, r"\trowd\cellx1000\cellx2000\pard\intbl a\cell b\cell\row c\cell d\par e\cell\row\pard after\par").markdown
    assert simple.strip() == "| a | b |\n| --- | --- |\n| c | d<br>e |\n\nafter"
    merged = convert(tmp_path, r"\trowd\clmgf\cellx1000\clmrg\cellx2000\cellx3000\pard\intbl wide\cell\cell x\cell\row"
                               r"\trowd\cellx1000\cellx2000\cellx3000\pard\intbl 1\cell 2\cell 3\cell\row").markdown
    assert '<td colspan="2">wide</td><td>x</td>' in merged
    nested = convert(tmp_path, r"\pard\intbl out\par\pard\intbl\itap2 in\nestcell{\nonesttables\par}"
                               r"{\*\nesttableprops\trowd\cellx500\nestrow}\pard\intbl\itap1\cell z\cell\trowd\cellx1000\cellx2000\row").markdown
    assert re.search(r"out.*<table><tr><td>in</td></tr>\s*</table>.*<td>z</td>", nested, re.S)


def test_notes_comments_headers_and_boxes(tmp_path):
    result = convert(tmp_path, r"{\header\pard Page top\par}one{\super\chftn}{\footnote\pard\chftn  a note {\mmath{\*\moMath{\mr x}}}}"
                               r" {\*\atrfstart 5}two{\*\atrfend 5}{\*\atnid A}{\*\atnauthor Ann}{\*\annotation{\*\atnref 5}\pard why}"
                               r"{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt\pard boxed\par}}{\shprslt boxed}} three\par")
    text = result.markdown
    assert text.startswith('one<sup><a href="#footnote-1" id="footnote-ref-1">[1]</a></sup> two three\n\nboxed\n')
    assert "a note $x$" in text and text.count("boxed") == 1
    assert "- Page top" in text and '- On "two" (Ann): why' in text


def test_fields(tmp_path):
    result = convert(tmp_path, r"{\field{\*\fldinst HYPERLINK \\l \"mark\"}{\fldrslt jump}} {\field{\*\fldinst HYPERLINK \"javascript:x\"}{\fldrslt js}}"
                               r" {\field{\*\fldinst{ FORMCHECKBOX }{\*\formfield{\fftype1\ffres1}}}{\fldrslt}}"
                               r" {\field{\*\fldinst{ FORMDROPDOWN }{\*\formfield{\fftype2\ffres25\ffdefres1{\*\ffl Yes}{\*\ffl No}}}}{\fldrslt}}"
                               r" {\field{\*\fldinst PAGEREF x}{\fldrslt 4}} {\field{\*\fldinst SYMBOL 252 \\f \"Wingdings\"}{\fldrslt}}\par"
                               r"\pard\s1{\*\bkmkstart mark}The end{\*\bkmkend mark}\par".replace('\\"', '"'))
    assert result.markdown.strip() == "[jump](#the-end) js \u2611 No 4 \u2713\n\n# The end"


def test_a_picture_stored_twice_is_shown_once(tmp_path):
    from PIL import Image
    data = BytesIO()
    Image.new("RGB", (3, 2), "red").save(data, "PNG")
    picture = rb"{\*\shppict{\pict{\*\picprop{\sp{\sn wzDescription}{\sv A red box}}}\pngblip " + data.getvalue().hex().encode() + b"}}"
    binary = rb"{\pict\pngblip\bin%d " % len(data.getvalue()) + data.getvalue() + b"}"
    text = convert(tmp_path, HEAD.encode() + picture + rb"{\nonshppict{\pict\wmetafile8 0102}}\par " + binary + rb"\par}").markdown
    assert text.count("![") == 2 and "![A red box]" in text and "not included" not in text


def test_an_embedded_file_is_converted(tmp_path):
    def string(text):
        return struct.pack("<I", len(text)) + text
    packed = b"\2\0a.csv\0C:\\a.csv\0\0\0\3\0" + string(b"a.csv\0") + string(b"x,y\n1,2\n")
    data = struct.pack("<II", 0x501, 2) + string(b"Package\0") + string(b"") + string(b"") + string(packed)
    text = convert(tmp_path, r"{\object\objemb{\*\objclass Package}{\*\objdata " + data.hex() + r"}{\result{\pict\wmetafile8 01}}}\par").markdown
    assert "[Embedded file: a.csv]" in text and "| x | y |" in text and "Picture" not in text


def test_the_web_page_in_an_outlook_mail(tmp_path):
    body = (r"{\rtf1\ansi\fromhtml1 {\fonttbl{\f0 Arial;}}{\*\htmltag64 <p>}\htmlrtf \par\htmlrtf0 caf\'e9 {\*\htmltag84 <a href=\"http://a.b\">}"
            r"\htmlrtf {\field{\*\fldinst{HYPERLINK x}}{\fldrslt\htmlrtf0 link\htmlrtf }\htmlrtf0}{\*\htmltag92 </a>}{\*\mhtmltag64 no}"
            r"{\*\htmltag72 </p><script>alert(1)</script>}}").replace('\\"', '"').encode()
    assert extract_wrapped_html(body).startswith('<p>café <a href="http://a.b">link</a></p>')
    assert convert(tmp_path, body).markdown.strip() == "café [link](http://a.b)"
    assert extract_wrapped_html(HEAD.encode() + b"text}") is None


def test_text_never_becomes_active(tmp_path):
    text = convert(tmp_path, r"<script>a</script> [x](javascript:a)\par{\mmath{\*\moMath{\mr [x](javascript:a) <script>}}}\par"
                             r"{\mmath{\*\moMath{\msPre{\msub{\mr\line\line <script>}}{\msup{\mr x}}}}}\par{\object{\*\objclass <script>}{\*\objdata 00}}\par").markdown
    assert "`<script>x`" in text  # an equation without a formula: code on one line
    assert not re.search(r"(?<![\\`])<script|(?<!\\)\]\(", text)


def test_damaged_files_keep_what_was_read(tmp_path):
    cut = convert(tmp_path, HEAD.encode() + rb"first\par sec")
    assert cut.markdown.strip() == "first\n\nsec" and any("ends too early" in warning for warning in cut.warnings)
    odd = r"}{\*\pn\pnlvlbody\pntxtb}\pard c\par{\mmath{\*\moMath\plain{\mr x}{\mf{\mnum}}}}{\nonshppict}{\result}\nestrow\row\fldrslt\ud\par"
    assert "c" in convert(tmp_path, odd).markdown
    for body in (b"plain words", b"{\\rtf1{\\stylesheet" + b"{" * 1000):
        with pytest.raises(UnsupportedSource, match="damaged"):
            convert(tmp_path, body)
    assert convert(tmp_path, r"a\par}b\par").markdown.strip() == "a\n\nb"  # a brace too many


def test_hostile_files_end_soon(tmp_path):
    start = time.perf_counter()
    for body in ("{" * 300_000 + "x", r"{\footnote a" * 20_000, r"{\shp{\*\shpinst{\shptxt b" * 10_000, r"{\mmath{\*\moMath" + r"{\mf" * 20_000,
                 r"{\field{\*\fldinst HYPERLINK http://a}{\fldrslt c" * 5_000, r"d\par\bin99999999999 e", r"\cellx-9999999999\itap99999999\intbl e\cell",
                 "}" + ("{}" * 45_000 + r"\par ") * 40):
        assert "EMBEDDEDPART" not in convert(tmp_path, body).markdown
    with pytest.raises(UnsupportedSource, match="table cells"):
        convert(tmp_path, r"\pard\intbl\itap20 a\nestcell\nestrow\cell\row" * 2000, max_cells=5000)
    assert time.perf_counter() - start < 30
