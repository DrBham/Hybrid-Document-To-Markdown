"""Every place of a slide deck, a PDF or a picture that can hold content: each has a marker word of its own."""
from io import BytesIO
import re
import struct
import time

import pytest
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml import parse_xml

import test_legacy_powerpoint as ppt
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter
from test_pptx_source import convert, new_slide

NAMES = " ".join(f'xmlns:{prefix}="{address}"' for prefix, address in {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main", "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships", "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006", "a14": "http://schemas.microsoft.com/office/drawing/2010/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart", "dgm": "http://schemas.openxmlformats.org/drawingml/2006/diagram",
    "cx": "http://schemas.microsoft.com/office/drawing/2014/chartex", "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "p188": "http://schemas.microsoft.com/office/powerpoint/2018/8/main"}.items())
KINDS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
PLACE = '<a:off x="1000000" y="1000000"/><a:ext cx="2000000" cy="1000000"/>'
URL = "https://example.com/KATA"
EQUATION = "<a14:m><m:oMath><m:r><m:t>KATA</m:t></m:r></m:oMath></a14:m>"


def run(text, look=""):
    return f"<a:p><a:r>{look}<a:t>{text}</a:t></a:r></a:p>"


def shape(content="", placeholder="", fill="", name='name="s"', click=""):
    return (f'<p:sp {NAMES}><p:nvSpPr><p:cNvPr id="50" {name}>{click}</p:cNvPr><p:cNvSpPr/><p:nvPr>{placeholder}</p:nvPr></p:nvSpPr>'
            f"<p:spPr><a:xfrm>{PLACE}</a:xfrm>{fill}</p:spPr><p:txBody><a:bodyPr/>{content or '<a:p/>'}</p:txBody></p:sp>")


def group(content, name='name="g"', click=""):
    return (f'<p:grpSp {NAMES}><p:nvGrpSpPr><p:cNvPr id="70" {name}>{click}</p:cNvPr><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            f"<p:grpSpPr/>{content}</p:grpSp>")


def frame(content, kind="table", name='name="f"'):
    return (f'<p:graphicFrame {NAMES}><p:nvGraphicFramePr><p:cNvPr id="60" {name}/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
            f'<p:xfrm>{PLACE}</p:xfrm><a:graphic><a:graphicData uri="{kind}">{content}</a:graphicData></a:graphic></p:graphicFrame>')


def table(*cells):
    return frame("<a:tbl><a:tblPr/><a:tblGrid>" + '<a:gridCol w="100"/>' * len(cells) + '</a:tblGrid><a:tr h="100">'
                 + "".join(f"<a:tc><a:txBody><a:bodyPr/>{cell}</a:txBody><a:tcPr/></a:tc>" for cell in cells) + "</a:tr></a:tbl>")


def wrapped(choice, fallback=None, needs="a14"):
    return (f'<mc:AlternateContent {NAMES}><mc:Choice Requires="{needs}">{choice}</mc:Choice>'
            + ("" if fallback is None else f"<mc:Fallback>{fallback}</mc:Fallback>") + "</mc:AlternateContent>")


def attach(owner, name, content, kind):
    """The number of the relation to a new part of the package, and the part."""
    part = Part(PackURI(name), "application/xml", owner.package, content.encode())
    return owner.relate_to(part, kind if "://" in kind else KINDS + kind), part


def picture(slide):
    data = BytesIO()
    Image.new("RGB", (9, 9), "red").save(data, "PNG")
    data.seek(0)
    return slide.part.get_or_add_image_part(data)[1]


def photo(slide, media="", name='name="photo"'):
    return (f'<p:pic {NAMES}><p:nvPicPr><p:cNvPr id="4" {name}/><p:cNvPicPr/><p:nvPr>{media}</p:nvPr></p:nvPicPr>'
            f'<p:blipFill><a:blip r:embed="{picture(slide)}"/></p:blipFill><p:spPr><a:xfrm>{PLACE}</a:xfrm></p:spPr></p:pic>')


def web(part, kind="hyperlink", address=URL):
    return part.relate_to(address, KINDS + kind, is_external=True)


def chart(slide, series="", after="", name='name="f"'):
    """A bar chart of two values, and its part."""
    def values(tag, kind, *points):
        cached = "".join(f'<c:pt idx="{index}"><c:v>{value}</c:v></c:pt>' for index, value in enumerate(points))
        return f"<c:{tag}><c:{kind}Ref><c:{kind}Cache>{cached}</c:{kind}Cache></c:{kind}Ref></c:{tag}>"
    relation, part = attach(slide.part, "/ppt/charts/chart9.xml", (
        f"<c:chartSpace {NAMES}><c:chart><c:plotArea><c:barChart><c:ser>{values('tx', 'str', 'Sales')}{series}{values('cat', 'str', 'Jan', 'Feb')}"
        f"{values('val', 'num', 7, 8)}</c:ser></c:barChart></c:plotArea></c:chart>{after}</c:chartSpace>"), "chart")
    return frame(f'<c:chart r:id="{relation}"/>', "chart", name), part


def diagram(slide, content, points="", links=""):
    relation, part = attach(slide.part, "/ppt/diagrams/data1.xml", (
        f'<dgm:dataModel {NAMES}><dgm:ptLst><dgm:pt modelId="0" type="doc"/><dgm:pt modelId="1"><dgm:t>{content}</dgm:t></dgm:pt>{points}'
        f'</dgm:ptLst><dgm:cxnLst><dgm:cxn srcId="0" destId="1" srcOrd="0" sibTransId="3"/>{links}</dgm:cxnLst></dgm:dataModel>'), "diagramData")
    return frame(f'<dgm:relIds r:dm="{relation}"/>', "diagram"), part


def newer_chart(slide):
    relation, _part = attach(slide.part, "/ppt/charts/chartEx1.xml", (
        f'<cx:chartSpace {NAMES}><cx:chartData><cx:data id="0"><cx:strDim type="cat"><cx:lvl><cx:pt idx="0">KATA</cx:pt></cx:lvl></cx:strDim>'
        '<cx:numDim type="val"><cx:lvl><cx:pt idx="0">5</cx:pt></cx:lvl></cx:numDim></cx:data></cx:chartData><cx:chart>'
        "<cx:title><cx:tx><cx:txData><cx:v>Steps</cx:v></cx:txData></cx:tx></cx:title><cx:plotArea><cx:series><cx:tx><cx:txData><cx:v>Cash</cx:v>"
        "</cx:txData></cx:tx></cx:series></cx:plotArea></cx:chart></cx:chartSpace>"), "http://schemas.microsoft.com/office/2014/relationships/chartEx")
    return wrapped(frame(f'<cx:chart r:id="{relation}"/>', "chartex"), photo(slide), "cx1")


def chart_with_text_box(slide):
    drawn, part = chart(slide, after='<c:userShapes r:id="rId1"/>')
    attach(part, "/ppt/drawings/drawing1.xml", f'<cdr:userShapes xmlns:cdr="chart-drawing" {NAMES}><cdr:sp><cdr:txBody>{run("KATA")}'
           "</cdr:txBody></cdr:sp></cdr:userShapes>", "chartUserShapes")
    return drawn


def diagram_with_link(slide):
    drawn, part = diagram(slide, run("One", '<a:rPr><a:hlinkClick r:id="rId1"/></a:rPr>'))
    web(part)
    return drawn


def link(slide, tag="hlinkClick"):
    return f'<a:{tag} r:id="{web(slide.part)}"/>'


TYPED = f'<c:dLbls><c:dLbl><c:idx val="1"/><c:tx><c:rich>{run("KATA")}</c:rich></c:tx></c:dLbl></c:dLbls>'
FROM_CELLS = ('<c:dLbls><c:dLbl><c:idx val="1"/><c:tx><c:rich><a:p><a:fld type="CELLRANGE"><a:t>[CELLRANGE]</a:t></a:fld></a:p></c:rich></c:tx></c:dLbl>'
              '</c:dLbls><c:extLst><c:ext xmlns:c15="labels"><c15:dlblRangeCache><c:pt idx="1"><c:v>KATA</c:v></c:pt></c15:dlblRangeCache></c:ext></c:extLst>')
NUMBERS = '<a:p><a:pPr><a:buAutoNum type="arabicPeriod" startAt="4"/></a:pPr><a:r><a:t>{}</a:t></a:r></a:p>'
MARKED = '<a:p><a:pPr><a:buFont typeface="Wingdings"/><a:buChar char="{}"/></a:pPr><a:r><a:t>{}</a:t></a:r></a:p>'
SLIDE_PLACES = {
    "group in a group": (lambda s: group(group(shape(run("KATA")))), "KATA"),
    "link of a group": (lambda s: group(shape(run("Go")), click=link(s)), f"Go\n\n<{URL}>"),
    "link under the passing mouse": (lambda s: shape(run("Go", f"<a:rPr>{link(s, 'hlinkMouseOver')}</a:rPr>")), f"[Go](<{URL}>)"),
    "equation in a table": (lambda s: wrapped(table(f"<a:p>{EQUATION}</a:p>", run("B")), table("<a:p/>", run("B"))), "| $KATA$ | B |"),
    "equation in a paragraph": (lambda s: shape(f"<a:p>{wrapped(EQUATION, '<a:r><a:t>old</a:t></a:r>')}<a:r><a:t> end</a:t></a:r></a:p>"), "$KATA$ end"),
    "equation in a title": (lambda s: wrapped(shape(f"<a:p>{EQUATION}</a:p>", '<p:ph type="title"/>'), shape("", '<p:ph type="title"/>')), "# $KATA$"),
    "numbers in a table": (lambda s: table(NUMBERS.format("x") + NUMBERS.format("y"), run("B")), "| 4. x<br>5. y | B |"),
    "Chinese numbers": (lambda s: shape(NUMBERS.format("x").replace("arabicPeriod", "ea1ChsPeriod")), "4. x"),
    "sign kept as a letter": (lambda s: shape(run("\xfc", '<a:rPr><a:sym typeface="Wingdings"/></a:rPr>')), "\u2713"),
    "letter in an ordinary font": (lambda s: shape(run("\xe9", '<a:rPr><a:sym typeface="Arial"/></a:rPr>')), "\xe9"),
    "ticks and crosses": (lambda s: shape(MARKED.format("\xfc", "KATA") + MARKED.format("\xfb", "no")), "- \u2713 KATA\n- \u2717 no"),
    "ticks only": (lambda s: shape(MARKED.format("\xfc", "KATA") + MARKED.format("\xa7", "b")), "- KATA\n- b"),
    "ticks and crosses in a table": (lambda s: table(MARKED.format("\xfe", "KATA"), MARKED.format("\xfd", "no")), "| \u2713 KATA | \u2717 no |"),
    "picture that fills a shape": (lambda s: shape(run("KATA"), fill=f'<a:blipFill><a:blip r:embed="{picture(s)}"/><a:stretch/></a:blipFill>'), "]\n\nKATA"),
    "film on the web": (lambda s: photo(s, f'<a:videoFile r:link="{web(s.part, "video")}"/>'), f"]](<{URL}>)"),
    "film in another file": (lambda s: photo(s, f'<a:videoFile r:link="{web(s.part, "video", "file:///C:/films/KATA.mp4")}"/>'), " [Linked file: KATA.mp4]"),
    "old title of a picture": (lambda s: photo(s, name='name="p" title="KATA"'), "![KATA]"),
    "description of a shape": (lambda s: shape(name='name="s" descr="KATA"'), "[Alternative text: KATA]"),
    "description of a group": (lambda s: group(shape(), name='name="g" descr="KATA"'), "[Alternative text: KATA]"),
    "description of a chart": (lambda s: chart(s, name='name="f" descr="KATA"')[0], "[Alternative text: KATA]"),
    "text on a locked canvas": (lambda s: frame(f"<a:sp><a:txSp><a:txBody>{run('KATA')}</a:txBody></a:txSp></a:sp>", "lockedCanvas"), "KATA"),
    "typed label of a chart": (lambda s: chart(s, TYPED)[0], "| Feb | 8 (KATA) |"),
    "chart label from cells": (lambda s: chart(s, FROM_CELLS)[0], "| Feb | 8 (KATA) |"),
    "name of a trend line": (lambda s: chart(s, "<c:trendline><c:name>KATA</c:name></c:trendline>")[0], "### Chart: (trend line: KATA)"),
    "text box on a chart": (chart_with_text_box, "| Feb | 8 |\n\nKATA"),
    "chart of Office 2016": (newer_chart, "### Chart: Steps\n\n| Category | Cash |\n| --- | --- |\n| KATA | 5 |\n\n![photo]"),
    "text at a SmartArt arrow": (lambda s: diagram(s, run("One"), f'<dgm:pt modelId="2"><dgm:t>{run("Two")}</dgm:t></dgm:pt><dgm:pt modelId="3" type="sibTrans">'
                                                   f'<dgm:t>{run("KATA")}</dgm:t></dgm:pt>', '<dgm:cxn srcId="0" destId="2" srcOrd="1"/>')[0], "- One\n- KATA\n- Two"),
    "equation in SmartArt": (lambda s: diagram(s, f"<a:p>{EQUATION}</a:p>")[0], "- KATA"),
    "link in SmartArt": (diagram_with_link, f"- One\n\n<{URL}>"),
    "footer in two runs": (lambda s: shape(run("KA").replace("</a:p>", "<a:r><a:t>TA</a:t></a:r></a:p>"), '<p:ph type="ftr"/>'), "- KATA"),
}


@pytest.mark.parametrize("draw, expected", SLIDE_PLACES.values(), ids=SLIDE_PLACES.keys())
def test_places_on_a_slide(tmp_path, draw, expected):
    deck = Presentation()
    slide = new_slide(deck)
    slide.shapes._spTree.append(parse_xml(draw(slide)))
    result = convert(deck, tmp_path / "place.pptx", pdf_mode="images", metadata_mode="omit")
    assert expected in result.markdown
    assert "left out" not in " ".join(result.warnings)


@pytest.mark.parametrize("path", ["C:\\Users\\bob\\KATA.png", "\\\\bob\\share\\KATA.png", "file:///C:/Users/bob/KATA.png"])
def test_no_folder_of_the_author_is_told(tmp_path, path):
    """Office writes the path of a file as its description; a click can open a file as well."""
    deck = Presentation()
    slide = new_slide(deck)
    click = f'<a:hlinkClick r:id="{web(slide.part, address=path)}"/>'
    slide.shapes._spTree.append(parse_xml(shape(name=f'name="s" descr="{path}"', click=click)))
    markdown = convert(deck, tmp_path / "path.pptx").markdown
    assert "[Alternative text: KATA.png]\n\n[Linked file: KATA.png]" in markdown and "bob" not in markdown
    old = old_deck(tmp_path, ppt.shape(at=LOWER, properties=[(0x381, path)], data=CLICK), document=web_link(1, path)).markdown
    assert "[Alternative text: KATA.png]\n\n[Linked file: KATA.png]" in old and "bob" not in old


@pytest.mark.parametrize("draw", [
    lambda s: shape(NUMBERS.format("KATA").replace('startAt="4"', 'startAt="x"')),
    lambda s: table(NUMBERS.format("KATA").replace("<a:pPr>", '<a:pPr lvl="x">')),
    lambda s: shape(run("KATA"), fill="<a:blipFill><a:stretch/></a:blipFill>"),
    lambda s: re.sub("<p:nvGraphicFramePr>.*</p:nvGraphicFramePr>", "", table(run("KATA"))),
    lambda s: table(run("KATA")).replace("<a:tc>", '<a:tc gridSpan="x">'),
    lambda s: newer_chart(s).replace('name="photo"', 'name="KATA"'),
], ids=["number", "level", "fill without a picture", "frame without a name", "span", "chart without points"])
def test_a_damaged_piece_does_not_stop_the_deck(tmp_path, draw):
    deck = Presentation()
    slide = new_slide(deck)
    for xml in (shape(run("Before")), draw(slide)):
        slide.shapes._spTree.append(parse_xml(xml))
    for part in (relation.target_part for relation in slide.part.rels.values() if relation.reltype.endswith("/chartEx")):
        part._blob = part.blob.replace(b' idx="0"', b"")
    markdown = convert(deck, tmp_path / "damaged.pptx", pdf_mode="images", metadata_mode="omit").markdown
    assert "Before" in markdown and "KATA" in markdown


def test_places_beside_the_slides(tmp_path):
    """Notes with an equation and a text box, a table on the layout, the name of a section, an answer to a comment."""
    deck = Presentation()
    new_slide(deck)
    slide = new_slide(deck)
    slide.notes_slide.notes_text_frame.text = ""
    notes = slide.notes_slide.notes_placeholder._element
    tree = slide.notes_slide.shapes._spTree
    tree.append(parse_xml(wrapped(shape(f"<a:p>{EQUATION}</a:p>", '<p:ph type="body" idx="1"/>'), shape("", '<p:ph type="body" idx="1"/>'))))
    tree.append(parse_xml(shape(run("Beside the notes"))))
    tree.remove(notes)
    slide.slide_layout.shapes._spTree.append(parse_xml(table(run("On every slide"))))
    deck.part._element.append(parse_xml(f'<p:extLst {NAMES}><p:ext uri="x"><p14:sectionLst><p14:section name="Costs --&gt; &lt;b&gt;"><p14:sldIdLst>'
                                        f'<p14:sldId id="{slide.slide_id}"/></p14:sldIdLst></p14:section></p14:sectionLst></p:ext></p:extLst>'))
    answer = run("Answ").replace("</a:p>", "<a:r><a:t>er</a:t></a:r></a:p>")
    attach(slide.part, "/ppt/comments/modern.xml", f'<p188:cmLst {NAMES}><p188:cm><p188:replyLst><p188:reply><p188:txBody>{answer}</p188:txBody></p188:reply>'
           f"</p188:replyLst><p188:txBody>{run('Question')}</p188:txBody></p188:cm></p188:cmLst>", "http://schemas.microsoft.com/office/2018/10/relationships/comments")
    markdown = convert(deck, tmp_path / "beside.pptx", pdf_mode="images", metadata_mode="omit").markdown
    assert "### Notes:\n\n$KATA$\n\nBeside the notes" in markdown
    assert "## Headers and footers\n\n- On every slide" in markdown
    assert "<!-- Section: Costs —&gt; &lt;b&gt; -->\n<!-- Slide number: 2 -->" in markdown
    assert "- Slide 2: Question\n- Slide 2: Answer" in markdown


def test_ink_without_a_picture_is_named_and_does_not_stop_the_deck(tmp_path):
    deck = Presentation()
    slide = new_slide(deck)
    for xml in (wrapped('<p:contentPart r:id="rId9"/>', needs="p14"), shape(run("KATA"))):
        slide.shapes._spTree.append(parse_xml(xml))
    result = convert(deck, tmp_path / "ink.pptx")
    assert "KATA" in result.markdown and "Ink drawings without a picture of them were left out." in result.warnings


# PDF ------------------------------------------------------------------------------------------------------------------

def stream(head, body):
    return b"<< %s /Length %d >>\nstream\n%s\nendstream" % (head, len(body), body)


def words(value, font=b"F1", top=400):
    return b"BT /%s 11 Tf 1 0 0 1 60 %d Tm %s Tj ET\n" % (font, top, value if value[:1] == b"<" else b"(" + value + b")")


def pdf(path, content=b"", objects=None, resources=b"", page=b"", catalog=b""):
    """One page of ordinary text and ``content``; font X is object 10 and the annotations are those of ``page``."""
    text = b"".join(words(b"Line %d tells what the committee wrote in %d." % (line, 1900 + 7 * line), top=760 - 14 * line) for line in range(6))
    parts = {1: b"<< /Type /Catalog /Pages 2 0 R %s >>" % catalog, 2: b"<< /Type /Pages /Kids [6 0 R] /Count 1 >>",
             3: b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
             6: b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 800] /Resources << /Font << /F1 3 0 R /X 10 0 R >> %s >> /Contents 7 0 R %s >>" % (
                 resources, page), 7: stream(b"", text + content), **(objects or {})}
    data, places = bytearray(b"%PDF-1.7\n"), {}
    for number, body in parts.items():
        places[number] = len(data)
        data += b"%d 0 obj\n%s\nendobj\n" % (number, body)
    start = len(data)
    data += b"xref\n0 1\n0000000000 65535 f \n" + b"".join(b"%d 1\n%010d 00000 n \n" % place for place in places.items())
    path.write_bytes(data + b"trailer << /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF" % (max(parts) + 1, start))
    return ConverterRouter(options=ConversionOptions(pdf_mode="images", metadata_mode="omit")).convert(path)


def simple_font(name, more=b""):
    return {10: b"<< /Type /Font /Subtype /Type1 /BaseFont /%s %s >>" % (name, more)}


@pytest.mark.parametrize("font, value, expected", [
    (simple_font(b"Symbol"), b"5 mg = 41\xb0", "5 μγ = 41°"),
    (simple_font(b"ABCDEF+SymbolMT", b"/Encoding /WinAnsiEncoding"), b"a\xb3b", "α≥β"),
    (simple_font(b"ZapfDingbats"), b"4 8 \xb7", "✔ ✘ ❷"),
    (simple_font(b"ZapfDingbats", b"/Encoding << /Differences [65 /a20 /a24 /a121] >>"), b"A B C", "✔ ✘ ②"),
    (simple_font(b"Wingdings"), b"x\xfb\xfe", "⌧✗☑"),
    (simple_font(b"ABCDEF+AdvP4C4E74", b"/Encoding << /Differences [65 /C0 /C6] >>"), b"A B", "\u2212 \u00b1"),
    (simple_font(b"ABCDEF+TeX_CM_Maths_Symbols"), b"\\0005", "\u22125"),
    (simple_font(b"Helvetica"), b"5 mg", "5 mg"),
], ids=["Symbol", "Symbol with letters declared", "ZapfDingbats", "ZapfDingbats by name", "Wingdings", "signs numbered as in TeX", "minus at the first place", "letters stay"])
def test_signs_of_symbol_fonts_in_a_pdf(tmp_path, font, value, expected):
    """These fonts draw signs in the places of letters: 5 mg is not 5 \u03bcg."""
    assert expected in pdf(tmp_path / "signs.pdf", words(b"Dose", top=380) + b"BT /X 11 Tf 1 0 0 1 90 380 Tm (" + value + b") Tj ET\n", font).markdown


def test_a_font_file_with_the_usual_letters_keeps_the_layout(tmp_path):
    """Such a font neither names its letters in the PDF nor in its file: the page was read as plain text, its tables too."""
    file = b"%!PS-AdobeFont-1.0: Foo\n/Encoding StandardEncoding def\ncurrentdict end\n"
    font = {**simple_font(b"Foo", b"/FontDescriptor 11 0 R /FirstChar 32 /Widths [%s]" % b" ".join([b"500"] * 96)),
            11: b"<< /Type /FontDescriptor /FontName /Foo /Flags 32 /FontFile 12 0 R >>", 12: stream(b"/Length1 %d" % len(file), file)}
    content = b"".join(words(value, b"X", 400 - 14 * row).replace(b" 60 ", b" %d " % x) for row, line in enumerate((
        (b"Town", b"Rain", b"Days"), (b"Minot", b"12", b"31"), (b"Fargo", b"15", b"28"), (b"Hope", b"9", b"17"))) for x, value in zip((60, 200, 340), line))
    assert "| Town | Rain | Days |\n| --- | --- | --- |\n| Minot | 12 | 31 |" in pdf(tmp_path / "letters.pdf", content, font).markdown


def two_bytes(name):
    return {**NAMELESS, 10: NAMELESS[10].replace(b"Foo", name), 11: NAMELESS[11].replace(b"Foo", name)}


def test_a_two_byte_font_of_signs_names_its_glyphs(tmp_path):
    """Acrobat keeps only the numbers of the glyphs in the font file of Wingdings."""
    content = words(b"Dose", top=380) + words(b"<003900c600830089>", b"X", 380).replace(b" 60 ", b" 90 ")
    assert "\u2713\u2192\u25aa\u2751" in pdf(tmp_path / "glyphs.pdf", content, two_bytes(b"ABCDEF+Wingdings-Regular")).markdown


def test_square_bullets_make_a_list(tmp_path):
    content = b"".join(words(b"n", b"X", 400 - 14 * line) + words(b"Item %d" % line, top=400 - 14 * line).replace(b" 60 ", b" 75 ") for line in range(3))
    assert "- Item 0\n- Item 1\n- Item 2" in pdf(tmp_path / "bullets.pdf", content, simple_font(b"Wingdings")).markdown


@pytest.mark.parametrize("value, expected", [
    (b"m = 5", "μ = 5"), (b"\xfd x", "⎬ ξ"), (b"\xb7 a", "- α")], ids=["Greek letter", "bracket", "bullet"])
def test_a_line_that_starts_with_a_sign_keeps_it(tmp_path, value, expected):
    assert f"\n{expected}" in pdf(tmp_path / "start.pdf", words(value, b"X"), simple_font(b"Symbol")).markdown


def note(kind, more=b"", **objects):
    """An annotation as object 20 and whatever it points at."""
    return {"page": b"/Annots [20 0 R]", "objects": {
        20: b"<< /Type /Annot /Subtype /%s /Rect [60 300 200 330] %s >>" % (kind, more), **{int(key[1:]): value for key, value in objects.items()}}}


def field(more, flags=b"", **objects):
    return {**note(b"Widget", more, **objects), "catalog": b"/AcroForm << /Fields [20 0 R] %s >>" % flags}


def look(value):
    return stream(b"/Type /XObject /Subtype /Form /BBox [0 0 140 30] /Resources << /Font << /F1 3 0 R >> >>", b"BT /F1 11 Tf 2 10 Td (" + value + b") Tj ET")


NAMELESS = {  # a font that does not tell which letters its glyphs are
    10: b"<< /Type /Font /Subtype /Type0 /BaseFont /Foo /Encoding /Identity-H /DescendantFonts [11 0 R] >>",
    11: b"<< /Type /Font /Subtype /CIDFontType2 /BaseFont /Foo /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /DW 600"
        b" /FontDescriptor 12 0 R >>",
    12: b"<< /Type /FontDescriptor /FontName /Foo /Flags 4 /FontBBox [0 -200 1000 800] /Ascent 800 /Descent -200 /ItalicAngle 0 /CapHeight 700 /StemV 80 >>"}

PDF_PLACES = {
    "text told beside letters without names": (dict(
        content=b"/Span << /ActualText (KATA) >> BDC\n" + words(b"<0005000600070006>", b"X") + b"EMC\n", objects=NAMELESS), "\n\nKATA"),
    "letters of their own names": (dict(objects={
        10: b"<< /Type /Font /Subtype /Type3 /FontBBox [0 0 1000 1000] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /K 14 0 R /A 14 0 R /T 14 0 R >>"
            b" /Encoding << /Differences [97 /K /A /T] >> /FirstChar 97 /LastChar 99 /Widths [600 600 600] >>",
        14: stream(b"", b"600 0 0 0 500 500 d1 0 0 500 500 re f")}, content=words(b"abcb", b"X")), "\n\nKATA"),
    "comment with formatted text only": (note(b"Text", b"/T (Ann) /RC (<body><p>KATA &amp; co</p></body>)"), "Comments:\n- Ann: KATA & co"),
    "text box that the page draws": (note(b"FreeText", b"/Contents (KATA) /AP << /N 21 0 R >>", o21=look(b"KATA")), "\n\nKATA"),
    "watermark": (note(b"Watermark", b"/AP << /N 21 0 R >>", o21=look(b"KATA")), "\n\nKATA"),
    "text about an attached file": (note(b"FileAttachment", b"/Contents (KATA) /FS << /F (a.txt) >>"), "Attached file, not converted: a.txt (KATA)"),
    "words struck out": ({**note(b"StrikeOut", b"/T (Ann) /Contents (why) /QuadPoints [60 410 90 410 60 398 90 398]"),
                          "content": words(b"KATA stays here")}, "Ann: struck out: KATA; why"),
    "place in another file": (note(b"Link", b"/A << /S /GoToR /F (C:/x/KATA.pdf) /D [0 /Fit] >>"), "Links:\n- \\[Linked file: KATA.pdf\\]"),
    "address of a file": (note(b"Link", b"/A << /S /URI /URI (file:///C:/bob/my%20KATA.pdf) >>"), "Links:\n- \\[Linked file: my KATA.pdf\\]"),
    "slide in another file": (note(b"Link", b"/A << /S /GoToR /F (KATA.ppt#264,9,Slide 9) >>"), "Links:\n- \\[Linked file: KATA.ppt\\]"),
    "path as the text about a file": (note(b"FileAttachment", b"/Contents (C:\\\\bob\\\\a.txt) /FS << /F (KATA.txt) >>"), "converted: KATA.txt (a.txt)"),
    "file that a link opens": (note(b"Link", b"/A << /S /Launch /F << /F (KATA.doc) >> >>"), "Links:\n- \\[Linked file: KATA.doc\\]"),
    "address behind a button": (note(b"Widget", b"/FT /Btn /Ff 65536 /T (b) /A << /S /URI /URI (https://example.com/KATA) >>"),
                                "[https://example.com/KATA](<https://example.com/KATA>)"),
    "words on a button": (field(b"/FT /Btn /Ff 65536 /T (b) /AP << /N 21 0 R >>", o21=look(b"KATA")), "\n\nKATA"),
    "long value of a field": (field(b"/FT /Tx /T (name) /V 21 0 R", o21=stream(b"", b"KATA")), "- name: KATA"),
    "choice with a code": (field(b"/FT /Ch /T (land) /V (k1) /Opt [[(k1) (KATA)] [(k2) (b)]]"), "- land: KATA"),
    "several choices": (field(b"/FT /Ch /Ff 2097152 /T (land) /V [(KATA) (b)] /Opt [(KATA) (b)]"), "- land: KATA, b"),
    "signature without a look": (field(b"/FT /Sig /T (sign) /V << /Name (KATA) /Reason (I agree) /M (D:20240102030405) >>"),
                                 "- sign: signed by KATA, I agree, 2024-01-02"),
    "value of the field above the field above": ({**note(b"Widget", b"/Parent 21 0 R", o21=b"<< /T (b) /Parent 22 0 R /Kids [20 0 R] >>",
                                                         o22=b"<< /FT /Tx /T (a) /V (KATA) /Kids [21 0 R] >>"),
                                                  "catalog": b"/AcroForm << /Fields [22 0 R] >>"}, "- b: KATA"),
}


@pytest.mark.parametrize("parts, expected", PDF_PLACES.values(), ids=PDF_PLACES)
def test_places_of_a_pdf(tmp_path, parts, expected):
    markdown = pdf(tmp_path / "place.pdf", **parts).markdown
    assert expected in markdown
    assert markdown.count("KATA") == expected.count("KATA") + (expected.startswith("Ann: struck"))


@pytest.mark.parametrize("parts", [
    note(b"StrikeOut", b"/T (A) /QuadPoints 5"),
    {"objects": simple_font(b"ZapfDingbats", b"/Encoding << /Differences 5 >>"), "content": words(b"A", b"X")},
], ids=["corners", "names of signs"])
def test_a_damaged_value_does_not_cost_the_layout_of_a_pdf(tmp_path, parts):
    assert not [warning for warning in pdf(tmp_path / "damaged.pdf", **parts).warnings if "analysis failed" in warning]


SHARED = b"[" + b"".join(b"[(k%d) (v%d)]" % (at, at) for at in range(4000)) + b"]"


@pytest.mark.parametrize("parts, expected", [
    ({"page": b"/Annots [" + b"20 0 R " * 1000 + b"]", "catalog": b"/AcroForm << /Fields [20 0 R] >>", "objects": {
        20: b"<< /Type /Annot /Subtype /Widget /Rect [60 300 200 330] /FT /Ch /T (a) /V (k5) /Opt 21 0 R >>", 21: SHARED}}, "- a: v5"),
    (note(b"Text", b"/RC (" + b"<" * 200_000 + b")"), "<<<"),
    ({"page": b"/Annots [" + b"20 0 R " * 40 + b"]", "content": b"".join(words(b"KATA stays here and there", top=600 - 3 * line) for line in range(150)), "objects": {
        20: b"<< /Type /Annot /Subtype /StrikeOut /Rect [60 300 200 330] /T (A) /QuadPoints [" + b"60 410 90 410 60 398 90 398 " * 20_000 + b"] >>"}}, "wrote in 1900"),
], ids=["choices", "tags without an end", "corners"])
def test_a_small_pdf_cannot_ask_for_minutes(tmp_path, parts, expected):
    started = time.perf_counter()
    assert expected in pdf(tmp_path / "slow.pdf", **parts).markdown.replace("\\", "")
    assert time.perf_counter() - started < 6


def test_vertical_writing_is_read_down_its_columns(tmp_path):
    """Japanese and Chinese books: the lines run from top to bottom and follow each other from right to left."""
    lines = ["この文書は縦書きです。", "次の行は左にあります。"]
    signs = sorted(set("".join(lines)))
    content = b"".join(b"BT /X 12 Tf 1 0 0 1 %d 750 Tm <%s> Tj ET\n" % (
        500 - 60 * at, b"".join(b"%04x" % (signs.index(sign) + 1) for sign in line)) for at, line in enumerate(lines))
    names = b"".join(b"<%04x> <%04x>\n" % (at + 1, ord(sign)) for at, sign in enumerate(signs))
    unicode_map = b"begincmap 1 begincodespacerange <0000> <ffff> endcodespacerange %d beginbfchar\n%sendbfchar endcmap" % (len(signs), names)
    markdown = pdf(tmp_path / "vertical.pdf", objects={
        **NAMELESS, 7: stream(b"", content), 13: stream(b"", unicode_map),
        10: NAMELESS[10].replace(b"Identity-H", b"Identity-V /ToUnicode 13 0 R"), 11: NAMELESS[11].replace(b"/DW 600", b"/DW 1000")}).markdown
    assert "\n\n".join(lines) in markdown


def test_description_of_a_figure_stands_at_its_picture(tmp_path):
    figure = b"<< /Type /StructElem /S /Figure /P 22 0 R /Pg 6 0 R /K 0 /Alt (C:\\\\bob\\\\KATA ]\\(x) >>"
    markdown = pdf(
        tmp_path / "figure.pdf", b"/Figure << /MCID 0 >> BDC q 80 0 0 80 60 400 cm /I Do Q EMC q 80 0 0 80 60 200 cm /J Do Q",
        resources=b"/XObject << /I 21 0 R /J 24 0 R >>", page=b"/StructParents 0", catalog=b"/MarkInfo << /Marked true >> /StructTreeRoot 22 0 R",
        objects={number: stream(b"/Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceGray /BitsPerComponent 8", shade * 64)
                 for number, shade in ((21, b"\x80"), (24, b"\x90"))} | {
            22: b"<< /Type /StructTreeRoot /K 23 0 R /ParentTree << /Nums [0 [23 0 R]] >> >>", 23: figure}).markdown
    assert re.findall(r"!\[(.*)\]\[", markdown) == ["KATA )(x", "PDF page 1, image 2"]


@pytest.mark.parametrize("parts, expected", [
    (note(b"Screen", b"/T (film)"), "Embedded audio and video were left out."),
    ({"catalog": b"/NeedsRendering true /AcroForm << /Fields [] /XFA 21 0 R >>",
      "objects": {21: stream(b"", b'<xdp:xdp xmlns:xdp="http://ns.adobe.com/xdp/"></xdp:xdp>')}}, "only in Adobe Acrobat"),
], ids=["film", "form without pages"])
def test_what_a_pdf_cannot_give_is_named(tmp_path, parts, expected):
    assert any(expected in warning for warning in pdf(tmp_path / "place.pdf", **parts).warnings)


# PowerPoint 97-2003 ---------------------------------------------------------------------------------------------------

def old_deck(folder, *shapes, master=b"", document=b"", pictures=b"", flags=1):
    slide = ppt.page(ppt.shape(ppt.text("first")), *shapes, master=90 if master else 0)
    slide = slide.replace(ppt.number(90, 0, 0), ppt.number(90, 0, flags))  # 1: the slide shows what is on its master
    return ppt.convert(ppt.deck(folder, slide, master=master, document=document, pictures=pictures))


def web_link(index, address=URL):
    return ppt.record(0x409, ppt.record(0xFD7, ppt.record(0xFD3, ppt.number(index)), ppt.record(0xFBA, address.encode("utf-16-le"), instance=1)))


CLICK = ppt.record(0xFF2, ppt.record(0xFF3, ppt.number(0, 1) + bytes([4, 0, 0, 8, 0, 0, 0, 0])))
LOWER = (0, 200, 500, 400)


@pytest.mark.parametrize("shapes, document, expected", [
    ([ppt.shape(at=LOWER, properties=[(0x381, "KATA")])], b"", "[Alternative text: KATA]"),
    ([ppt.group(ppt.shape(ppt.text("member"), LOWER, child=True), at=LOWER, properties=[(0x381, "KATA")])], b"", "[Alternative text: KATA]"),
    ([ppt.shape(at=LOWER, data=CLICK)], web_link(1), f"<{URL}>"),
], ids=["description of a drawing", "description of a group", "address behind a drawing"])
def test_places_of_an_old_deck(tmp_path, shapes, document, expected):
    assert expected in old_deck(tmp_path, *shapes, document=document).markdown.replace("\\", "")


def test_numbers_in_a_table_cell_of_an_old_deck(tmp_path):
    numbering = ppt.record(0x1388, ppt.record(0x138A, ppt.record(0xFBA, "___PPT9".encode("utf-16-le")), ppt.record(
        0x138B, ppt.record(0xFAC, struct.pack("<IHHHI", 0x3000000, 1, 3, 4, 0)))))
    cell = ppt.text("one\rtwo", 4, ppt.look([(4, 0, 1), (4, 0, 1)], [(8, 0, 0)]))
    table = ppt.group(ppt.shape(ppt.text("head"), (0, 0, 100, 50), child=True), ppt.shape(cell, (0, 50, 100, 100), child=True, data=numbering),
                      at=(0, 0, 100, 100), properties=[(0x39F, 1)])
    markdown = old_deck(tmp_path, table).markdown
    assert re.search(r"4\\?\. one.*5\\?\. two", markdown, re.S)


def test_picture_that_fills_a_shape_of_an_old_deck(tmp_path):
    data = BytesIO()
    Image.new("RGB", (2, 2), "red").save(data, "PNG")
    blip = ppt.record(0xF01E, bytes(17), data.getvalue(), instance=0x6E0)
    store = ppt.record(0x40B, ppt.record(0xF000, ppt.record(0xF001, ppt.record(0xF007, bytes(20), ppt.number(len(blip), 1, 0), bytes(4)))))
    filled = old_deck(tmp_path, ppt.shape(ppt.text("KATA"), LOWER, properties=[(0x180, 3), (0x186, 1), (0x380, "photo")]), document=store, pictures=blip)
    assert re.search(r"!\[photo\]\(data:image/png.*KATA", filled.markdown, re.S)
    tiles = old_deck(tmp_path, ppt.shape(ppt.text("KATA"), LOWER, properties=[(0x180, 2), (0x186, 1)]), document=store, pictures=blip)
    assert "data:image" not in tiles.markdown


@pytest.mark.parametrize("flags", [1, 0], ids=["shown", "left out on this slide"])
def test_text_on_the_master_of_an_old_deck(tmp_path, flags):
    page_number = ppt.text("Page *") + ppt.record(0xFD8, ppt.number(5))
    master = ppt.page(ppt.shape(ppt.text("Click to edit", 0), placeholder=1), ppt.shape(ppt.text("KATA only"), LOWER),
                      ppt.shape(page_number, (0, 500, 9, 600)), kind=0x3F8)
    markdown = old_deck(tmp_path, master=master, flags=flags).markdown
    assert ("## Headers and footers\n\n- KATA only" in markdown) == bool(flags)
    assert "Page" not in markdown and "Click" not in markdown


# Pictures -------------------------------------------------------------------------------------------------------------

def words_on(ground, ink, value="KATA words", mode="RGBA"):
    picture = Image.new(mode, (700, 160), ground)
    ImageDraw.Draw(picture).text((30, 40), value, fill=ink, font=ImageFont.load_default(60))
    return picture


@pytest.mark.parametrize("name, picture", [
    ("light.png", words_on((0, 0, 0, 0), (255, 255, 255, 255))),
    ("dark.png", words_on((0, 0, 0, 0), (0, 0, 0, 255))),
    ("float.tif", words_on("white", "black").convert("L").convert("F").point(lambda value: value / 255 + 0)),
    ("whole.tif", words_on("#808080", "black").convert("L").convert("I").point(lambda value: value * 500 + 70000)),
], ids=["white on nothing", "black on nothing", "numbers from 0 to 1", "large numbers"])
def test_words_of_unusual_pictures_are_read(tmp_path, name, picture):
    picture.save(tmp_path / name)
    result = ConverterRouter(options=ConversionOptions(metadata_mode="omit")).convert(tmp_path / name)
    assert "KATA words" in result.markdown


@pytest.mark.parametrize("name", ["moves.gif", "moves.png", "moves.webp"])
def test_later_frames_of_an_animation_are_named(tmp_path, name):
    first, second = (words_on("white", "black", value, "RGB") for value in ("KATA words", "Second"))
    first.save(tmp_path / name, save_all=True, append_images=[second], duration=500)
    result = ConverterRouter(options=ConversionOptions(metadata_mode="omit")).convert(tmp_path / name)
    assert "KATA words" in result.markdown
    assert "This picture is an animation: only the text of its first frame was read." in result.warnings
