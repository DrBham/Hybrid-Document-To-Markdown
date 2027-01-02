"""Every place of a Word or RTF document that can hold content: each has a marker of its own, which must reach the Markdown."""
from io import BytesIO
import re
import struct
from zipfile import ZipFile

from PIL import Image
import pytest

import test_no_content_lost_in_sheets as sheets
from test_legacy_powerpoint import record, shape as art
from test_legacy_word import SPECIAL, convert as convert_doc, location, plc, word
from test_rtf_reader import convert as convert_rtf
from document_converter.converters.embedded_files import _package_suffix
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter

OFFICE = "http://schemas.openxmlformats.org/"
RELATION = OFFICE + "officeDocument/2006/relationships/"
WORD_2010 = "http://schemas.microsoft.com/office/word/2010/"
SPACES = {
    "w": OFFICE + "wordprocessingml/2006/main", "r": RELATION[:-1], "m": OFFICE + "officeDocument/2006/math", "v": "urn:schemas-microsoft-com:vml",
    "o": "urn:schemas-microsoft-com:office:office", "mc": OFFICE + "markup-compatibility/2006", "a": OFFICE + "drawingml/2006/main",
    "wp": OFFICE + "drawingml/2006/wordprocessingDrawing", "pic": OFFICE + "drawingml/2006/picture", "c": OFFICE + "drawingml/2006/chart",
    "dgm": OFFICE + "drawingml/2006/diagram", "lc": OFFICE + "drawingml/2006/lockedCanvas", "wps": WORD_2010 + "wordprocessingShape",
    "wpg": WORD_2010 + "wordprocessingGroup", "cx": "http://schemas.microsoft.com/office/drawing/2014/chartex",
    "c15": "http://schemas.microsoft.com/office/drawing/2012/chart", "ax": "http://schemas.microsoft.com/office/2006/activeX",
    "cdr": OFFICE + "drawingml/2006/chartDrawing", "ds": OFFICE + "officeDocument/2006/customXml",
}
NAMES = " ".join(f'xmlns:{prefix}="{address}"' for prefix, address in SPACES.items())


def png():
    picture = BytesIO()
    Image.new("RGB", (40, 30), "red").save(picture, "PNG")
    return picture.getvalue()


def relations(entries):
    return f'<Relationships xmlns="{OFFICE}package/2006/relationships">' + "".join(
        f'<Relationship Id="{key}" Type="{RELATION}{kind}" Target="{target}"{mode}/>' for key, kind, target, mode in entries) + "</Relationships>"


def convert(folder, body, main="word/document.xml", links=(), **parts):
    """The result for a package with this text; ``parts``: {name with __ for the slash: XML}, ``links``: (id, kind, target) of the text."""
    files = {name.replace("__", "/") + ".xml": text for name, text in parts.items()}
    kinds = [(re.fullmatch(r"word/(?:\w+/)?(header|footer|footnotes|endnotes|comments|numbering|styles)\d*\.xml", name), name) for name in files]
    entries = [(key, kind, target, ' TargetMode="External"' if "://" in target else "") for key, kind, target in [
        ("img", "image", "media/image1.png"), *links, *((f"part{index}", kind[1], name[5:]) for index, (kind, name) in enumerate(kinds) if kind)]]
    files[main] = f"<w:document><w:body>{body}<w:sectPr/></w:body></w:document>"
    path = folder / "places.docx"
    with ZipFile(path, "w") as package:
        package.writestr("[Content_Types].xml", f'<Types xmlns="{OFFICE}package/2006/content-types"><Default Extension="png" ContentType="image/png"/></Types>')
        package.writestr("_rels/.rels", relations([("r", "officeDocument", main, "")]))
        if '"img"' in "".join(files.values()):
            package.writestr("word/media/image1.png", png())
        for name, text in files.items():
            package.writestr(name, re.sub(r"^<([\w:]+)", lambda start: f"<{start[1]} {NAMES}", text))
            if name.startswith("word/") and not name.startswith("word/charts/"):
                holder, _, base = name.rpartition("/")
                package.writestr(f"{holder}/_rels/{base}.rels", relations(entries))
        package.writestr("word/charts/_rels/chart1.xml.rels", relations([("shapes", "chartUserShapes", "../drawings/drawing1.xml", "")]))
        package.writestr("customXml/_rels/item1.xml.rels", relations([("r", "customXmlProps", "itemProps1.xml", "")]))
    return ConverterRouter(options=ConversionOptions(pdf_mode="images", metadata_mode="omit")).convert(path)


def p(*runs, properties=""):
    return f"<w:p>{f'<w:pPr>{properties}</w:pPr>' if properties else ''}{''.join(runs)}</w:p>"


def r(text):
    return f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>'


def inline(content, uri="x", describe=""):
    return (f'<w:r><w:drawing><wp:inline><wp:docPr id="7" name="Object 7" descr="{describe}"/><a:graphic><a:graphicData uri="{uri}">{content}'
            "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>")


def field(code, result=""):
    return (f'<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> {code} </w:instrText></w:r>'
            f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>{result}<w:r><w:fldChar w:fldCharType="end"/></w:r>')


def notes(kind, *texts):
    return f"<w:{kind}s>" + "".join(f'<w:{kind} w:id="{index}">{text}</w:{kind}>' for index, text in enumerate(texts, 1)) + f"</w:{kind}s>"


def note(kind, number=1):
    return f'<w:r><w:{kind}Reference w:id="{number}"/></w:r>'


def equation(text):
    return f"<m:oMath><m:r><m:t>{text}</m:t></m:r></m:oMath>"


def words(text, tag="a:p"):
    return f"<{tag}><a:r><a:t>{text}</a:t></a:r></{tag}>"


def rich(text):
    return f"<c:tx><c:rich>{words(text)}</c:rich></c:tx>"


def cached(text):
    return f'<c:strRef><c:strCache><c:pt idx="0"><c:v>{text}</c:v></c:pt></c:strCache></c:strRef>'


BOX = "<wps:wsp><wps:txbx><w:txbxContent>" + p(r("KATA")) + "</w:txbxContent></wps:txbx></wps:wsp>"
PICTURE = '<pic:pic><pic:blipFill><a:blip r:embed="img"/></pic:blipFill></pic:pic>'
CHART = inline('<c:chart r:id="chart"/>')
DIAGRAM = inline('<dgm:relIds r:dm="diagram"/>')
DIAGRAM_DATA = (f'<dgm:dataModel><dgm:ptLst><dgm:pt modelId="1" type="doc"/><dgm:pt modelId="2"><dgm:t>{words("KATA")}</dgm:t></dgm:pt></dgm:ptLst>'
                '<dgm:cxnLst><dgm:cxn srcId="1" destId="2"/></dgm:cxnLst></dgm:dataModel>')
CHART_DATA = (f"<c:chartSpace><c:chart><c:plotArea><c:barChart><c:ser><c:tx>{cached('Sales')}</c:tx>"
              f'<c:dLbls><c:dLbl><c:idx val="0"/>{rich("KATA typed")}</c:dLbl></c:dLbls>'
              f'<c:cat>{cached("May")}</c:cat><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>41</c:v></c:pt></c:numCache></c:numRef></c:val>'
              '<c:extLst><c:ext><c15:showDataLabelsRange val="1"/><c15:datalabelsRange><c15:dlblRangeCache><c:pt idx="0"><c:v>KATA cell</c:v></c:pt>'
              "</c15:dlblRangeCache></c15:datalabelsRange></c:ext></c:extLst></c:ser></c:barChart>"
              f"<c:valAx><c:dispUnits><c:dispUnitsLbl>{rich('KATA unit')}</c:dispUnitsLbl></c:dispUnits></c:valAx></c:plotArea></c:chart>"
              '<c:userShapes r:id="shapes"/></c:chartSpace>')
CHART_PARTS = {"links": [("chart", "chart", "charts/chart1.xml")], "word__charts__chart1": CHART_DATA,
               "word__drawings__drawing1": f"<c:userShapes><cdr:sp><cdr:txBody>{words('KATA drawn')}</cdr:txBody></cdr:sp></c:userShapes>"}
NEW_CHART = ('<cx:chartSpace><cx:chartData><cx:data id="0"><cx:strDim><cx:lvl><cx:pt idx="0">May</cx:pt></cx:lvl></cx:strDim><cx:numDim><cx:lvl>'
             '<cx:pt idx="0">52</cx:pt></cx:lvl></cx:numDim></cx:data></cx:chartData><cx:chart><cx:title><cx:tx><cx:txData><cx:v>Tree</cx:v></cx:txData>'
             "</cx:tx></cx:title><cx:plotArea><cx:plotAreaRegion><cx:series><cx:tx><cx:txData><cx:v>Sales</cx:v></cx:txData></cx:tx></cx:series>"
             "</cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>")
LISTS = ('<w:numbering><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="3"/><w:numFmt w:val="lowerLetter"/>'
         '<w:lvlText w:val="(%1)"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>')
ITEM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
SIGNS = '<w:r><w:t>one</w:t><w:noBreakHyphen/><w:t>two</w:t><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>'
CHECKED = field("FORMCHECKBOX").replace('"begin"/>', '"begin"><w:ffData><w:checkBox><w:default w:val="0"/><w:checked/></w:checkBox></w:ffData></w:fldChar>')
LINK = field('HYPERLINK "https://a.org/x" \\o "tip"', r("site"))
BOUND = ('<w:sdt><w:sdtPr><w:dataBinding w:prefixMappings="xmlns:n=\'urn:x\'" w:xpath="/n:form[1]/n:name[1]" w:storeItemID="{{1A}}"/>{}<w:text/></w:sdtPr>'
         "<w:sdtContent>{}</w:sdtContent></w:sdt>")
STORE = {"customXml__item1": '<n:form xmlns:n="urn:x"><n:name>KATA</n:name></n:form>', "customXml__itemProps1": '<ds:datastoreItem ds:itemID="{1a}"/>'}


OUT = {"links": [("to", "hyperlink", "https://a.org/x")]}


def linked(content, describe=""):
    return inline(content, describe=describe).replace('"/><a:graphic>', '"><a:hlinkClick r:id="to"/></wp:docPr><a:graphic>')


def alternate(choice, fallback):
    return f'<mc:AlternateContent><mc:Choice Requires="wps">{choice}</mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>'


PLACES = {
    "text box whose copy for old programs is empty": (p(r("a"), alternate(inline(BOX), "<w:r><w:pict/></w:r>")), {}, "a\n\nKATA"),
    "text of a drawing from another program": (
        p(r("a"), inline(f"<lc:lockedCanvas><a:sp><a:txSp><a:txBody><a:bodyPr/>{words('KATA')}</a:txBody></a:txSp></a:sp></lc:lockedCanvas>")), {}, "a\n\nKATA"),
    "description of an arrow": (p(r("a "), inline("<wps:wsp/>", describe="KATA to the exit")), {}, "a [Drawing not included: KATA to the exit]"),
    "description of an arrow of an old file": (
        p(r("a "), '<w:r><w:pict><v:line alt="KATA to the exit"/></w:pict></w:r>'), {}, "a [Drawing not included: KATA to the exit]"),
    "description of a picture of an old file": (
        p('<w:r><w:pict><v:shape alt="KATA map"><v:imagedata r:id="img"/></v:shape></w:pict></w:r>'), {}, "![KATA map]["),
    "labels, unit and text boxes of a chart": (
        p(CHART), CHART_PARTS, "Chart: (KATA unit)\n\n| Category | Sales |\n| --- | --- |\n| May | 41 (KATA cell KATA typed) |\n\nKATA drawn"),
    "chart in a note": (p(r("a"), note("footnote")), {**CHART_PARTS, "word__footnotes": notes("footnote", p(r("b"), CHART))}, "<td>41 (KATA cell"),
    "chart of Office 2016 beside its picture": (
        p(alternate(inline('<cx:chart r:id="new"/>'), inline(PICTURE))),
        {"links": [("new", "chartEx", "charts/chart2.xml")], "word__charts__chart2": NEW_CHART},
        "Chart: Tree\n\n| Category | Sales |\n| --- | --- |\n| May | 52 |"),
    "diagram in a note": (p(r("a"), note("endnote")), {
        "links": [("diagram", "diagramData", "diagrams/data1.xml")], "word__diagrams__data1": DIAGRAM_DATA,
        "word__endnotes": notes("endnote", p(r("b"), DIAGRAM))}, "• KATA"),
    "bar code": (p(field('DISPLAYBARCODE "KATA" QR')), {}, '[Field: DISPLAYBARCODE "KATA" QR]'),
    "formula field with an empty result": (p(field("EQ \\f(KATA,2)")), {}, "[Field: EQ \\f(KATA,2)]"),
    "reading above words as a field": (p(r("a"), field('EQ \\* jc2 \\* "Font:MS Mincho" \\* hps10 \\o\\ad(\\s\\up 9(KATA),東京)'), r("b")), {}, "a東京(KATA)b"),
    "endnote in a footnote": (p(r("a"), note("footnote")), {
        "word__footnotes": notes("footnote", p(r("b"), note("endnote"))), "word__endnotes": notes("endnote", p(r("KATA")))}, "b [Note: KATA]"),
    "labels of a list in a note": (p(r("a"), note("footnote")), {
        "word__footnotes": notes("footnote", p(r("KATA"), properties=ITEM) + p(r("next"), properties=ITEM)), "word__numbering": LISTS},
        "<p>(c) KATA</p><p>(d) next"),
    "label, equation and signs in a header": (p(r("a")), {
        "word__header1": "<w:hdr>" + p(r("KATA "), equation("x+1"), SIGNS, properties=ITEM) + "</w:hdr>", "word__numbering": LISTS},
        "- (c) KATA $x+1$one\u2011two\u2713"),
    "equation and signs in a comment": (p(r("a")), {
        "word__comments": '<w:comments><w:comment w:id="0" w:author="Ann">' + p(r("KATA "), equation("x+1"), SIGNS) + "</w:comment></w:comments>"},
        "(Ann): KATA $x+1$one\u2011two\u2713"),
    "check box and links in a header": (p(r("a")), {"word__header1": "<w:hdr>" + p(CHECKED, r(" KATA "), LINK, r(" "), field(
        'HYPERLINK "http://www.b.org/"', r("www.b.org"))) + "</w:hdr>"}, "- \u2611 KATA site (https://a.org/x) www.b.org"),
    "check box and link in a comment": (p(r("a")), {
        "word__comments": f'<w:comments><w:comment w:id="0" w:author="Ann">{p(CHECKED, r(" KATA "), LINK)}</w:comment></w:comments>'},
        "(Ann): \u2611 KATA site (https://a.org/x)"),
    "main part with another name": (p(r("text"), properties=ITEM), {
        "main": "word/document2.xml", "word__header1": f"<w:hdr>{p(r('KATA'))}</w:hdr>", "word__numbering2": LISTS}, "(c) text\n\n---\n\n## Headers and footers\n\n- KATA"),
    "header in a folder of its own": (p(r("a")), {"word__parts__header1": f"<w:hdr>{p(r('KATA'), inline(PICTURE))}</w:hdr>"}, "- KATA"),
    "sign of an ordinary font": (p(r("a"), '<w:r><w:sym w:font="Segoe UI Symbol" w:char="2713"/></w:r>'), {}, "a\u2713"),
    "control with a placeholder, bound to custom XML": (p(BOUND.format("<w:showingPlcHdr/>", r("Click here"))), STORE, "KATA"),
    "empty control, bound to custom XML": (p(r("a "), BOUND.format("", "")), STORE, "a KATA"),
    "label of a form control": (p(r("a "), '<w:r><w:object><v:shape/><w:control r:id="box" w:name="CheckBox1"/></w:object></w:r>'), {
        "links": [("box", "control", "activeX/activeX1.xml")],
        "word__activeX__activeX1": '<ax:ocx><ax:ocxPr ax:name="Caption" ax:value="KATA"/></ax:ocx>'}, "a [Form control: KATA]"),
    "link that leads nowhere": (p('<w:hyperlink r:id="gone">', r("KATA"), "</w:hyperlink>") + p(r("b")), {}, "KATA\n\nb"),
    "picture that leads nowhere": (p(r("KATA "), inline(PICTURE.replace("img", "gone"))), {}, "KATA [Image unavailable in source]"),
    "picture of an old file that leads nowhere": (
        p(r("KATA "), '<w:r><w:pict><v:shape><v:imagedata r:id="gone"/></v:shape></w:pict></w:r>'), {}, "KATA [Image unavailable in source]"),
    "text box with a link": (p(r("a"), linked(BOX)), OUT, "a\n\nKATA\n\n<https://a.org/x>"),
    "arrow with a link": (p(r("a"), linked("<wps:wsp/>"), r("b")), OUT, "a <https://a.org/x> b"),
    "text box of an old file with a link": (
        p(r("a"), '<w:r><w:pict><v:shape href="https://a.org/&quot;&gt;&lt;img&gt;"><v:textbox><w:txbxContent>', p(r("KATA")), "</w:txbxContent></v:textbox></v:shape></w:pict></w:r>"),
        {}, "a\n\nKATA\n\n<https://a.org/%22%3E%3Cimg%3E>"),
    "picture of an old file in a link": (
        p(r("a"), field('HYPERLINK "https://a.org/x"', '<w:r><w:pict><v:shape href="https://a.org/x" alt="KATA"><v:imagedata r:id="img"/></v:shape></w:pict></w:r>'), r("b")),
        {}, "a<https://a.org/x>b\n\n![KATA]["),
    "picture whose link leads nowhere": (p(r("KATA "), linked(PICTURE)), {}, "KATA ![Word document image]["),
    "picture beside an empty box": (
        p(alternate(inline("<wps:wsp><wps:txbx><w:txbxContent><w:p/></w:txbxContent></wps:txbx></wps:wsp>"),
                    '<w:r><w:pict><v:shape alt="KATA map"><v:imagedata r:id="img"/></v:shape></w:pict></w:r>')), {}, "![KATA map]["),
    "logo and links in a header": (p(r("a")), {**OUT, "word__header1": f"<w:hdr>{p(linked(PICTURE, 'KATA logo'), r(' shop'))}{p(linked(BOX))}</w:hdr>"},
                                   "- ![KATA logo]["),
    "picture in a comment": (p(r("a")), {
        "word__comments": '<w:comments><w:comment w:id="0" w:author="Ann">' + p(r("see "), inline(PICTURE, describe="KATA map")) + "</w:comment></w:comments>"},
        "(Ann): see ![KATA map]["),
    "bound control with a mark of its own at the end": (
        p(BOUND.format("<w:showingPlcHdr/>", r("Click here")).replace("</w:sdtPr>", "</w:sdtPr><w:sdtEndPr/>")), STORE, "KATA"),
    "words at the lines of a diagram": (p(DIAGRAM), {
        "links": [("diagram", "diagramData", "diagrams/data1.xml")],
        "word__diagrams__data1": '<dgm:dataModel><dgm:ptLst><dgm:pt modelId="1" type="doc"/>' + "".join(
            f'<dgm:pt modelId="{number}" type="{kind}"><dgm:t>{words(text)}</dgm:t></dgm:pt>' for number, kind, text in [
                (2, "node", "Boss"), (3, "node", "KATA"), (4, "sibTrans", "then"), (5, "parTrans", "pays"), (6, "sibTrans", "1")])
        + '</dgm:ptLst><dgm:cxnLst><dgm:cxn srcId="1" destId="2" sibTransId="4"/><dgm:cxn srcId="2" destId="3" parTransId="5" sibTransId="6"/>'
        "</dgm:cxnLst></dgm:dataModel>"}, "- Boss\n  - pays\n  - KATA\n- then"),
    "part of a master document": ('<w:subDoc r:id="sub"/>', {"links": [("sub", "subDocument", "file:///C:/me/KATA.docx")]}, "[Linked file: KATA.docx]"),
}


@pytest.mark.parametrize("place", PLACES)
def test_content_of_every_place_of_a_word_file_is_kept(tmp_path, place):
    body, parts, shown = PLACES[place]
    result = convert(tmp_path, body, **parts)
    assert shown in result.markdown
    assert "Click here" not in result.markdown and not re.search("HDM(?:LIST|MATH)", result.markdown)
    assert not any("unrecognised element" in warning for warning in result.warnings)


def test_the_address_of_a_link_in_a_header_is_kept(tmp_path):
    part = f'<w:hdr>{p('<w:hyperlink r:id="to">', r("KATA"), "</w:hyperlink>")}</w:hdr>'
    assert "- KATA (https://a.org/x)" in convert(tmp_path, p(r("a")), links=[("to", "hyperlink", "https://a.org/x")], word__header1=part).markdown


def test_what_a_header_cannot_show_as_text_is_noted(tmp_path):
    result = convert(tmp_path, p(r("a")), word__header1=f'<w:hdr>{p(CHART)}<w:altChunk r:id="img"/></w:hdr>', **CHART_PARTS)
    assert "Charts and diagrams in headers and footers were left out." in result.warnings
    assert "Embedded objects such as Excel sheets were not converted." in result.warnings


def test_a_box_with_words_does_not_repeat_its_description(tmp_path):
    result = convert(tmp_path, p(r("a"), inline(BOX, describe="A box about it")) + p(BOUND.format("", r("typed"))))
    assert result.markdown.strip() == "a\n\nKATA\n\ntyped"  # and a control without its custom XML stays as it is


def test_the_picture_of_a_bound_control_is_not_written_as_text(tmp_path):
    body = p(BOUND.format("<w:showingPlcHdr/>", inline(PICTURE)).replace("<w:text/>", "<w:picture/>"))
    assert "KATA" not in convert(tmp_path, body, **STORE).markdown


def test_a_note_that_many_notes_name_is_told_once(tmp_path):
    result = convert(tmp_path, p(r("a"), note("footnote")), word__footnotes=notes("footnote", p(r("b"), note("endnote") * 300, note("endnote", 2))),
                     word__endnotes=notes("endnote", p(r("KATA")), p()))
    assert result.markdown.count("[Note:") == 1 and "[Note: KATA]" in result.markdown


def test_the_lines_of_a_header_name_a_link_once_and_load_no_picture(tmp_path):
    header = (f"<w:hdr>{p(linked(PICTURE, 'logo'), r('shop'))}{p(linked(BOX))}{p(inline(PICTURE.replace('img', 'gone')))}"
              f"{p(inline(PICTURE.replace('img', 'web'), describe='KATA far'))}</w:hdr>")
    result = convert(tmp_path, p(r("a")), links=[("to", "hyperlink", "https://a.org/x"), ("web", "image", "https://t.example/p.png")], word__header1=header,
                     word__header2=header)
    lines = result.markdown.partition("## Headers and footers\n\n")[2].partition("\n\n")[0].split("\n")
    assert re.fullmatch(r"- !\[logo\]\[hybrid-media-\w+\] https://a\.org/x shop", lines[0])
    assert lines[1:] == ["- KATA", "- https://a.org/x", r"- \[Image unavailable in source\]", "- Picture: KATA far (https://t.example/p.png)"]
    assert not any("no clear place" in warning for warning in result.warnings)


def test_a_file_that_the_text_should_hold_but_does_not_is_noted(tmp_path):
    result = convert(tmp_path, p(r("a")) + '<w:altChunk r:id="gone"/>')
    assert result.warnings == ("Embedded objects such as Excel sheets were not converted.",)


def test_a_long_chain_of_diagram_points_ends(tmp_path):
    points = "".join(f'<dgm:pt modelId="{number}"><dgm:t>{words(f"K{number}")}</dgm:t></dgm:pt>' for number in range(1, 2001))
    data = ('<dgm:dataModel><dgm:ptLst><dgm:pt modelId="0" type="doc"/>' + points + "</dgm:ptLst><dgm:cxnLst>"
            + "".join(f'<dgm:cxn srcId="{number - 1}" destId="{number}"/>' for number in range(1, 2001)) + "</dgm:cxnLst></dgm:dataModel>")
    result = convert(tmp_path, p(DIAGRAM), links=[("diagram", "diagramData", "diagrams/data1.xml")], word__diagrams__data1=data)
    assert result.markdown.rstrip().endswith("- K2000")


def test_words_of_charts_and_diagrams_in_a_workbook_are_told_once(tmp_path):
    label = ('<c:extLst><c:ext><c15:showDataLabelsRange val="1"/><c15:datalabelsRange><c15:f>H!A1</c15:f><c15:dlblRangeCache>'
             '<c:pt idx="0"><c:v>KATA</c:v></c:pt></c15:dlblRangeCache></c15:datalabelsRange></c:ext></c:extLst>')
    markdown, _ = sheets.book(tmp_path, **sheets.chart(sheets.series(label)))
    assert "5 (KATA)" in markdown and markdown.count("KATA") == 1
    diagram = ('<dgm:ptLst><dgm:pt modelId="1" type="doc"/>' + "".join(
        f'<dgm:pt modelId="{number}" type="{kind}"><dgm:t>{words(text)}</dgm:t></dgm:pt>' for number, kind, text in [(2, "node", "Boss"), (3, "sibTrans", "KATA")])
        + '</dgm:ptLst><dgm:cxnLst><dgm:cxn srcId="1" destId="2" sibTransId="3"/></dgm:cxnLst>')
    markdown, _ = sheets.book(tmp_path, **sheets.drawing(sheets.frame('<dgm:relIds r:dm="g1"/>'), ("g1", "diagramData", "../diagrams/data1.xml"), parts={
        "xl/diagrams/data1.xml": f"<dgm:dataModel {sheets.SPACES}>{diagram}</dgm:dataModel>"}))
    assert "Diagram: Boss; KATA\n" in markdown


def container(tag, text):
    return f"<w:{tag}>{text}</w:{tag}>"


def math(value, tag="m:r"):
    return f"<{tag}><m:t>{value}</m:t></{tag}>"


def part(tag, value):
    return f"<m:{tag}>{math(value)}</m:{tag}>"


@pytest.mark.parametrize(("body", "latex"), [
    (f'<m:groupChr><m:groupChrPr><m:chr m:val="\u2192"/><m:pos m:val="top"/></m:groupChrPr>{part("e", "heat")}</m:groupChr>', r"\underset{heat}{\rightarrow}"),
    (f'<m:groupChr><m:groupChrPr><m:chr m:val="\u21d4"/></m:groupChrPr>{part("e", "iff")}</m:groupChr>', "\\overset{iff}{\u21d4}"),
    (f'<m:acc><m:accPr><m:chr m:val="\u033f"/></m:accPr>{part("e", "x")}</m:acc>', r"\overline{\overline{x}}"),
    (f'<m:acc><m:accPr><m:chr m:val="\u2040"/></m:accPr>{part("e", "x")}</m:acc>', "\\overset{\u2040}{x}"),
    (f'<m:acc><m:accPr><m:chr m:val="\u0305"/></m:accPr>{part("e", "x")}</m:acc>', r"\overline{x}"),
    (f'<m:limLow>{part("e", "argmax")}{part("lim", "x")}</m:limLow>', r"\underset{x}{argmax}"),
    (f"<m:eqArr>{part('e', 'a&amp;=1')}{part('e', 'b&amp;=2')}</m:eqArr>", r"\begin{array}{c}a=1\\b=2\end{array}"),
    (container("sdt", "<w:sdtPr/>" + container("sdtContent", math("\u2260"))) + container("smartTag", math("z")), r"\ne z"),
    ('<m:r><w:rPr/><w:t>text</w:t><w:sym w:font="Symbol" w:char="F061"/></m:r><w:r><w:t>b</w:t></w:r>', "text\u03b1b"),
], ids=["words under an arrow", "words over an arrow", "double bar", "accent without a name", "bar", "limit under a word", "lined up rows",
        "control and smart tag", "text and sign of Word"])
def test_every_part_of_an_equation_is_kept(tmp_path, body, latex):
    result = convert(tmp_path, p(f"<m:oMath>{body}</m:oMath>"))
    assert result.markdown.strip() == f"${latex}$" and not result.warnings


def test_a_lost_sign_makes_an_equation_text(tmp_path):
    result = convert(tmp_path, p(f"<m:oMath>{math('x')}<m:new>{math('\u2260')}</m:new>{math('y')}</m:oMath>"))
    assert "`x\u2260y`" in result.markdown and any("LaTeX" in warning for warning in result.warnings)


def shape(content="", **properties):
    return r"{\shp{\*\shpinst" + "".join(rf"{{\sp{{\sn {name}}}{{\sv {value}}}}}" for name, value in properties.items()) + content + "}}"


RTF_PICTURE = r"{\pict{\*\picprop{\sp{\sn wzDescription}{\sv KATA logo}}}\pngblip " + png().hex() + "}"


@pytest.mark.parametrize(("body", "shown"), [
    (r"{\header\pard " + shape(gtextUNICODE="KATA") + r"\par}a\par", "- KATA"),
    (r"{\header\pard " + RTF_PICTURE + r"\par}{\headerf\pard " + RTF_PICTURE + r"\par}a\par", "- ![KATA logo](data:image/png"),
    ("a " + shape(wzDescription="KATA arrow") + r"\par", "a [Drawing not included: KATA arrow]"),
    (r"{\field{\*\fldinst DISPLAYBARCODE KATA QR}{\fldrslt }}\par", "[Field: DISPLAYBARCODE KATA QR]"),
    (r"{\field{\*\fldinst EQ \\* jc2 \\o\\ad(\\s\\up 9(KATA),Tokyo)}{\fldrslt }}\par", "Tokyo(KATA)"),
    (r"{\footer\pard {\field{\*\fldinst HYPERLINK https://a.org/x}{\fldrslt KATA}}\par}a\par", "- KATA (https://a.org/x)"),
    (r"a{\*\atnauthor Ann}\chatn{\*\annotation {\field{\*\fldinst HYPERLINK https://a.org/x}{\fldrslt KATA}}\par}\par", "KATA (https://a.org/x)"),
    (r"{\mmath{\*\moMath{\mphant{\mphantPr{\mshow 0}}{\me{\mr KATA}}}}}\par", r"$\phantom{KATA}$"),
], ids=["watermark", "logo", "description of an arrow", "bar code", "reading above words", "link in a footer", "link in a comment", "phantom"])
def test_content_of_every_place_of_an_rtf_file_is_kept(tmp_path, body, shown):
    markdown = convert_rtf(tmp_path, body).markdown
    assert shown in markdown and markdown.count("KATA") == 1


OLD_BOX = r"{\*\do\dptxbx{\dptxbxtext\pard KATA\par}}"
OBJECT = r"{\object\objemb{\*\objclass Word.Document.8}{\*\objdata 0105}{\result PLACE}}"


@pytest.mark.parametrize(("body", "expected", "noted"), [
    (r"a {\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}}{\shprslt" + OLD_BOX + r"}}\par", "a\n\nKATA", False),
    (r"a {\shp{\*\shpinst{\shptxt\pard KATA\par}}{\shprslt" + OLD_BOX + r"}}\par", "a\n\nKATA", False),
    ("a " + shape(r"{\shptxt\pard KATA\par}", pihlShape=r"{\*\hl{\hlloc }{\hlsrc https://a.org/x}{\hlfr tip}}") + r"\par", "a\n\nKATA\n\n<https://a.org/x>", False),
    ("a " + shape(pihlShape=r"{\*\hl{\hlsrc javascript:KATA}}") + r"\par", "a", False),
    ("a " + OBJECT.replace("PLACE", "KATA") + r"\par", "a KATA", True),
    ("a " + OBJECT.replace("PLACE", "") + r"\par", "a [Embedded object: Word.Document.8]", True),
    ("a " + OBJECT.replace("PLACE", "KATA").replace("Word.Document.8", "Equation.3") + r"\par", "a KATA", False),
], ids=["words only in the copy for old programs", "words in both copies", "link of a box", "unsafe link", "object with its look", "object without a look",
        "formula with its look"])
def test_shapes_and_objects_of_an_rtf_file(tmp_path, body, expected, noted):
    result = convert_rtf(tmp_path, body)
    assert result.markdown == expected
    assert ("Embedded objects such as Excel sheets were not converted." in result.warnings) == noted


def test_a_logo_and_an_empty_field_of_a_doc_file_are_kept(tmp_path):
    blip = struct.pack("<HHI", 0x6E0 << 4, 0xF01E, 17 + len(png())) + bytes(17) + png()
    data = b"\0" * 16 + struct.pack("<IHH60x", 68 + len(blip), 68, 0x64) + blip
    formula = [("\x13", SPECIAL), " EQ \\f(KATA,2) ", ("\x14", SPECIAL), ("\x15", SPECIAL), "\r"]
    result = convert_doc(tmp_path, word(formula, data=data, stories={"headers": ["\r" * 6, ("\1", SPECIAL + location(16)), "\r"]},
                                        tables={11: plc((0, 1, 2, 3, 4, 5, 6, 6, 8, 8, 8, 8, 8, 8))}))
    assert result.markdown.startswith("[Field: EQ \\f(KATA,2)]") and "- ![Word document image](data:image/png" in result.markdown


def test_the_description_of_an_arrow_of_a_doc_file_is_kept(tmp_path):
    drawing = record(0xF002, record(0xF003, art(properties=[(0x0381, "KATA arrow")])))
    result = convert_doc(tmp_path, word(["a ", ("\x08", SPECIAL), "\r"], tables={40: plc((2, 3), [struct.pack("<I22x", 1)]), 50: drawing}))
    assert result.markdown == "a [Drawing not included: KATA arrow]"


def test_a_file_of_word_on_the_web_inside_another_file_is_known():
    package = BytesIO()
    with ZipFile(package, "w") as archive:
        archive.writestr("word/document2.xml", "")
    assert _package_suffix(package.getvalue()) == ".docx"
