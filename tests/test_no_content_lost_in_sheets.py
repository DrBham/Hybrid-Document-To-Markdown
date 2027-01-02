"""Every place of a workbook that can hold words, one marker word in each: no marker may be lost without a note."""
from io import BytesIO
import re
from struct import pack
from zipfile import ZIP_DEFLATED, ZipFile

from PIL import Image
import pytest
from test_legacy_excel import art, bof, number, rec, save, text
from test_legacy_excel import workbook as old_workbook

from document_converter.converters.cell_format import format_number
from document_converter.converters.text_data_converter import guess_delimiter
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter

OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006"
OPEN = "http://schemas.openxmlformats.org"
MS = "http://schemas.microsoft.com/office"
CHART = f"{OPEN}/drawingml/2006/chart"
DIAGRAM = f"{OPEN}/drawingml/2006/diagram"
SPACES = " ".join(f'xmlns:{name}="{uri}"' for name, uri in {
    "r": f"{OFFICE}/relationships", "m": f"{OFFICE}/math", "mc": f"{OPEN}/markup-compatibility/2006", "a": f"{OPEN}/drawingml/2006/main",
    "xdr": f"{OPEN}/drawingml/2006/spreadsheetDrawing", "cdr": f"{OPEN}/drawingml/2006/chartDrawing", "c": CHART, "dgm": DIAGRAM,
    "c15": f"{MS}/drawing/2012/chart", "a14": f"{MS}/drawing/2010/main", "x14": f"{MS}/spreadsheetml/2009/9/main", "xm": f"{MS}/excel/2006/main",
    "v": "urn:schemas-microsoft-com:vml", "o": "urn:schemas-microsoft-com:office:office", "x": "urn:schemas-microsoft-com:office:excel",
    "rich": f"{MS}/spreadsheetml/2017/richdata"}.items())
MAIN = f'xmlns="{OPEN}/spreadsheetml/2006/main" {SPACES}'
FIVE = '<row r="1"><c r="A1"><v>5</v></c></row>'


def relations(*entries):
    return f'<Relationships xmlns="{OPEN}/package/2006/relationships">' + "".join(
        f'<Relationship Id="{name}" Type="{kind if "/" in kind else f"{OFFICE}/relationships/{kind}"}" Target="{target}"'
        + (' TargetMode="External"' if ":" in target else "") + "/>" for name, kind, target in entries) + "</Relationships>"


def shown(path):
    """What a reader of the result sees, without the escapes: (text, notes)."""
    result = ConverterRouter(options=ConversionOptions(pdf_mode="images", metadata_mode="omit")).convert(path)
    return result.markdown.replace("\\", ""), " ".join(result.warnings)


def book(tmp_path, rows=FIVE, after="", related=(), parts=(), names="", linked=(), strings=(), kind="worksheet"):
    """A workbook with one sheet, written part by part; ``related`` and ``linked`` are the relations of the sheet and of the workbook."""
    root = kind.rsplit("/", 1)[-1] if kind != f"{MS}/2006/relationships/xlMacrosheet" else "worksheet"
    files = {
        "[Content_Types].xml": f'<Types xmlns="{OPEN}/package/2006/content-types"/>',
        "_rels/.rels": relations(("rId1", "officeDocument", "xl/workbook.xml")),
        "xl/workbook.xml": f'<workbook {MAIN}><sheets><sheet name="S" sheetId="1" r:id="s1"/></sheets>{names}</workbook>',
        "xl/_rels/workbook.xml.rels": relations(("s1", kind, "worksheets/sheet1.xml"), ("t1", "sharedStrings", "sharedStrings.xml"), *linked),
        "xl/sharedStrings.xml": f"<sst {MAIN}>{''.join(strings)}</sst>",
        "xl/worksheets/sheet1.xml": f"<{root} {MAIN}>{'' if root == 'chartsheet' else f'<sheetData>{rows}</sheetData>'}{after}</{root}>",
        "xl/worksheets/_rels/sheet1.xml.rels": relations(*related), **dict(parts)}
    path = tmp_path / "book.xlsx"
    with ZipFile(path, "w", ZIP_DEFLATED) as archive:
        for name, content in files.items():
            archive.writestr(name, content)
    return shown(path)


def picture():
    data = BytesIO()
    Image.new("RGB", (30, 30), "red").save(data, "PNG")
    return data.getvalue()


def lines(*texts):
    return "".join("<a:p>" + "".join(run if run[0] == "<" else f"<a:r><a:t>{run}</a:t></a:r>" for run in line) + "</a:p>" for line in texts)


def shape(content="", inside="", look="", **attributes):
    given = "".join(f' {name}="{value}"' for name, value in {"id": 7, "name": "Shape 1", **attributes}.items())
    return (f"<xdr:sp><xdr:nvSpPr><xdr:cNvPr{given}>{inside}</xdr:cNvPr></xdr:nvSpPr><xdr:spPr>{look}</xdr:spPr>"
            + (f"<xdr:txBody>{content}</xdr:txBody>" if content else "") + "</xdr:sp>")


def anchor(content, row=3):
    return f"<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:row>{row}</xdr:row></xdr:from>{content}</xdr:twoCellAnchor>"


def versions(choice, fallback=""):
    return f'<mc:AlternateContent><mc:Choice Requires="a14">{choice}</mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>'


def drawing(content, *linked, parts=(), after="", related=()):
    return {"after": after + '<drawing r:id="d1"/>', "related": (("d1", "drawing", "../drawings/drawing1.xml"), *related), "parts": {
        "xl/drawings/drawing1.xml": f"<xdr:wsDr {SPACES}>{content}</xdr:wsDr>", "xl/drawings/_rels/drawing1.xml.rels": relations(*linked),
        "xl/media/image1.png": picture(), **dict(parts)}}


def frame(content, alt=""):
    return anchor(f'<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="4" name="Chart 1" descr="{alt}"/></xdr:nvGraphicFramePr>'
                  f"<a:graphic><a:graphicData>{content}</a:graphicData></a:graphic></xdr:graphicFrame>")


def series(inside="", cells="S!$A$1"):
    return (f"<c:ser><c:tx><c:v>Units</c:v></c:tx>{inside}<c:val><c:numRef><c:f>{cells}</c:f><c:numCache>"
            '<c:pt idx="0"><c:v>5</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>')


def chart(plot, title="", alt="", drawn=""):
    return drawing(frame('<c:chart r:id="c1"/>', alt), ("c1", "chart", "../charts/chart1.xml"), parts={
        "xl/charts/chart1.xml": f'<c:chartSpace {SPACES}><c:chart>{title}<c:plotArea>{plot}</c:plotArea></c:chart><c:userShapes r:id="u1"/></c:chartSpace>',
        "xl/charts/_rels/chart1.xml.rels": relations(("u1", "chartUserShapes", "../drawings/drawing2.xml")),
        "xl/drawings/drawing2.xml": f"<c:userShapes {SPACES}><cdr:relSizeAnchor><cdr:sp><cdr:txBody>{drawn}</cdr:txBody></cdr:sp></cdr:relSizeAnchor></c:userShapes>"})


def old_drawing(kind, content="", more=""):
    return {"related": (("v1", "vmlDrawing", "../drawings/vmlDrawing1.vml"),), "parts": {"xl/drawings/vmlDrawing1.vml": (
        f'<xml {SPACES}><v:shape id="_x0000_s1025"><v:textbox><div><font>{content}</font></div></v:textbox><x:ClientData ObjectType="{kind}">'
        f"<x:Anchor>1, 0, 3, 0, 4, 0, 5, 0</x:Anchor>{more}</x:ClientData></v:shape></xml>")}}


def control(properties, row=3, number=1025, look=""):
    """A form control as Excel 2010 writes it: its anchor stands in a choice between versions."""
    return drawing(versions(anchor(shape(id=number, hidden=1).replace("<xdr:cNvPr", f"<xdr:cNvPr {look}"), row)), after=f'<controls><control shapeId="{number}" r:id="f1"/></controls>',
                   related=(("f1", "ctrlProp", "../ctrlProps/ctrlProp1.xml"),),
                   parts={"xl/ctrlProps/ctrlProp1.xml": f'<formControlPr xmlns="{MS}/spreadsheetml/2009/9/main" {properties}</formControlPr>'})


def rich_value(keys, *values):
    """A cell that shows a data type or a picture of the web; the file has #VALUE! there."""
    return {"rows": '<row r="1"><c r="A1" t="e" vm="1"><v>#VALUE!</v></c></row>', "parts": {
        "xl/metadata.xml": f'<metadata {MAIN}><futureMetadata name="XLRICHVALUE"><bk><extLst><ext><rich:rvb i="0"/></ext></extLst></bk></futureMetadata>'
                           '<valueMetadata><bk><rc t="1" v="0"/></bk></valueMetadata></metadata>',
        "xl/richData/rdrichvalue.xml": f"<rich:rvData {SPACES}><rich:rv s=\"0\">{''.join(f'<rich:v>{value}</rich:v>' for value in values)}</rich:rv></rich:rvData>",
        "xl/richData/rdrichvaluestructure.xml": f"<rich:rvStructures {SPACES}><rich:s>{''.join(f'<rich:k n={chr(34)}{key}{chr(34)}/>' for key in keys)}</rich:s></rich:rvStructures>"}}


FILE = {"names": '<externalReferences><externalReference r:id="x1"/></externalReferences>', "linked": (("x1", "externalLink", "externalLinks/externalLink1.xml"),),
        "parts": {"xl/externalLinks/_rels/externalLink1.xml.rels": relations(("rId1", "externalLinkPath", "file:///C:/Data/KATA%201.xlsx"))}}
MESSAGES = 'showInputMessage="1" showErrorMessage="1" promptTitle="KATA1" prompt="KATA2" errorTitle="KATA3" error="KATA4"'
EQUATION = "<m:f><m:num><m:r><m:t>KATA1</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f>"
FILLED = '<a:blipFill><a:blip r:embed="p1"/><a:stretch/></a:blipFill>'
PLACES = {
    "phonetic guide that the cell shows": ({"strings": ["<si><t>東京</t><rPh><t>KATA1</t></rPh></si>"],
                                            "rows": '<row r="1"><c r="A1" t="s" ph="1"><v>0</v></c></row>'}, "東京(KATA1)"),
    "text of a data type": (rich_value(("%cvi", "_DisplayString"), 7, "KATA1"), "\nKATA1\n"),
    "picture of the web in a cell": (rich_value(("WebImageIdentifier", "Text"), 0, "KATA1"), "[Picture not included: KATA1]"),
    "name of a linked workbook": ({**FILE, "rows": '<row r="1"><c r="A1"><f>[1]Mei!A1+\'[1]It\'\'s\'!B2+[1]!Rate&amp;"[1]x!"</f><v>5</v></c></row>'},
                                  "`='[KATA 1.xlsx]Mei'!A1+'[KATA 1.xlsx]It''s'!B2+'KATA 1.xlsx'!Rate&\"[1]x!\"`"),
    "a column named by a number is no linked workbook": ({**FILE, "rows": '<row r="1"><c r="A1"><f>SUM(T[1])*S!A2</f><v>5</v></c></row>'}, "`=SUM(T[1])*S!A2`"),
    "input cells of a data table": ({"rows": '<row r="1"><c r="A1"><f t="dataTable" ref="A1:A3" dt2D="1" dtr="1" r1="H7" r2="J9"/><v>5</v></c></row>'}, "{=TABLE(H7,J9)}"),
    "input cell of a data table in a column": ({"rows": '<row r="1"><c r="A1"><f t="dataTable" ref="A1:A3" r1="H7"/><v>5</v></c></row>'}, "{=TABLE(,H7)}"),
    "messages of a cell": ({"after": f'<dataValidations><dataValidation type="whole" {MESSAGES} sqref="B2 C3"/></dataValidations>'},
                           "- B2, C3: KATA1: KATA2\n- B2, C3: on a wrong value: KATA3: KATA4\n"),
    "meaning of a name in choices": ({"after": '<dataValidations><dataValidation type="list" sqref="B2"><formula1>Cities</formula1></dataValidation></dataValidations>',
                                      "names": '<definedNames><definedName name="Cities">KATA1!$A$1</definedName></definedNames>'}, "- Cities: `=KATA1!$A$1`"),
    "scenario": ({"after": '<scenarios><scenario name="KATA1" user="KATA2" comment="KATA3"><inputCells r="A1" val="KATA4"/></scenario></scenarios>'},
                 "- KATA1 (KATA2): A1 = KATA4; KATA3"),
    "screen tip of a link": ({"after": '<hyperlinks><hyperlink ref="A1" r:id="l1" tooltip="KATA1"/></hyperlinks>',
                              "related": (("l1", "hyperlink", "https://a.example/"),)}, "- A1 (screen tip): KATA1"),
    "description of a table": ({"related": (("t1", "table", "../tables/table1.xml"),), "parts": {
        "xl/tables/table1.xml": f'<table {MAIN} ref="A1:A2"><extLst><ext><x14:table altText="KATA1" altTextSummary="KATA2"/></ext></extLst></table>'}}, "- A1:A2: KATA1: KATA2"),
    "title of a slicer": ({"related": (("t1", f"{MS}/2007/relationships/slicer", "../slicers/slicer1.xml"),), "parts": {
        "xl/slicers/slicer1.xml": '<slicers><slicer name="a" caption="KATA1"/></slicers>'}}, "Slicers:\n- KATA1"),
    "broken line in a shape": (drawing(anchor(shape(lines(["KATA1", "<a:br/>", "KATA2"], ["KATA3"])))), "- B4: KATA1 KATA2 KATA3"),
    "equation in a shape": (drawing(anchor(versions(shape(lines(["Area ", f"<a14:m><m:oMath>{EQUATION}</m:oMath></a14:m>", " here"])), shape(lines(["KATA1/2"]))))),
                            "- B4: Area $frac{KATA1}{2}$ here\n"),
    "alternative texts": (drawing(anchor(shape(descr="KATA1")) + anchor(shape(lines(["Go"]), descr="KATA2", title="KATA3")) + anchor(
        '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="2" name="G" descr="KATA4"/></xdr:nvGrpSpPr></xdr:grpSp>') + anchor(
        '<xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="3" name="C" descr="KATA5"/></xdr:nvCxnSpPr></xdr:cxnSp>')),
        "- B4: Shape: KATA1\n- B4: Go (alternative text: KATA3: KATA2)\n- B4: Shape: KATA4\n- B4: Shape: KATA5"),
    "links of shapes": (drawing(anchor(shape(lines(["Go"]), '<a:hlinkClick r:id="l1"/>')) + anchor(shape(lines(["Back"]), '<a:hlinkClick r:id="l2"/>'), 5),
                                ("l1", "hyperlink", "https://kata1.example/"), ("l2", "hyperlink", "#KATA2!A1")),
                        "- B4: [https://kata1.example/](<https://kata1.example/>)\n- B6: KATA2!A1\n"),
    "a link that would run code": (drawing(anchor(shape(inside='<a:hlinkClick r:id="l1"/>')), ("l1", "hyperlink", "javascript:KATA1")), "- B4: javascript:KATA1\n"),
    "picture that fills a shape": (drawing(anchor(shape(look=FILLED, descr="KATA1")), ("p1", "image", "../media/image1.png")), "Image anchored at B4:\n\n![S — B4: KATA1]"),
    "SmartArt": (drawing(frame('<dgm:relIds r:dm="g1"/>', "KATA3"), ("g1", "diagramData", "../diagrams/data1.xml"), parts={"xl/diagrams/data1.xml": (
        f'<dgm:dataModel {SPACES}><dgm:ptLst><dgm:pt modelId="1"><dgm:t>{lines(["KA", "TA1"])}</dgm:t></dgm:pt><dgm:pt modelId="2" type="sibTrans"><dgm:t>'
        f"{lines(['KATA2'])}</dgm:t></dgm:pt></dgm:ptLst></dgm:dataModel>")}), "Diagram: KATA1; KATA2; alternative text: KATA3"),
    "words of a chart": (chart(f"<c:scatterChart>{series('<c:trendline><c:name>KATA3</c:name></c:trendline>')}</c:scatterChart><c:valAx><c:dispUnits>"
                               '<c:builtInUnit val="tenMillions"/><c:dispUnitsLbl/></c:dispUnits></c:valAx>', f"<c:title><c:tx><c:rich>{lines(['KATA1'], ['KATA2'])}</c:rich></c:tx></c:title>",
                               "KATA5", lines(["KATA4"])), "KATA1 KATA2; Units; KATA3; Ten millions; KATA4; alternative text: KATA5 (data: `S!$A$1`)"),
    "numbers typed into a chart": (chart(f'<c:barChart>{series()}<c:ser><c:tx><c:v>Goal</c:v></c:tx><c:val><c:numLit><c:pt idx="0"><c:v>7731</c:v></c:pt></c:numLit></c:val>'
                                         "</c:ser></c:barChart>"), "| 1 | 5 | 7731 |"),
    "labels of a chart from hidden cells": (chart(series("<c:extLst><c:ext><c15:datalabelsRange><c15:f>H!A1</c15:f><c15:dlblRangeCache>"
                                                         '<c:pt idx="0"><c:v>KATA1</c:v></c:pt></c15:dlblRangeCache></c15:datalabelsRange></c:ext></c:extLst>')), "Units; KATA1 (data:"),
    "title of a series from two cells": (chart(series().replace("<c:v>Units</c:v>", '<c:strRef><c:strCache><c:pt idx="0"><c:v>KATA1</c:v></c:pt>'
                                                                '<c:pt idx="1"><c:v>KATA2</c:v></c:pt></c:strCache></c:strRef>')), "KATA1 KATA2 (data:"),
    "check box beside its row": (control('objectType="CheckBox" checked="Checked">'), "- B4: ☑"),
    "drop-down on the sheet": (control('objectType="Drop" sel="2"><itemLst><item val="KATA1"/><item val="KATA2"/></itemLst>'), "- B4: Choices: KATA1, KATA2 (chosen: KATA2)"),
    "drop-down with choices from cells": ({**control('objectType="Drop" sel="1" fmlaRange="$A$1:$A$9">'), "rows": '<row r="1"><c r="A1" t="str"><v>KATA1</v></c></row>'},
                                          "- B4: Choices: $A$1:$A$9 (chosen: KATA1)"),
    "alternative text of a drop-down": (control('objectType="Drop" sel="9" fmlaRange="$A$1:$A$2">', look='descr="KATA1"'),
                                        "- B4: Choices: $A$1:$A$2 (chosen: number 9) (alternative text: KATA1)\n"),
    "newer error": (rich_value(("errorType", "subType"), 8, 0), "\n#SPILL!\n"),
    "button of Excel 2007": (old_drawing("Button", "KATA1"), "- B4: KATA1"),
    "lines of an old group box": (old_drawing("GBox", "KATA1<br>KATA2"), "- B4: KATA1 KATA2"),
    "file of a linked object": ({**FILE, "after": '<oleObjects><oleObject progId="Word.Document.12" link="[1]!\'\'\'\'" shapeId="1025"/></oleObjects>'},
                                "[Linked file: KATA 1.xlsx]"),
    "check box of Excel 2007": (old_drawing("Checkbox", "KATA1", "<x:Checked>1</x:Checked>"), "- B4: ☑ KATA1"),
    "label of a dialog sheet": ({**old_drawing("Label", "KATA1"), "kind": "dialogsheet"}, "- B4: KATA1"),
    "texts of a chart sheet": ({**drawing(anchor(shape(lines(["KATA1"]))), after="<headerFooter><oddFooter>&amp;CKATA2</oddFooter></headerFooter>"), "kind": "chartsheet"},
                               "Chart sheet\n\nText boxes:\n- B4: KATA1\n\nHeader and footer:\n- Footer: KATA2"),
}


@pytest.mark.parametrize("place", PLACES)
def test_a_place_of_a_workbook(tmp_path, place):
    parts, expected = PLACES[place]
    markdown, _ = book(tmp_path, **parts)
    assert expected in markdown


def test_a_phonetic_guide_that_excel_hides_stays_out(tmp_path):
    parts, _ = PLACES["phonetic guide that the cell shows"]
    markdown, _ = book(tmp_path, **{**parts, "rows": '<row r="1"><c r="A1" t="s"><v>0</v></c></row>'})
    assert "東京" in markdown and "KATA1" not in markdown


def test_a_row_with_a_shown_guide_does_not_show_the_others(tmp_path):
    parts, _ = PLACES["phonetic guide that the cell shows"]
    markdown, _ = book(tmp_path, **{**parts, "rows": '<row r="1" ph="1"><c r="A1" t="s"><v>0</v></c></row>'})
    assert "東京" in markdown and "KATA1" not in markdown


def test_no_folder_and_no_server_is_named(tmp_path):
    path, server = r"C:\Users\rina\KATA1.png", r"\\srv01\share\KATA2.xlsx"
    markdown, _ = book(tmp_path, **drawing(
        anchor(shape(descr=path)) + anchor(shape(lines(["Go"]), '<a:hlinkClick r:id="l1"/>', descr=server)) + frame('<c:chart r:id="c1"/>', path),
        ("l1", "hyperlink", "file:///" + server), ("c1", "chart", "../charts/chart1.xml"), parts={"xl/charts/chart1.xml": f"<c:chartSpace {SPACES}/>"},
        after=f'<hyperlinks><hyperlink ref="A1" r:id="l1" tooltip="file:///{server} - Click"/></hyperlinks>', related=(("l1", "hyperlink", "file:///C:/Users/rina/KATA3%201.xlsx"),)))
    old, _ = shown(save(tmp_path / "book.xls", old_workbook([("S", 0, number(0, 0, 5.0) + rec(0xEC, old_shape(
        4, 2, pack("<HI", 0x8381, 2 * len(path) + 2) + (path + "\0").encode("utf-16-le"))) + old_object(2))])))
    for text in (markdown, old):
        assert "KATA1.png" in text and not re.search("rina|srv01|share|C:", text)
    assert "- B4: KATA2.xlsx\n" in markdown and "- A1: KATA3 1.xlsx\n- A1 (screen tip): KATA2.xlsx - Click\n" in markdown


def test_descriptions_that_a_program_wrote_stay_out(tmp_path):
    made = drawing(frame('<c:chart r:id="c1"/>', "Chart, bar chart Description automatically generated") + anchor(shape(title="Drawing")) + anchor(
        '<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="5" name="Chart 1" title="Chart"/></xdr:nvGraphicFramePr>'
        '<a:graphic><c:chart r:id="c1"/></a:graphic></xdr:graphicFrame>') + anchor(
        '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="6" name="image1.png" title="Image"/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="p1"/></xdr:blipFill></xdr:pic>'),
        ("p1", "image", "../media/image1.png"), ("c1", "chart", "../charts/chart1.xml"), parts={
            "xl/charts/chart1.xml": f"<c:chartSpace {SPACES}><c:barChart>{series()}</c:barChart></c:chartSpace>"})
    markdown, _ = book(tmp_path, **made)
    assert "alternative text" not in markdown and "Shape:" not in markdown and "![S — B4][" in markdown and markdown.count("B4: Units (data") == 2


def test_a_chart_of_visible_cells_shows_no_table_and_no_field_names(tmp_path):
    one = '<c:numLit><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit>'
    label = ('<c:dLbls><c:dLbl><c:tx><c:rich><a:p><a:fld type="CELLRANGE"><a:t>[CELLRANGE]</a:t></a:fld><a:r><a:t>; </a:t></a:r>'
             '<a:fld type="VALUE"><a:t>[VALUE]</a:t></a:fld></a:p></c:rich></c:tx></c:dLbl></c:dLbls>')
    markdown, _ = book(tmp_path, **chart(f"<c:bubbleChart>{series(f'{label}<c:errBars><c:plus>{one}</c:plus></c:errBars><c:bubbleSize>{one}</c:bubbleSize>')}</c:bubbleChart>"))
    assert "B4: Units (data: `S!$A$1`)\n" in markdown and "| Units |" not in markdown


def diagram(points, links=""):
    return drawing(frame('<dgm:relIds r:dm="g1"/>') + anchor(shape(lines(["KATA9"]))), ("g1", "diagramData", "../diagrams/data1.xml"), parts={
        "xl/diagrams/data1.xml": f"<dgm:dataModel {SPACES}><dgm:ptLst>" + "".join(
            f'<dgm:pt modelId="{number}" type="{kind}"><dgm:t>{lines([text])}</dgm:t></dgm:pt>' for number, kind, text in points)
        + f'</dgm:ptLst><dgm:cxnLst>{"".join(links)}</dgm:cxnLst></dgm:dataModel>'})


def link(source, target, order=0, arrow=0):
    return f'<dgm:cxn srcId="{source}" destId="{target}" srcOrd="{order}" sibTransId="{arrow}"/>'


def test_the_arrows_of_smartart_are_told_once(tmp_path):
    points = [(0, "doc", " "), (1, "node", "One"), (2, "node", "Two"), (3, "node", "One"), (11, "sibTrans", "then"), (12, "sibTrans", "2")]
    markdown, _ = book(tmp_path, **diagram(points, [link(0, 1, 0, 11), link(0, 2, 1, 12), link(0, 3, 2)]))
    assert "Diagram: One; then; Two; One\n" in markdown


def test_a_damaged_part_of_a_drawing_costs_only_itself(tmp_path):
    deep = "<m:rad><m:e>" * 3000 + "</m:e></m:rad>" * 3000
    for number, parts in enumerate((
            diagram([(0, "doc", " "), *((number, "node", f"N{number}") for number in range(1, 1500))], [link(number, number + 1) for number in range(1499)]),
            drawing(anchor(shape(lines(["Area ", f"<a14:m><m:oMath>{deep}</m:oMath></a14:m>"]))) + anchor(shape(lines(["KATA9"])))),
            drawing(anchor(shape(lines(["x"]))).replace("<xdr:col>1<", "<xdr:col>999999999999<") + anchor(shape(lines(["KATA9"])), "x")),
            drawing(frame('<c:chart r:id="c1"/>') + anchor(shape(lines(["KATA9"]))), ("c1", "chart", "../charts/chart1.xml"), parts={"xl/charts/chart1.xml": "<c"}))):
        markdown, notes = book(tmp_path, **parts)
        assert "KATA9" in markdown and ("damaged" in notes) == (number == 3)
        assert number or "N1499" in markdown
    old = old_drawing("Button", "KATA9")
    old["parts"] = {name: text.replace("1, 0, 3,", f"1, 0, {'9' * 5000},") for name, text in old["parts"].items()}
    assert "KATA9" in book(tmp_path, **old)[0]


def test_one_rule_for_many_cells_is_one_line(tmp_path):
    rules = "".join(f'<dataValidation type="list" {MESSAGES} sqref="C{row}"><formula1>"Yes,No"</formula1></dataValidation>' for row in range(2, 500))
    markdown, _ = book(tmp_path, after=f"<dataValidations>{rules}</dataValidations>")
    assert "Choices:\n- C2:C499: Yes, No\n\nInput messages:\n- C2:C499: KATA1: KATA2\n- C2:C499: on a wrong value: KATA3: KATA4\n" in markdown


@pytest.mark.parametrize("source", ["#REF!", "Lists!#REF!"])
def test_choices_whose_cells_were_deleted_are_not_listed(tmp_path, source):
    markdown, _ = book(tmp_path, after=f'<dataValidations><dataValidation type="list" sqref="C2"><formula1>{source}</formula1></dataValidation></dataValidations>')
    assert "Choices" not in markdown and "#REF!" not in markdown


def test_one_chart_in_many_places_is_read_once(tmp_path, monkeypatch):
    from document_converter.converters import docx_structure
    read, rows = [], docx_structure.chart_rows
    monkeypatch.setattr(docx_structure, "chart_rows", lambda root: read.append(1) or rows(root))
    parts = chart(f'<c:barChart>{series(cells="H!A1")}</c:barChart>')
    parts["parts"]["xl/drawings/drawing1.xml"] = f"<xdr:wsDr {SPACES}>{frame('<c:chart r:id=%sc1%s/>' % (chr(34), chr(34))) * 30}</xdr:wsDr>"
    markdown, _ = book(tmp_path, **parts)
    assert markdown.count("| 1 | 5 |") == 30 and len(read) == 1


def test_rare_separators_need_the_same_cells_in_every_row():
    assert guess_delimiter("a^b^c\n1^2^3\n4^5, x^6\n") == ("^", True) and guess_delimiter("a~b~c\n1~2~3\n") == ("~", True)
    for text in ("10~20\n30~40\n", "a^b^c\n1^2\n", "x^2+y^2\n", "f,g\na,x^2+y^2\nb,x^2+y^2\n"):
        assert guess_delimiter(text) == (",", True)


def test_a_chinese_clock_shows_the_half_of_the_day():
    assert format_number("0.75", '上午/下午h"時"mm"分"') == "下午6時00分" and format_number("0.25", "h:mm am/pm") == "6:00 AM"


def test_a_comment_in_a_hidden_row_is_counted(tmp_path):
    comments = f'<comments {MAIN}><commentList><comment ref="A4"><text><t>KATA1</t></text></comment></commentList></comments>'
    _, notes = book(tmp_path, FIVE + '<row r="4" hidden="1"/>', related=(("n1", "comments", "../comments1.xml"),), parts={"xl/comments1.xml": comments})
    assert "Hidden rows or columns skipped in worksheet: S (1 row)" in notes


def test_the_words_of_common_places_stand_as_before(tmp_path):
    markdown, notes = book(tmp_path, '<row r="1"><c r="A1" t="inlineStr"><is><r><t>KA</t></r><r><t>TA1</t></r></is></c><c r="B1" t="b"><f>KATA2()</f><v>1</v></c></row>',
                           '<headerFooter differentFirst="1"><oddHeader>KATA3</oddHeader><evenFooter>KATA4</evenFooter><firstHeader>KATA5</firstHeader></headerFooter>')
    assert set(re.findall(r"KATA\d", markdown)) == {f"KATA{number}" for number in range(1, 6)} and not notes


def test_no_place_becomes_live_html(tmp_path):
    bad = "&lt;img src=x&gt;"
    related = (("d1", "drawing", "../drawings/drawing1.xml"), ("t1", "table", "../tables/table1.xml"), ("t2", "slicer", "../slicers/slicer1.xml"))
    given = drawing(anchor(shape(lines([bad]), '<a:hlinkClick r:id="l1"/>', descr=bad + "x")), ("l1", "hyperlink", f"file:{bad}"))
    path = tmp_path / "book.xlsx"
    book(tmp_path, '<row r="1"><c r="A1" t="str"><f>[1]a!A1</f><v>5</v></c></row>',
         f'<scenarios><scenario name="{bad}" user="{bad}" comment="{bad}"><inputCells r="{bad}" val="{bad}"/></scenario></scenarios><dataValidations>'
         f'<dataValidation type="list" showInputMessage="1" prompt="{bad}" promptTitle="{bad}" sqref="{bad}"><formula1>"{bad}"</formula1></dataValidation>'
         f'</dataValidations><hyperlinks><hyperlink ref="A1" location="{bad}" tooltip="{bad}x"/></hyperlinks><drawing r:id="d1"/>', related, {
             **given["parts"], "xl/slicers/slicer1.xml": f'<slicers><slicer caption="{bad}"/></slicers>',
             "xl/tables/table1.xml": f'<table {MAIN} ref="{bad}"><extLst><ext><x14:table altText="{bad}"/></ext></extLst></table>',
             "xl/externalLinks/_rels/externalLink1.xml.rels": relations(("rId1", "externalLinkPath", f"file:{bad}"))}, FILE["names"], FILE["linked"])
    markdown = ConverterRouter(options=ConversionOptions(metadata_mode="omit")).convert(path).markdown
    assert markdown.count("<img") > 14 and not re.search(r"(?<!\\)<img", re.sub("`[^`]*`", "", markdown))


def old_shape(row, column, options=b""):
    return art(0xF004, art(0xF00B, options, 1 << 4 | 3) + art(0xF010, pack("<9H", 0, column, 0, row, 0, 0, 0, 0, 0)) + art(0xF011, b""), 15)


def old_object(kind, *parts):
    return rec(0x5D, pack("<HHHHH", 0x15, 18, kind, kind, 0) + bytes(12) + b"".join(parts))


def old_box(value):
    return rec(0x1B6, pack("<HH6xHH4x", 0, 0, len(value), 0)) + rec(0x3C, b"\0" + value.encode())


def old_validation(flags, texts, tokens):
    return rec(0x1BE, pack("<I", flags) + b"".join(map(text, texts)) + pack("<HH", len(tokens), 0) + tokens + pack("<HH", 0, 0) + pack("<5H", 1, 1, 2, 1, 1))


def old_name(name, tokens, flags=0):
    return rec(0x18, pack("<HBBHHH4x", flags, 0, len(name), len(tokens), 0, 0) + b"\0" + name.encode() + tokens)


def old_list(chosen, look=0):
    tokens = b"\x25" + pack("<4H", 0, 1, 0, 0)
    formula = pack("<HI", len(tokens), 0) + tokens + b"\0"
    return old_object(20, pack("<HHH", 0x13, 0x1FEE, len(formula)) + formula + pack("<4H", 2, chosen, look << 8, 0))


NAME = b"\x23" + pack("<HH", 1, 0)
LABEL = rec(0x1025) + rec(0x1033) + rec(0x100D, b"\0\0" + text("KATA1", 1)) + rec(0x1027, pack("<HHH", 4, 0, 0)) + rec(0x1034)
SERIES = rec(0x1003) + rec(0x1033) + rec(0x100D, b"\0\0" + text("KATA1", 1)) + rec(0x1051, bytes([1, 1, 0, 0, 0, 0, 0, 0])) + rec(0x1034)
LINK = (bytes(16) + pack("<II", 2, 0xB) + b"\xe0\xc9\xea\x79" + bytes(12) + pack("<I", 52) + "http://example.com/KATA1\0\0".encode("utf-16-le")
        + pack("<I", 6) + "KATA2\0".encode("utf-16-le"))
OLD_PLACES = {
    "choices": (old_validation(0xC0083, ["KATA1", "KATA3", "KATA2", "\0"], b"\x17" + text("KATA4\0KATA5", 1)), b"",
                "Choices:\n- B2:B3: KATA4, KATA5\n\nInput messages:\n- B2:B3: KATA1: KATA2\n- B2:B3: on a wrong value: KATA3\n"),
    "message without choices": (old_validation(0x40001, ["\0", "\0", "KATA1", "\0"], b""), b"", "Input messages:\n- B2:B3: KATA1\n"),
    "meaning of a name": (rec(6, pack("<HHHd6xH", 0, 1, 0, 5.0, len(NAME)) + NAME), old_name("Rate", b"\x1e" + pack("<H", 7731)), "- Rate: `=7731`"),
    "state of a check box": (rec(0xEC, old_shape(4, 2)) + old_object(11, pack("<HH4H", 0x12, 8, 1, 0, 0, 0)) + old_box("KATA1"), b"", "- C5: ☑ KATA1"),
    "state of an option": (rec(0xEC, old_shape(4, 2)) + old_object(12, pack("<HH4H", 0x12, 8, 0, 0, 0, 0)), b"", "- C5: ☐"),
    "drop-down on the sheet": (number(1, 0, 7.25) + rec(0xEC, old_shape(4, 2)) + old_list(2), b"", "- C5: Choices: $A$1:$A$2 (chosen: 7.25)\n"),
    "screen tip of a link": (rec(0x1B8, bytes(24) + pack("<II", 2, 8) + pack("<I", 5) + "S!A2\0".encode("utf-16-le"))
                             + rec(0x800, pack("<5H", 0x800, 0, 0, 0, 0) + "KATA1\0".encode("utf-16-le")), b"", "- A1 (screen tip): KATA1"),
    "alternative text of a shape": (rec(0xEC, old_shape(4, 2, pack("<HI", 0x8381, 12) + "KATA1\0".encode("utf-16-le"))) + old_object(2), b"", "- C5: Shape: KATA1"),
    "numbers that only the chart has": (rec(0xEC, old_shape(4, 2)) + old_object(5) + bof(0x20) + SERIES + rec(0x1065, b"\2\0") + rec(0x204, pack("<HHH", 1, 0, 0) + text("KATA2"))
                                        + rec(0x1065, b"\1\0") + number(0, 0, 7.5) + number(1, 0, 8.0) + rec(0x0A), b"",
                                        "Chart anchored at C5: KATA1\n\n| Category | KATA1 |\n| --- | --- |\n| 1 | 7.5 |\n| KATA2 | 8 |\n"),
    "link of a shape": (rec(0xEC, old_shape(4, 2, pack("<HI", 0xC382, len(LINK)) + LINK)) + old_object(2), b"", "Links:\n- C5: [http://example.com/KATA1#KATA2](<http"),
    "picture of a header": (rec(0x866, bytes(12) + b"\1\0" + old_shape(0, 0, pack("<HI", 0x4104, 1))), rec(0x866, bytes(12) + b"\2\0" + art(
        0xF000, art(0xF001, art(0xF007, bytes(36) + art(0xF01E, bytes(17) + picture(), 0x6E00)), 15), 15)), "image1.png](data:image/png;base64,"),
    "background of a sheet": (rec(0xE9, pack("<HHIIHHHH", 9, 1, 28, 12, 2, 2, 1, 24) + bytes(16)), b"", "image1.png](data:image/png;base64,"),
    "typed label and text box of a chart": (rec(0xEC, old_shape(4, 2)) + old_object(5) + bof(0x20) + LABEL + old_object(6) + old_box("KATA2") + rec(0x0A), b"",
                                            "Chart anchored at C5: KATA1; KATA2"),
}


@pytest.mark.parametrize("place", OLD_PLACES)
def test_a_place_of_an_xls(tmp_path, place):
    records, extra, expected = OLD_PLACES[place]
    markdown, _ = shown(save(tmp_path / "book.xls", old_workbook([("S", 0, number(0, 0, 5.0) + records)], extra=extra)))
    assert expected in markdown


def test_the_arrow_of_a_filter_is_no_drop_down(tmp_path):
    markdown, _ = shown(save(tmp_path / "book.xls", old_workbook([("S", 0, number(0, 0, 5.0) + rec(0xEC, old_shape(4, 2)) + old_list(2, 3))])))
    assert "Choices" not in markdown


def test_the_header_of_an_old_chart_sheet(tmp_path):
    stream = old_workbook([("C", 0, rec(0x14, text("&CKATA1")) + rec(0x15, text("&LKATA2")))]).replace(bof(0x10), bof(0x20))
    markdown, _ = shown(save(tmp_path / "book.xls", stream))
    assert "KATA1" in markdown and "KATA2" in markdown


def test_the_numbers_of_charts_have_a_limit(tmp_path):
    records = (rec(0xEC, old_shape(4, 2)) + old_object(5) + bof(0x20) + SERIES * 150 + rec(0x1065, b"\1\0")
               + b"".join(number(1000, column, 7.5) for column in range(150)) + rec(0x0A))
    markdown, notes = shown(save(tmp_path / "book.xls", old_workbook([("S", 0, number(0, 0, 5.0) + records)])))
    assert "than the app allows" in notes and "1,000 rows and 100 columns" in notes and markdown.count("\n| ") == 3  # empty rows are left out


def test_names_and_choices_of_an_xml_spreadsheet(tmp_path):
    path = tmp_path / "book.xls"
    path.write_text(
        '<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet" '
        'xmlns:x="urn:schemas-microsoft-com:office:excel"><Names>'
        '<NamedRange ss:Name="Rate" ss:RefersTo="=KATA1!R1C2"/></Names><Worksheet ss:Name="S"><Table><Row><Cell ss:Formula="=Rate*2" ss:HRef="#S!A2" x:HRefScreenTip="KATA7"><Data ss:Type="Number">5</Data></Cell>'
        '</Row></Table><DataValidation xmlns="urn:schemas-microsoft-com:office:excel"><Range>R2C1:R3C1</Range><Type>List</Type><CellRangeList/><Value>&quot;KATA2,KATA3&quot;</Value>'
        "<InputTitle>KATA4</InputTitle><InputMessage>KATA5</InputMessage><ErrorMessage>KATA6</ErrorMessage></DataValidation></Worksheet></Workbook>", "utf-8")
    markdown, _ = shown(path)
    assert "- A1 (screen tip): KATA7" in markdown and "- Rate: `=KATA1!$B$1`" in markdown and "- A2:A3: KATA2, KATA3\n" in markdown
    assert "- A2:A3: KATA4: KATA5\n- A2:A3: on a wrong value: KATA6\n" in markdown
