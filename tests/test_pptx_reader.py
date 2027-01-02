"""Slide structure: lists, tables, charts, diagrams, order and hidden content."""
from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches

from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter

A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'


def convert(deck, path, **options):
    deck.save(path)
    return ConverterRouter(options=ConversionOptions(**options)).convert(path)


def new_slide(deck, layout=6, title=None):
    slide = deck.slides.add_slide(deck.slide_layouts[layout])
    if title:
        slide.shapes.title.text = title
    return slide


def textbox(slide, *lines, top=1, left=1):
    frame = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(3), Inches(1)).text_frame
    frame.text = "\n".join(lines)
    return frame


def test_superscript_text_is_escaped_inside_its_tag(tmp_path):
    deck = Presentation()
    run = textbox(new_slide(deck), "a<b").paragraphs[0].runs[0]
    run.font._rPr.set("baseline", "30000")
    assert "<sup>a&lt;b</sup>" in convert(deck, tmp_path / "sup.pptx").markdown


def test_body_text_becomes_nested_bullets_and_keeps_formatting(tmp_path):
    deck = Presentation()
    slide = new_slide(deck, 1, "Agenda\vtoday")
    frame = slide.placeholders[1].text_frame
    frame.text = "Sales\nAsia\nCosts"
    frame.paragraphs[1].level = 1
    last = frame.paragraphs[2]
    last.add_run().text = " up"
    last.runs[1].font.bold = True
    markdown = convert(deck, tmp_path / "bullets.pptx").markdown
    assert "# Agenda today\n\n- Sales\n  - Asia\n- Costs **up**" in markdown


def test_automatic_numbers_and_letters_are_written(tmp_path):
    deck = Presentation()
    slide = new_slide(deck)
    for top, kind in ((1, 'type="arabicPeriod" startAt="3"'), (3, 'type="alphaLcParenR"')):
        for paragraph in textbox(slide, "first", "second", top=top).paragraphs:
            paragraph._p.get_or_add_pPr().append(parse_xml(f"<a:buAutoNum {A} {kind}/>"))
    markdown = convert(deck, tmp_path / "numbers.pptx").markdown
    assert "3. first\n4. second" in markdown
    assert "- a) first\n- b) second" in markdown


def test_merged_cells_keep_their_span(tmp_path):
    deck = Presentation()
    table = new_slide(deck).shapes.add_table(2, 2, Inches(1), Inches(1), Inches(4), Inches(1)).table
    table.cell(0, 0).text, table.cell(1, 0).text, table.cell(1, 1).text = "Top", "L", "R"
    table.cell(0, 0).merge(table.cell(0, 1))
    markdown = convert(deck, tmp_path / "merged.pptx").markdown
    assert '<td colspan="2">Top</td></tr>\n<tr><td>L</td><td>R</td></tr>' in markdown


def test_charts_become_tables(tmp_path):
    deck = Presentation()
    slide = new_slide(deck)
    bars = CategoryChartData()
    bars.categories = ["Jan", "Feb"]
    bars.add_series("Sales", (1.5, None))
    slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, 0, 0, Inches(3), Inches(2), bars)
    points = XyChartData()
    points.add_series("S").add_data_point(1, 2)
    slide.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, 0, Inches(3), Inches(3), Inches(2), points)
    markdown = convert(deck, tmp_path / "charts.pptx").markdown
    assert "| Category | Sales |\n| --- | --- |\n| Jan | 1.5 |\n| Feb |  |" in markdown
    assert "| Series | X | Y |\n| --- | --- | --- |\n| S | 1 | 2 |" in markdown


def test_smartart_becomes_nested_bullets(tmp_path):
    from pptx.opc.package import Part
    from pptx.opc.packuri import PackURI
    deck = Presentation()
    slide = new_slide(deck)
    names = f'{A} xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"'
    points = "".join(f'<dgm:pt modelId="{key}"><dgm:t><a:p><a:r><a:t>{text}</a:t></a:r></a:p></dgm:t></dgm:pt>'
                     for key, text in ((2, "Detail"), (1, "Main")))
    links = '<dgm:cxn srcId="0" destId="1" srcOrd="0"/><dgm:cxn srcId="1" destId="2" srcOrd="0"/>'
    data = (f'<dgm:dataModel {names}><dgm:ptLst><dgm:pt modelId="0" type="doc"/>{points}</dgm:ptLst>'
            f"<dgm:cxnLst>{links}</dgm:cxnLst></dgm:dataModel>")
    part = Part(PackURI("/ppt/diagrams/data1.xml"), "application/xml", deck.part.package, data.encode())
    relation = slide.part.relate_to(part, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData")
    frame = slide.shapes.add_table(1, 1, 0, 0, Inches(1), Inches(1))._element
    graphic = frame.find(f".//{qn('a:graphicData')}")
    graphic.remove(graphic[0])
    graphic.append(parse_xml(f'<dgm:relIds {names} r:dm="{relation}" '
                             'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>'))
    assert "- Main\n  - Detail" in convert(deck, tmp_path / "smartart.pptx").markdown


def test_comparison_columns_and_neighbouring_boxes_read_in_order(tmp_path):
    deck = Presentation()
    slide = new_slide(deck, 4, "Compare")
    for index, value in ((1, "Before"), (2, "Slow"), (3, "After"), (4, "Fast")):
        slide.placeholders[index].text = value
    boxes = new_slide(deck)
    textbox(boxes, "right", top=1, left=5)
    textbox(boxes, "left", top=1.02, left=1)
    markdown = convert(deck, tmp_path / "order.pptx").markdown
    positions = [markdown.index(value) for value in ("Before", "Slow", "After", "Fast", "left", "right")]
    assert positions == sorted(positions)


def test_hidden_shapes_and_slides_stay_out(tmp_path):
    deck = Presentation()
    slide = new_slide(deck)
    textbox(slide, "SECRET BOX")
    slide.shapes[0]._element.nvSpPr.cNvPr.set("hidden", "1")
    hidden = new_slide(deck, 5, "SECRET SLIDE")
    hidden.notes_slide.notes_text_frame.text = "SECRET NOTE"
    hidden._element.set("show", "0")
    result = convert(deck, tmp_path / "hidden.pptx", metadata_mode="embedded")
    assert "SECRET" not in result.markdown
    assert "Hidden slides were skipped: 2" in result.warnings and "Hidden slide objects were skipped." in result.warnings
    shown = convert(deck, tmp_path / "shown.pptx", include_hidden=True).markdown
    assert all(value in shown for value in ("SECRET BOX", "SECRET SLIDE", "SECRET NOTE"))


def test_footers_are_listed_once_at_the_end(tmp_path):
    deck = Presentation()
    for number in range(2):
        slide = new_slide(deck, 5, f"Slide {number}")
        slide.shapes._spTree.append(parse_xml(
            f'<p:sp {A} xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:nvSpPr>'
            '<p:cNvPr id="90" name="Footer"/><p:cNvSpPr/><p:nvPr><p:ph type="ftr" sz="quarter" idx="11"/></p:nvPr></p:nvSpPr><p:spPr/>'
            "<p:txBody><a:bodyPr/><a:p><a:r><a:t>Company 2025</a:t></a:r></a:p></p:txBody></p:sp>"))
    result = convert(deck, tmp_path / "footer.pptx")
    assert result.markdown.count("- Company 2025") == 1
    assert result.markdown.index("Slide 1") < result.markdown.index("- Company 2025")
    assert any("footers" in warning for warning in result.warnings)


def test_equation_in_compatibility_wrapper_becomes_latex(tmp_path):
    deck = Presentation()
    slide = new_slide(deck)
    paragraph = textbox(slide, "Let ").paragraphs[0]._p
    paragraph.append(parse_xml(
        '<a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"'
        ' xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:oMath><m:r><m:t>a&lt;b</m:t></m:r></m:oMath></a14:m>'))
    shape = slide.shapes[0]._element
    wrapper = parse_xml('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
                        '<mc:Choice Requires="a14"/><mc:Fallback/></mc:AlternateContent>')
    shape.getparent().replace(shape, wrapper)
    wrapper[0].append(shape)
    assert r"Let $a\lt b$" in convert(deck, tmp_path / "math.pptx").markdown


def test_monospaced_text_box_is_a_code_block(tmp_path):
    deck = Presentation()
    for paragraph in textbox(new_slide(deck), "def f(x):", "    return x*2").paragraphs:
        paragraph.runs[0].font.name = "Consolas"
    assert "```\ndef f(x):\n    return x*2\n```" in convert(deck, tmp_path / "code.pptx").markdown


def test_slide_comments_name_author_and_slide(tmp_path):
    from pptx.opc.package import Part
    from pptx.opc.packuri import PackURI
    deck = Presentation()
    slide = new_slide(deck, 5, "Plan")
    names = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
    base = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
    for owner, name, kind, body in (
        (deck.part, "commentAuthors", "commentAuthors", f'<p:cmAuthorLst {names}><p:cmAuthor id="0" name="Rina"/></p:cmAuthorLst>'),
        (slide.part, "comments/comment1", "comments", f'<p:cmLst {names}><p:cm authorId="0"><p:text>Check this</p:text></p:cm></p:cmLst>'),
    ):
        owner.relate_to(Part(PackURI(f"/ppt/{name}.xml"), "application/xml", deck.part.package, body.encode()), base + kind)
    assert "- Slide 1 (Rina): Check this" in convert(deck, tmp_path / "comments.pptx").markdown


def test_symbols_and_mixed_emphasis_read_as_one_phrase(tmp_path):
    deck = Presentation()
    paragraph = textbox(new_slide(deck), "").paragraphs[0]
    for words, italic in (("Mass \uf0b3 ", False), ("m", True), (" and up", False)):
        run = paragraph.add_run()
        run.text, run.font.bold, run.font.italic = words, True, italic
    assert "**Mass ≥ *m* and up**" in convert(deck, tmp_path / "phrase.pptx").markdown


def test_a_chart_shown_on_two_slides_is_named_on_the_second(tmp_path):
    from copy import deepcopy
    from pptx.opc.constants import RELATIONSHIP_TYPE
    deck = Presentation()
    values = CategoryChartData()
    values.categories = ["Jan", "Feb"]
    values.add_series("Sales", (3, 4))
    first = new_slide(deck).shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, 0, 0, Inches(3), Inches(2), values)
    second, copy = new_slide(deck), deepcopy(first._element)
    copy.find(".//" + qn("c:chart")).set(qn("r:id"), second.part.relate_to(first.chart.part, RELATIONSHIP_TYPE.CHART))
    second.shapes._spTree.append(copy)
    markdown = convert(deck, tmp_path / "twice.pptx").markdown
    assert markdown.count("| Jan | 3 |") == 1
    assert "[Same chart as before]" in markdown.split("Slide number: 2")[1]


def test_a_shape_name_that_google_slides_made_up_is_no_description(tmp_path):
    from PIL import Image
    Image.new("RGB", (4, 4)).save(tmp_path / "dot.png")
    deck = Presentation()
    new_slide(deck).shapes.add_picture(str(tmp_path / "dot.png"), 0, 0).name = "Google Shape;23;p7"
    shape = deck.slides[0].shapes[-1]
    del shape._element.nvPicPr.cNvPr.attrib["descr"]  # python-pptx puts the file name there
    assert "![Picture](" in convert(deck, tmp_path / "google.pptx").markdown.replace("][", "](")
