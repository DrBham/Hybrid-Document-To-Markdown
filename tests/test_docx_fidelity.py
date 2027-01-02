"""Q6-C P0: Word equations, table headers, and numbering labels."""
import re

import pytest
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

from document_converter.core.router import ConverterRouter

MATH_NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'


def convert(document, path):
    document.save(path)
    return ConverterRouter().convert(path)


def add_math(paragraph, body, display=False):
    xml = f"<m:oMath {MATH_NS}>{body}</m:oMath>"
    if display:
        xml = f"<m:oMathPara {MATH_NS}>{xml}</m:oMathPara>"
    paragraph._p.append(parse_xml(xml))


def text(value):
    return f"<m:r><m:t>{value}</m:t></m:r>"


def test_inline_and_display_equations_become_latex(tmp_path):
    document = Document()
    paragraph = document.add_paragraph("Area ")
    # n-ary without m:chr is an integral by default.
    add_math(paragraph, "<m:nary><m:naryPr><m:limLoc m:val=\"subSup\"/></m:naryPr>"
                        f"<m:sub>{text('0')}</m:sub><m:sup>{text('t')}</m:sup><m:e>{text('x')}</m:e></m:nary>")
    paragraph.add_run(" (1)")
    add_math(document.add_paragraph(), f"<m:f><m:num>{text('a')}</m:num><m:den>{text('b')}</m:den></m:f>", display=True)
    result = convert(document, tmp_path / "math.docx")
    assert re.search(r"Area \$\\int_\{0\}\^\{t\}x\$ \(1\)", result.markdown)
    assert "$$\\frac{a}{b}$$" in result.markdown
    assert "HDMMATH" not in result.markdown


def part(tag, value):
    return f"<m:{tag}>{text(value)}</m:{tag}>"


INSERTED = '<w:ins xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:id="1" w:author="a">'


@pytest.mark.parametrize(("body", "latex"), [
    (f"<m:sPre>{part('sub', '6')}{part('sup', '14')}{part('e', 'C')}</m:sPre>", "{}_{6}^{14}C"),
    (f"<m:borderBox>{part('e', 'x=2')}</m:borderBox>", r"\boxed{x=2}"),
    (f"<m:phant>{part('e', 'x')}</m:phant>", "x"),
    (f'<m:phant><m:phantPr><m:show m:val="0"/></m:phantPr>{part("e", "x")}</m:phant>', r"\phantom{x}"),
    (f"<m:d>{part('e', 'A')}{part('e', 'B')}</m:d>", r"\left(A|B\right)"),
    (f'<m:d><m:dPr><m:sepChr m:val=","/></m:dPr>{part("e", "a")}{part("e", "b")}{part("e", "c")}</m:d>', r"\left(a,b,c\right)"),
    ("<m:r><m:t>a</m:t><m:t>b</m:t></m:r>", "ab"),
    (f"{INSERTED}{text('n')}</w:ins>{INSERTED.replace('w:ins', 'w:del')}{text('o')}</w:del>", "n"),
], ids=["scripts before", "box", "phantom shown", "phantom hidden", "bar in brackets", "commas in brackets", "two texts", "tracked change"])
def test_no_part_of_an_equation_is_lost(tmp_path, body, latex):
    document = Document()
    add_math(document.add_paragraph("Is "), text("y=") + body)
    result = convert(document, tmp_path / "parts.docx")
    assert f"$y={latex}$" in result.markdown and not any("LaTeX" in warning for warning in result.warnings)


def test_an_equation_with_an_unknown_part_becomes_text(tmp_path):
    document = Document()
    add_math(document.add_paragraph(), f"{text('x=')}<m:new><m:e>{text('17')}</m:e></m:new>")
    result = convert(document, tmp_path / "unknown.docx")
    assert "`x=17`" in result.markdown and any("LaTeX" in warning for warning in result.warnings)


def test_unconvertible_equation_keeps_plain_text(tmp_path, monkeypatch):
    from document_converter.converters import docx_structure

    def fail(node):
        raise ValueError("unsupported")

    monkeypatch.setattr(docx_structure, "_equation_to_latex", fail)
    document = Document()
    add_math(document.add_paragraph(), text("x+1"))
    result = convert(document, tmp_path / "fallback.docx")
    assert "`x+1`" in result.markdown
    assert any("LaTeX" in warning for warning in result.warnings)


def test_simple_table_uses_first_row_as_header(tmp_path):
    document = Document()
    table = document.add_table(rows=3, cols=2)
    for row, values in zip(table.rows, [("Name", "Score"), ("Ada", "00123"), ("Lin", "")]):
        for cell, value in zip(row.cells, values):
            cell.text = value
    table.cell(0, 0).paragraphs[0].runs[0].bold = True
    result = convert(document, tmp_path / "table.docx")
    lines = [line for line in result.markdown.splitlines() if line.startswith("|")]
    assert lines[0].replace(" ", "") == "|Name|Score|"
    assert set(lines[1].replace("|", "").replace(" ", "")) == {"-"}
    assert lines[2].replace(" ", "") == "|Ada|00123|"
    assert len(lines) == 4


def add_numbering(document, abstract_id, levels, num_id, start_override=None):
    numbering = document.part.numbering_part.element
    lvls = "".join(
        f'<w:lvl w:ilvl="{index}"><w:start w:val="{start}"/><w:numFmt w:val="{fmt}"/>'
        f'<w:lvlText w:val="{label}"/></w:lvl>'
        for index, (fmt, label, start) in enumerate(levels)
    )
    numbering.insert(0, parse_xml(f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{abstract_id}">{lvls}</w:abstractNum>'))
    override = ""
    if start_override is not None:
        override = f'<w:lvlOverride w:ilvl="0"><w:startOverride w:val="{start_override}"/></w:lvlOverride>'
    numbering.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="{num_id}"><w:abstractNumId w:val="{abstract_id}"/>{override}</w:num>'))


def numbered(document, value, num_id, level=0):
    paragraph = document.add_paragraph(value)
    paragraph._p.get_or_add_pPr().append(parse_xml(
        f'<w:numPr {nsdecls("w")}><w:ilvl w:val="{level}"/><w:numId w:val="{num_id}"/></w:numPr>'))
    return paragraph


def test_numbering_keeps_source_labels(tmp_path):
    document = Document()
    add_numbering(document, 90, [("decimal", "%1.", 1), ("decimal", "%1.%2.", 1), ("decimal", "%1.%2.%3.", 1)], 901)
    add_numbering(document, 91, [("lowerLetter", "%1.", 1)], 911)
    add_numbering(document, 91, [("lowerLetter", "%1.", 1)], 912, start_override=1)
    add_numbering(document, 92, [("decimal", "[%1]", 1)], 921)
    numbered(document, "Intro", 901)
    numbered(document, "Method", 901)
    numbered(document, "Design", 901, 1)
    numbered(document, "Detail", 901, 2)
    numbered(document, "Sample", 901, 1)
    numbered(document, "First point", 911)
    numbered(document, "Second point", 911)
    document.add_paragraph("Body text")
    numbered(document, "Restarted", 912)
    numbered(document, "Ref one", 921)
    numbered(document, "Ref two", 921)
    result = convert(document, tmp_path / "numbering.docx")
    markdown = result.markdown
    for expected in ["1. Intro", "2. Method", "2.1. Design", "2.1.1. Detail", "2.2. Sample",
                     "a. First point", "b. Second point", "a. Restarted", "[1] Ref one", "[2] Ref two"]:
        assert re.search(rf"^\s*(- )?{re.escape(expected)}$", markdown, re.M), expected
    assert "HDMLIST" not in markdown
    assert markdown.index("Intro") < markdown.index("Detail") < markdown.index("Body text") < markdown.index("Ref two")


def test_numbers_of_deeper_levels_are_those_of_word(tmp_path):
    document = Document()
    decimals = [("decimal", "%1.", 1), ("decimal", "%1.%2", 1), ("decimal", "%1.%2.%3", 1)]
    for abstract_id in (90, 91):
        add_numbering(document, abstract_id, decimals, abstract_id * 10)
    # A list with a start of its own that begins on the second level
    add_numbering(document, 92, decimals, 920, start_override=3)
    numbering = document.part.numbering_part.element
    # A list that changes its first level and leaves out where that one starts
    numbering.append(parse_xml(
        f'<w:num {nsdecls("w")} w:numId="930"><w:abstractNumId w:val="91"/><w:lvlOverride w:ilvl="0"><w:lvl w:ilvl="0">'
        '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1)"/></w:lvl></w:lvlOverride></w:num>'))
    for value, num_id, level in (("Minutes", 920, 1), ("Budget", 920, 0), ("Scope", 930, 1), ("Alpha", 900, 0),
                                 ("Beta", 900, 2), ("Gamma", 900, 2), ("Delta", 900, 1)):
        numbered(document, value, num_id, level)
    markdown = convert(document, tmp_path / "levels.docx").markdown
    labels = dict(reversed(line.strip().removeprefix("- ").split(" ", 1)) for line in markdown.split("\n") if line.strip())
    assert labels == {"Minutes": "1.1", "Budget": "3.", "Scope": "1.1", "Alpha": "1.", "Beta": "1.1.1", "Gamma": "1.1.2",
                      "Delta": "1.2"}


def test_a_space_at_the_start_of_a_link_stands_before_it(tmp_path):
    document = Document()
    paragraph = document.add_paragraph("See the")
    link_id = document.part.relate_to("https://example.org/a", RT.HYPERLINK, is_external=True)
    paragraph._p.append(parse_xml(
        f'<w:hyperlink {nsdecls("w", "r")} r:id="{link_id}"><w:r><w:t xml:space="preserve"> handbook</w:t></w:r></w:hyperlink>'))
    assert "See the [handbook](https://example.org/a)" in convert(document, tmp_path / "link.docx").markdown


def test_bullets_nest_under_numbered_items(tmp_path):
    document = Document()
    add_numbering(document, 93, [("decimal", "%1.", 1), ("bullet", "•", 1)], 931)
    numbered(document, "Parent", 931)
    numbered(document, "Child one", 931, 1)
    numbered(document, "Child two", 931, 1)
    numbered(document, "Next parent", 931)
    markdown = convert(document, tmp_path / "bullets.docx").markdown
    assert "1. Parent\n   - Child one\n   - Child two\n2. Next parent" in markdown


def test_style_linked_numbering_is_labelled(tmp_path):
    document = Document()
    add_numbering(document, 94, [("upperRoman", "%1.", 1)], 941)
    style = document.styles.add_style("Numbered Heading", 1)
    style.element.get_or_add_pPr().append(parse_xml(
        f'<w:numPr {nsdecls("w")}><w:numId w:val="941"/></w:numPr>'))
    for value in ("Scope", "Results"):
        document.add_paragraph(value, style="Numbered Heading")
    markdown = convert(document, tmp_path / "styled.docx").markdown
    assert "I. Scope" in markdown and "II. Results" in markdown


# --- Q6-C P1: headings, run spacing, formatting overrides, alt text, columns ---


def bold_paragraph(document, value, style=None):
    paragraph = document.add_paragraph(style=style)
    paragraph.add_run(value).bold = True
    return paragraph


def test_headings_without_word_heading_styles(tmp_path):
    document = Document()
    document.add_paragraph("Study Title", style="Title")
    add_numbering(document, 95, [("decimal", "%1.", 1), ("decimal", "%1.%2.", 1)], 951)
    numbered(document, "", 951).add_run("INTRODUCTION").bold = True
    document.add_paragraph("Body.")
    numbered(document, "", 951, 1).add_run("Data Sources").bold = True
    bold_paragraph(document, "REFERENCES")
    numbered(document, "", 951).add_run("Ordinary bold item").bold = True
    bold_paragraph(document, "THIS LONG BOLD UPPERCASE NOTICE KEEPS GOING FOR MORE THAN EIGHT WORDS")
    outline = document.add_paragraph("Appendix overview")
    outline._p.get_or_add_pPr().append(parse_xml(f'<w:outlineLvl {nsdecls("w")} w:val="1"/>'))
    result = convert(document, tmp_path / "headings.docx")
    markdown = result.markdown
    for line in ["# Study Title", "## 1. INTRODUCTION", "### 1.1. Data Sources", "## REFERENCES", "## Appendix overview"]:
        assert re.search(rf"^{re.escape(line)}$", markdown, re.M), line
    assert re.search(r"^2\. \*\*Ordinary bold item\*\*$", markdown, re.M)
    assert not re.search(r"^#+ THIS LONG", markdown, re.M)
    assert not any("HDMHeading" in warning for warning in result.warnings)


def test_whitespace_runs_keep_words_apart(tmp_path):
    document = Document()
    paragraph = document.add_paragraph("Before ")
    for value in ("Sample", " ", "Figure"):
        paragraph.add_run(value).bold = True
    markdown = convert(document, tmp_path / "spacing.docx").markdown
    assert "SampleFigure" not in markdown
    assert re.search(r"\*\*Sample\*\* ?\*\*Figure\*\*|\*\*Sample Figure\*\*", markdown)


def test_direct_bold_off_overrides_strong_style(tmp_path):
    document = Document()
    paragraph = document.add_paragraph()
    plain = paragraph.add_run("Author, A. ")
    plain.style = "Strong"
    plain.bold = False
    paragraph.add_run("Title").bold = True
    markdown = convert(document, tmp_path / "strong.docx").markdown
    assert "Author, A. **Title**" in markdown


def png_bytes(width, height):
    from io import BytesIO
    from PIL import Image
    buffer = BytesIO()
    Image.new("RGB", (width, height), (40, 120, 200)).save(buffer, "PNG")
    return buffer.getvalue()


def picture(document, path, descr=None):
    document.add_picture(str(path))
    properties = document.paragraphs[-1]._p.xpath(".//wp:docPr")[0]
    if descr is None:
        properties.attrib.pop("descr", None)
    else:
        properties.set("descr", descr)


def alt_texts(markdown):
    return re.findall(r"!\[([^\]]*)\]", markdown)


def test_image_alt_text_uses_nearest_caption(tmp_path):
    image = tmp_path / "pixel.png"
    image.write_bytes(png_bytes(8, 8))
    document = Document()
    picture(document, image, "㿷᛿॰")
    document.add_paragraph("Figure 2: Network map")
    document.add_paragraph("Unrelated body text.")
    picture(document, image, "Sales chart")
    document.add_paragraph("Body text only.")
    picture(document, image, "")
    document.add_paragraph("No caption here.")
    alts = alt_texts(convert(document, tmp_path / "alt.docx").markdown)
    assert alts[:3] == ["Figure 2: Network map", "Sales chart", "Word document image"]


def test_two_column_docx_keeps_order_and_full_resolution_image(tmp_path):
    import base64
    original = png_bytes(2400, 1600)
    image = tmp_path / "large.png"
    image.write_bytes(original)
    document = Document()
    document.add_paragraph("Column one start")
    picture(document, image)
    document.add_paragraph("Figure 1. Large chart")
    document.add_paragraph("Column one end")
    document.add_paragraph("Column two start")
    document.add_paragraph("Column two end")
    columns = document.sections[0]._sectPr
    columns.append(parse_xml(f'<w:cols {nsdecls("w")} w:num="2" w:space="720"/>'))
    markdown = convert(document, tmp_path / "columns.docx").markdown
    order = ["Column one start", "Figure 1. Large chart", "Column one end", "Column two start", "Column two end"]
    positions = [markdown.index(value) for value in order]
    assert positions == sorted(positions)
    payloads = re.findall(r"data:image/png;base64,([A-Za-z0-9+/=]+)", markdown)
    assert [base64.b64decode(payload) for payload in payloads] == [original]


def test_simple_fields_ruby_and_skipped_parts_are_not_silent(tmp_path):
    document = Document()
    document.sections[0].header.paragraphs[0].text = "Header text"
    paragraph = document.add_paragraph("File: ")
    paragraph._p.append(parse_xml(
        f'<w:fldSimple {nsdecls("w")} w:instr=" FILENAME "><w:r><w:t>report.docx</w:t></w:r></w:fldSimple>'))
    ruby = document.add_paragraph()
    ruby._p.append(parse_xml(
        f'<w:r {nsdecls("w")}><w:ruby><w:rt><w:r><w:t>とうきょう</w:t></w:r></w:rt>'
        '<w:rubyBase><w:r><w:t>東京</w:t></w:r></w:rubyBase></w:ruby></w:r>'))
    result = convert(document, tmp_path / "fields.docx")
    assert "File: report.docx" in result.markdown
    assert "東京(とうきょう)" in result.markdown
    assert any("headers and footers" in warning for warning in result.warnings)


# --- Structure of ordinary documents ---


def w_xml(body):
    """Parse one WordprocessingML element with the namespaces the tests need."""
    names = nsdecls("w", "r") + ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"' \
        ' xmlns:v="urn:schemas-microsoft-com:vml" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"' \
        ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"' \
        ' xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"' \
        ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
    return parse_xml(re.sub(r"^<([\w:]+)", lambda match: f"<{match.group(1)} {names}", body))


def field(paragraph, code, shown):
    for part in ('<w:fldChar w:fldCharType="begin"/>', f'<w:instrText xml:space="preserve"> {code} </w:instrText>',
                 '<w:fldChar w:fldCharType="separate"/>', f"<w:t>{shown}</w:t>", '<w:fldChar w:fldCharType="end"/>'):
        paragraph._p.append(w_xml(f"<w:r>{part}</w:r>"))


def link(document, paragraph, url, shown):
    relation = document.part.relate_to(
        url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    shown = shown.replace("<", "&lt;")
    paragraph._p.append(w_xml(f'<w:hyperlink r:id="{relation}"><w:r><w:t>{shown}</w:t></w:r></w:hyperlink>'))


def test_link_fields_drop_word_switches(tmp_path):
    document = Document()
    field(document.add_paragraph(), 'HYPERLINK "https://example.com/a" \\o "Tip text" \\t "_blank"', "Site")
    field(document.add_paragraph(), 'HYPERLINK "https://example.com/b" \\l "part"', "Part")
    field(document.add_paragraph(), 'HYPERLINK "mailto:a@example.com"', "Write to us")
    markdown = convert(document, tmp_path / "links.docx").markdown
    assert markdown.splitlines()[::2] == [
        "[Site](https://example.com/a)", "[Part](https://example.com/b#part)", "[Write to us](mailto:a@example.com)"]


def test_link_field_in_superscript_keeps_its_address(tmp_path):
    document = Document()
    paragraph = document.add_paragraph("Found in 2008")
    field(paragraph, 'HYPERLINK "https://example.org/a"', "note 1")
    for run in paragraph.runs[1:]:
        run.font.superscript = True
    markdown = convert(document, tmp_path / "super.docx").markdown
    assert markdown.strip() == "Found in 2008<sup>[note 1](https://example.org/a)</sup>"


def test_links_cannot_inject_html_or_unsafe_schemes(tmp_path):
    document = Document()
    hostile = "http://x/><script>alert(1)</script>"
    link(document, document.add_paragraph(), hostile, hostile)
    link(document, document.add_paragraph(), "https://example.com/plain", "https://example.com/plain")
    table = document.add_table(rows=1, cols=2)
    link(document, table.cell(0, 0).merge(table.cell(0, 1)).paragraphs[0], "javascript:alert(2)", "click")
    result = convert(document, tmp_path / "unsafe.docx")
    assert not re.search(r"(?<!\\)<script", result.markdown)
    assert "<https://example.com/plain>" in result.markdown
    assert "javascript:" not in result.markdown and "click" in result.markdown
    assert "Unsupported link scheme removed." in result.warnings


def test_emphasis_renders_next_to_letters_and_spaces(tmp_path):
    document = Document()
    for parts in ((("Name: ", True), ("Rina", False)), (("Name:", True), ("Rina", False)), (("bold", True), ("ly", False))):
        paragraph = document.add_paragraph()
        for value, bold in parts:
            paragraph.add_run(value).bold = bold
    script = document.add_paragraph("x")
    script.add_run("m").bold = True
    power = script.add_run("2")
    power.bold = power.font.superscript = True
    script.add_run("y")
    markdown = convert(document, tmp_path / "bold.docx").markdown
    assert markdown.splitlines()[::2] == [
        "**Name:** Rina", "<strong>Name:</strong>Rina", "**bold**ly", "x<strong>m<sup>2</sup></strong>y"]


def test_table_cells_keep_pipes_paragraphs_and_equations(tmp_path):
    document = Document()
    table = document.add_table(rows=2, cols=2)
    table.cell(0, 0).text, table.cell(0, 1).text = "Head", "Value"
    table.cell(1, 0).text = "a | b\nsecond"
    table.cell(1, 0).add_paragraph("third")
    add_math(table.cell(1, 1).paragraphs[0], text("|x|&lt;y"))
    markdown = convert(document, tmp_path / "cells.docx").markdown
    assert r"| a \| b<br>second<br>third | $\vert x\vert \lt y$ |" in markdown


def test_merged_table_is_compact_html_and_frame_is_unwrapped(tmp_path):
    document = Document()
    table = document.add_table(rows=2, cols=2)
    table.cell(0, 0).merge(table.cell(0, 1)).text = "Top"
    table.cell(1, 0).text, table.cell(1, 1).text = "L", "R"
    document.add_paragraph("Between")
    frame = document.add_table(rows=1, cols=1).cell(0, 0)
    frame.text = "Framed one"
    frame.add_paragraph("Framed two")
    markdown = convert(document, tmp_path / "merged.docx").markdown
    assert '<table><tr><td colspan="2">Top</td></tr>\n<tr><td>L</td><td>R</td></tr>\n</table>' in markdown
    assert "Framed one\n\nFramed two" in markdown


def test_contents_list_links_to_headings_without_page_numbers(tmp_path):
    document = Document()
    for level, bookmark, title in ((1, "_Toc1", "Scope &amp; aims"), (2, "_Toc2", "Method")):
        document.styles.add_style(f"toc {level}", 1)
        entry = document.add_paragraph(style=f"toc {level}")
        entry._p.append(w_xml(f'<w:hyperlink w:anchor="{bookmark}"><w:r><w:t>{title}</w:t></w:r>'
                              f"<w:r><w:tab/></w:r><w:r><w:t>{level}2</w:t></w:r></w:hyperlink>"))
    for level, bookmark, title in ((1, "_Toc1", "Scope & aims"), (2, "_Toc2", "Method")):
        heading = document.add_heading(title, level)
        heading.runs[0]._r.addprevious(w_xml(f'<w:bookmarkStart w:id="{level}" w:name="{bookmark}"/>'))
        heading._p.append(w_xml(f'<w:bookmarkEnd w:id="{level}"/>'))
    result = convert(document, tmp_path / "toc.docx")
    assert "- [Scope & aims](#scope--aims)\n  - [Method](#method)" in result.markdown
    assert any("Page numbers" in warning for warning in result.warnings)


def test_code_by_style_and_font(tmp_path):
    document = Document()
    document.styles.add_style("Source Code", 1)
    document.add_paragraph("a < b", style="Source Code")
    document.add_paragraph("    c*d*", style="Source Code")
    prose = document.add_paragraph("Run ")
    prose.add_run("pip *x*").font.name = "Consolas"
    document.add_paragraph().add_run("Just prose typed in Courier.").font.name = "Courier New"
    document.add_paragraph("Between.")
    document.add_paragraph().add_run("if (x) {").font.name = "Courier New"
    for _ in range(4):
        document.add_paragraph("Body.")
    markdown = convert(document, tmp_path / "code.docx").markdown
    assert "```\na < b\n    c*d*\n```" in markdown
    assert "Run `pip *x*`" in markdown
    assert "\nJust prose typed in Courier.\n" in markdown and "```\nif (x) {\n```" in markdown


def test_quotes_and_nested_list_styles(tmp_path):
    document = Document()
    document.add_paragraph("Quoted.", style="Quote")
    for value, style in (("One", "List Bullet"), ("Two", "List Bullet 2"), ("Three", "List Bullet")):
        document.add_paragraph(value, style=style)
    markdown = convert(document, tmp_path / "quote.docx").markdown
    assert "> Quoted." in markdown
    assert "- One\n  - Two\n- Three" in markdown


def test_deleted_list_item_leaves_no_empty_bullet(tmp_path):
    document = Document()
    add_numbering(document, 96, [("bullet", "•", 1)], 961)
    numbered(document, "Kept", 961)
    gone = numbered(document, "", 961)
    gone._p.pPr.append(w_xml('<w:rPr><w:del w:id="1" w:author="A"/></w:rPr>'))
    gone._p.append(w_xml('<w:del w:id="2" w:author="A"><w:r><w:delText>Removed</w:delText></w:r></w:del>'))
    numbered(document, "Next", 961)
    numbered(document, "", 961)
    result = convert(document, tmp_path / "deleted.docx")
    assert result.markdown.strip() == "- Kept\n- Next"
    assert any("Tracked deletions" in warning for warning in result.warnings)


def test_form_values_and_special_characters(tmp_path):
    document = Document()
    for state, value in (("1", " Send invoice"), ("0", " Book room")):
        task = document.add_paragraph()
        task._p.append(w_xml(f'<w:sdt><w:sdtPr><w14:checkbox><w14:checked w14:val="{state}"/></w14:checkbox></w:sdtPr>'
                             "<w:sdtContent><w:r><w:t>x</w:t></w:r></w:sdtContent></w:sdt>"))
        task.add_run(value)
    choice = document.add_paragraph("Status: ")
    choice._p.append(w_xml('<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:ddList><w:result w:val="1"/>'
                           '<w:listEntry w:val="Open"/><w:listEntry w:val="Closed"/></w:ddList></w:ffData></w:fldChar></w:r>'))
    choice._p.append(w_xml("<w:r><w:instrText> FORMDROPDOWN </w:instrText></w:r>"))
    choice._p.append(w_xml('<w:r><w:fldChar w:fldCharType="end"/></w:r>'))
    document.add_paragraph()._p.append(w_xml("<w:r><w:t>one</w:t><w:cr/><w:t>co</w:t><w:softHyphen/><w:t>op</w:t></w:r>"))
    markdown = convert(document, tmp_path / "form.docx").markdown
    assert "- [x] Send invoice" in markdown and "- [ ] Book room" in markdown
    assert "Status: Closed" in markdown
    assert re.search(r"one *\ncoop", markdown)


def test_lost_symbols_and_doubtful_merges_are_told_in_plain_words(tmp_path):
    document = Document()
    document.add_paragraph("Unit")._p.append(w_xml('<w:r><w:sym w:font="Symbol" w:char="F094"/></w:r>'))
    table = document.add_table(1, 2)
    table.cell(0, 0).text = "a"
    table.rows[0]._tr.append(w_xml("<w:p/>"))
    assert set(convert(document, tmp_path / "x.docx").warnings) == {
        "A symbol of a special font could not be read and was left out.",
        "Merged cells of a table may stand as separate cells. Compare it with the document."}


def test_bookmarks_between_rows_and_cells_keep_merged_cells(tmp_path):
    document = Document()
    table = document.add_table(3, 2)
    for row, texts in enumerate((("Band", "Low"), ("", "High"), ("Total", "9"))):
        for column, text in enumerate(texts):
            table.cell(row, column).text = text
    table.cell(0, 0).merge(table.cell(1, 0))
    table.rows[0]._tr.addprevious(w_xml('<w:bookmarkStart w:id="1" w:name="before"/>'))
    table.rows[2]._tr.append(w_xml('<w:bookmarkStart w:id="2" w:name="last"/>'))
    result = convert(document, tmp_path / "x.docx")
    assert re.search(r'rowspan="2"[^>]*>\s*Band', result.markdown)
    assert not any("may stand as separate cells" in warning for warning in result.warnings)


def test_list_sign_of_a_symbol_font_without_a_number_format_is_a_bullet(tmp_path):
    document = Document()
    add_numbering(document, 90, [("none", "\uf0a8", 1)], 901)
    numbered(document, "Parameters", 901)
    assert "\uf0a8" not in convert(document, tmp_path / "x.docx").markdown


def test_text_box_is_read_once_with_or_without_fallback(tmp_path):
    box = "<w:txbxContent><w:p><w:r><w:t>{}</w:t></w:r></w:p></w:txbxContent>"
    modern = ('<mc:Choice Requires="wps"><w:drawing><wp:inline><a:graphic><a:graphicData><wps:wsp><wps:txbx>{}'
              "</wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice>")
    legacy = "<mc:Fallback><w:pict><v:oval><v:textbox>{}</v:textbox></v:oval></w:pict></mc:Fallback>"
    document = Document()
    for value, fallback in (("Both", True), ("Modern", False)):
        content = box.format(value)
        document.add_paragraph()._p.append(w_xml(
            f"<w:r><mc:AlternateContent>{modern.format(content)}{legacy.format(content) if fallback else ''}</mc:AlternateContent></w:r>"))
    markdown = convert(document, tmp_path / "box.docx").markdown
    assert markdown.count("Both") == 1 and markdown.count("Modern") == 1


def rewrite(path, change):
    """Apply change(name, bytes) -> bytes to every part; extra parts come from change(None, None)."""
    from zipfile import ZipFile
    with ZipFile(path) as archive:
        parts = {name: change(name, archive.read(name)) for name in archive.namelist()}
    parts.update(change(None, None) or {})
    with ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)


def test_word_chart_and_smartart_become_text(tmp_path):
    document = Document()
    document.add_paragraph("Before")
    for tag, uri in (("c:chart r:id", "chart"), ("dgm:relIds r:dm", "diagram"), ("c:chart r:id", "chart")):
        document.add_paragraph()._p.append(w_xml(
            f'<w:r><w:drawing><wp:inline><a:graphic><a:graphicData><{tag}="rId9{uri}" '
            f'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/{uri}" '
            f'xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/{uri}"/>'
            "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"))
    document.add_paragraph("After")
    path = tmp_path / "graphics.docx"
    document.save(path)
    base = "http://schemas.openxmlformats.org/drawingml/2006/"

    def change(name, data):
        if name is None:
            points = "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(("Jan", "Feb")))
            values = "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(("1.5", "0.30000000000000004")))
            nodes = '<dgm:pt modelId="0" type="doc"/>' + "".join(
                f'<dgm:pt modelId="{i}"><dgm:t><a:p><a:r><a:t>{t}</a:t></a:r></a:p></dgm:t></dgm:pt>' for i, t in ((1, "Plan"), (2, "Do")))
            return {"word/charts/c.xml": f'<c:chartSpace xmlns:c="{base}chart"><c:chart><c:plotArea><c:barChart><c:ser>'
                                         f"<c:tx><c:v>Sales</c:v></c:tx><c:cat><c:strRef><c:strCache>{points}</c:strCache></c:strRef></c:cat>"
                                         f"<c:val><c:numRef><c:numCache>{values}</c:numCache></c:numRef></c:val>"
                                         "</c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>",
                    "word/diagrams/d.xml": f'<dgm:dataModel xmlns:dgm="{base}diagram" xmlns:a="{base}main"><dgm:ptLst>{nodes}</dgm:ptLst>'
                                           '<dgm:cxnLst><dgm:cxn srcId="0" destId="1" srcOrd="0"/><dgm:cxn srcId="1" destId="2" srcOrd="0"/>'
                                           "</dgm:cxnLst></dgm:dataModel>"}
        if name == "word/_rels/document.xml.rels":
            kind = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
            return data.replace(b"</Relationships>", (
                f'<Relationship Id="rId9chart" Type="{kind}chart" Target="charts/c.xml"/>'
                f'<Relationship Id="rId9diagram" Type="{kind}diagramData" Target="diagrams/d.xml"/></Relationships>').encode())
        return data

    rewrite(path, change)
    markdown = ConverterRouter().convert(path).markdown
    assert "| Category | Sales |\n| --- | --- |\n| Jan | 1.5 |\n| Feb | 0.3 |" in markdown
    assert "- Plan\n  - Do" in markdown
    assert markdown.index("Before") < markdown.index("Sales") < markdown.index("Plan") < markdown.index("[Same chart as before]") < markdown.index("After")


def test_incomplete_styles_and_damaged_theme_still_convert(tmp_path):
    from zipfile import ZipFile
    document = Document()
    document.add_paragraph("Body text")
    path = tmp_path / "styles.docx"
    document.save(path)
    rewrite(path, lambda name, data: data if name != "word/styles.xml" else data.replace(
        b"</w:styles>", b'<w:style w:styleId="Untyped"><w:name w:val="Untyped"/></w:style><w:style w:type="paragraph"/></w:styles>'))
    with ZipFile(path) as archive:
        theme = archive.read("word/theme/theme1.xml")
    package = path.read_bytes()
    assert package.count(theme) == 1
    path.write_bytes(package.replace(theme, theme[:-1] + b"?"))  # wrong checksum
    assert "Body text" in ConverterRouter().convert(path).markdown


def test_embedded_object_is_reported(tmp_path):
    document = Document()
    document.add_paragraph("See sheet")._p.append(w_xml('<w:r><w:object><v:shape/></w:object></w:r>'))
    assert any("Embedded objects" in warning for warning in convert(document, tmp_path / "ole.docx").warnings)


def test_list_items_that_look_like_markdown_stay_text(tmp_path):
    source = tmp_path / "list.docx"
    document = Document()
    for text in ("[r]: javascript:alert(1)", "# 5 pieces", "> quoted"):
        document.add_paragraph(text, style="List Bullet")
    document.save(source)
    markdown = ConverterRouter().convert(source).markdown
    assert r"- \[r\]: javascript" in markdown and r"- \# 5 pieces" in markdown and r"- \> quoted" in markdown


def test_inline_code_stays_on_one_line_so_its_tags_stay_text(tmp_path):
    source = tmp_path / "code.docx"
    document = Document()
    document.add_paragraph("Ordinary text of the document.")
    paragraph = document.add_paragraph("text here ")
    paragraph.add_run("a\n<script>alert(1)</script>").font.name = "Consolas"
    paragraph = document.add_paragraph("text there ")
    paragraph.add_run("b@<script>alert(2)</script>").font.name = "Consolas"
    paragraph.runs[1]._r.find(qn("w:t")).text = "b\n<script>alert(2)</script>"  # a raw line feed
    document.save(source)
    markdown = ConverterRouter().convert(source).markdown
    assert "`a <script>alert(1)</script>`" in markdown and "`b <script>alert(2)</script>`" in markdown
    assert not re.search(r"^\s*<script", markdown, re.M)


# --- Labels across list definitions, hidden text, tabs, page numbers ---


def indented(document, value, left):
    paragraph = document.add_paragraph(value)
    paragraph._p.get_or_add_pPr().append(w_xml(f'<w:ind w:left="{left}"/>'))
    return paragraph


def test_items_of_another_list_nest_by_indent(tmp_path):
    document = Document()
    add_numbering(document, 90, [("decimal", "%1.", 1), ("decimal", "%1.%2", 1)], 901)
    add_numbering(document, 91, [("lowerLetter", "(%1)", 1)], 911)
    add_numbering(document, 91, [("lowerLetter", "(%1)", 1)], 912, start_override=1)
    for value, num_id, level, left in (("Terms", 901, 0, 360), ("Meaning:", 901, 1, 720), ("Day", 911, 0, 1440)):
        numbered(document, value, num_id, level)._p.pPr.append(w_xml(f'<w:ind w:left="{left}"/>'))
    indented(document, "Still about the day.", 1440)
    for value, num_id, level, left in (("Cost", 911, 0, 1440), ("Titles", 901, 1, 720), ("Again", 912, 0, 1440), ("Duties", 901, 0, 360)):
        numbered(document, value, num_id, level)._p.pPr.append(w_xml(f'<w:ind w:left="{left}"/>'))
    document.add_paragraph("Signed in Jakarta.")
    markdown = convert(document, tmp_path / "contract.docx").markdown
    assert markdown.strip() == (
        "1. Terms\n   - 1.1 Meaning:\n     - (a) Day\n\n       Still about the day.\n\n     - (b) Cost\n"
        "   - 1.2 Titles\n     - (a) Again\n2. Duties\n\nSigned in Jakarta.")


def test_every_number_format_shows_what_word_shows(tmp_path):
    formats = {"upperLetter": "BB", "lowerRoman": "xxviii", "ordinal": "28th", "ordinalText": "Twenty-eighth",
               "cardinalText": "Twenty-eight", "decimalZero": "28", "chicago": "§" * 7, "hebrew1": "כח",
               "chineseCountingThousand": "二十八", "hindiNumbers": "२८", "unknownFormat": "28"}
    from document_converter.converters.docx_numbering import format_list_number
    assert {name: format_list_number(28, name) for name in formats} == formats
    assert [format_list_number(value, "lowerLetter") for value in (1, 26, 27, 781)] == ["a", "z", "aa", "781"]
    assert format_list_number(3, "decimalZero") == "03" and format_list_number(5, "%03d") == "005"


def test_numbered_heading_keeps_its_number(tmp_path):
    document = Document()
    add_numbering(document, 90, [("decimal", "%1", 1), ("decimal", "%1.%2", 1)], 901)
    for value, level in (("Aims", 0), ("Scope", 1)):
        numbered(document, value, 901, level).style = f"Heading {level + 1}"
    markdown = convert(document, tmp_path / "heading.docx").markdown
    assert "# 1 Aims\n" in markdown and "## 1.1 Scope" in markdown


def test_hidden_text_is_left_out_or_marked(tmp_path):
    document = Document()
    paragraph = document.add_paragraph("This stays.")
    paragraph.add_run("Secret.").font.hidden = True
    document.add_paragraph("Joined ")._p.get_or_add_pPr().append(w_xml("<w:rPr><w:vanish/></w:rPr>"))
    document.add_paragraph("line.")
    path = tmp_path / "hidden.docx"
    result = convert(document, path)
    assert result.markdown.strip() == "This stays.\n\nJoined line."
    assert "Hidden Word text was skipped." in result.warnings
    from document_converter.core.options import ConversionOptions
    shown = ConverterRouter(options=ConversionOptions(include_hidden=True)).convert(path)
    assert "This stays.[Hidden: Secret.]" in shown.markdown and "Hidden Word text was skipped." not in shown.warnings


def test_footer_drops_page_numbers_only(tmp_path):
    document = Document()
    footer = document.sections[0].footer
    field(footer.paragraphs[0], "PAGE", "3")
    line = footer.add_paragraph("Halaman ")
    field(line, "PAGE", "3")
    line.add_run(" dari ")
    field(line, "NUMPAGES", "9")
    line = footer.add_paragraph("Contract 12")
    line._p.append(w_xml('<w:r><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/><w:t>Page </w:t></w:r>'))
    field(line, "PAGE", "3")
    footer.add_paragraph("Form 7")
    document.add_paragraph("Body.")
    markdown = convert(document, tmp_path / "footer.docx").markdown
    assert markdown.split("## Headers and footers")[1].strip() == "- Contract 12\n- Form 7"


def test_tabs_become_columns_or_a_gap(tmp_path):
    document = Document()
    for value in ("Name\tCity\tAge", "Budi\tJakarta\t31", "Nama\t: Budi", "Buyer\t\tSeller"):
        document.add_paragraph(value)
    markdown = convert(document, tmp_path / "tabs.docx").markdown
    assert "| Name | City | Age |\n| --- | --- | --- |\n| Budi | Jakarta | 31 |" in markdown
    assert "\nNama : Budi\n" in markdown and "Buyer\u2003Seller" in markdown


def test_table_with_only_pictures_stays(tmp_path):
    document = Document()
    document.add_table(1, 2)
    table = document.add_table(1, 2)
    (tmp_path / "dot.png").write_bytes(png_bytes(40, 40))
    table.cell(0, 0).paragraphs[0].add_run().add_picture(str(tmp_path / "dot.png"))
    markdown = convert(document, tmp_path / "pictures.docx").markdown
    assert markdown.count("| --- |") == 1 and "<img" in markdown


def test_damaged_parts_cost_only_themselves(tmp_path):
    from document_converter.core.models import UnsupportedSource
    document = Document()
    for number in range(300):
        document.add_paragraph(f"Line {number}.")
    path = tmp_path / "cut.docx"
    document.save(path)
    rewrite(path, lambda name, data: data and (data[:-9000] if name == "word/document.xml" else data[:50] if name == "word/numbering.xml" else data))
    result = ConverterRouter().convert(path)
    assert "Line 0.\n\nLine 1." in result.markdown
    assert any("damaged" in warning for warning in result.warnings)
    rewrite(path, lambda name, data: data and (b"no" if name == "word/document.xml" else data))
    with pytest.raises(UnsupportedSource, match="damaged"):
        ConverterRouter().convert(path)


def test_reference_to_a_missing_note_does_not_stop_the_document(tmp_path):
    document = Document()
    document.add_paragraph("Text")._p.append(w_xml('<w:r><w:footnoteReference w:id="7"/></w:r>'))
    assert convert(document, tmp_path / "note.docx").markdown.strip() == "Text"


def test_very_deep_tables_keep_their_text(tmp_path):
    document = Document()
    document.element.body.insert(0, w_xml("<w:tbl><w:tr><w:tc>" * 60 + "<w:p><w:r><w:t>Deep</w:t></w:r></w:p>"
                                          + "</w:tc></w:tr></w:tbl><w:p/>" * 59 + "</w:tc></w:tr></w:tbl>"))
    assert "Deep" in convert(document, tmp_path / "deep.docx").markdown


def test_section_name_alone_on_its_line_is_a_heading(tmp_path):
    document = Document()
    add_numbering(document, 90, [("decimal", "Pasal %1", 1)], 901)
    for value, num_id in (("", 901), ("BAB II", None), ("Pasal 5 ayat 1", None)):
        paragraph = numbered(document, value, num_id) if num_id else document.add_paragraph(value)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    document.add_paragraph("Pasal 7")
    markdown = convert(document, tmp_path / "sections.docx").markdown
    assert markdown.strip() == "## Pasal 1\n\n## BAB II\n\nPasal 5 ayat 1\n\nPasal 7"


def test_line_breaks_stay_inside_a_list_item(tmp_path):
    document = Document()
    add_numbering(document, 90, [("decimal", "%1.", 1)], 901)
    numbered(document, "Send to:\nJalan Mawar 5\n\nJakarta", 901)
    numbered(document, "Pay", 901)
    markdown = convert(document, tmp_path / "breaks.docx").markdown
    assert re.sub(" +$", "~", markdown.strip(), flags=re.M) == "1. Send to:~\n   Jalan Mawar 5~\n\n   Jakarta\n2. Pay"
