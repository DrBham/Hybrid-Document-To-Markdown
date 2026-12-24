"""OpenDocument files give the Markdown of their Office counterparts, also when they are hostile or damaged."""
import re
from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile
from zlib import crc32

import pytest
from PIL import Image

from document_converter.converters.excel_formulas import Unreadable
from document_converter.converters.open_sheets import excel_formula
from document_converter.core.models import UnsupportedSource
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter

SPACES = " ".join(f'xmlns:{prefix}="urn:oasis:names:tc:opendocument:xmlns:{path}:1.0"' for prefix, path in {
    "office": "office", "style": "style", "text": "text", "table": "table", "draw": "drawing", "number": "datastyle", "chart": "chart",
    "presentation": "presentation", "fo": "xsl-fo-compatible", "svg": "svg-compatible", "form": "form"}.items()) + (
    ' xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:math="http://www.w3.org/1998/Math/MathML"')
HUGE = 999999999


def content(body, styles=""):
    return (f"<office:document-content {SPACES}><office:automatic-styles>{styles}</office:automatic-styles>"
            f"<office:body>{body}</office:body></office:document-content>")


def convert(path, body, styles="", parts=(), **options):
    kind = {".odt": "text", ".ods": "spreadsheet", ".odp": "presentation"}[path.suffix]
    with ZipFile(path, "w", ZIP_DEFLATED) as archive:
        archive.writestr("content.xml", content(f"<office:{kind}>{body}</office:{kind}>", styles))
        for name, data in dict(parts).items():
            archive.writestr(name, data)
    return ConverterRouter(options=ConversionOptions(metadata_mode="omit", **options)).convert(path)


def cell(text, kind="string", **attributes):
    more = "".join(f' {name.replace("_", ":", 1).replace("_", "-")}="{value}"' for name, value in attributes.items())
    return f'<table:table-cell office:value-type="{kind}"{more}><text:p>{text}</text:p></table:table-cell>'


def sheet(*rows, name="Data", more=""):
    return f'<table:table table:name="{name}"{more}>' + "".join(f"<table:table-row>{row}</table:table-row>" for row in rows) + "</table:table>"


def item(*blocks):
    return "<text:list-item>" + "".join(block if block.startswith("<") else f"<text:p>{block}</text:p>" for block in blocks) + "</text:list-item>"


NUMBERS = """<text:list-style style:name="L"><text:list-level-style-number text:level="1" style:num-format="1" style:num-suffix="."/>
<text:list-level-style-number text:level="2" style:num-format="1" text:display-levels="2"/>
<text:list-level-style-number text:level="3" style:num-format="a" style:num-prefix="(" style:num-suffix=")"/></text:list-style>"""


def test_lists_keep_their_labels_and_go_on_after_a_paragraph(tmp_path):
    inner = "<text:list>" + item("Scope", "<text:list>" + item("Detail") + "</text:list>") + "</text:list>"
    markdown = convert(tmp_path / "x.odt", f"""<text:list text:style-name="L">{item("One", inner)}{item("Two", "Two goes on")}</text:list>
<text:p>Between</text:p><text:list text:style-name="L" text:continue-numbering="true">{item("Three")}</text:list>
<text:list text:style-name="L">{item("Fresh")}</text:list>""", NUMBERS).markdown
    assert re.search(r"^1\. One\n+ +- 1\.1 Scope\n+ +- \(a\) Detail\n+2\. Two\n+ +Two goes on\n", markdown, re.M)
    assert re.search(r"Between\n\n3\. Three\n", markdown) and re.search(r"^1\. Fresh", markdown, re.M)


def test_text_shows_formulas_note_labels_and_page_texts_but_no_deletions(tmp_path):
    pages = f"""<office:document-styles {SPACES}><office:master-styles><style:master-page style:name="Standard">
<style:footer><text:p>Confidential</text:p></style:footer></style:master-page></office:master-styles></office:document-styles>"""
    result = convert(tmp_path / "x.odt", """<text:tracked-changes><text:changed-region text:id="c"><text:deletion><text:p>Old price</text:p>
</text:deletion></text:changed-region></text:tracked-changes>
<text:p>New<text:note text:note-class="footnote"><text:note-citation text:label="*">*</text:note-citation><text:note-body><text:p>Net</text:p>
</text:note-body></text:note> price</text:p>
<text:p><draw:frame><draw:object><math:math><math:mfrac><math:mi>a</math:mi><math:mi>b</math:mi></math:mfrac></math:math></draw:object></draw:frame></text:p>
""", parts={"styles.xml": pages})
    assert "Old price" not in result.markdown and any("deletions" in warning for warning in result.warnings)
    assert r"$$\frac{a}{b}$$" in result.markdown and "Confidential" in result.markdown
    assert re.search(r"\[(\*|&#42;)\]</a></sup> price", result.markdown) and "Net" in result.markdown


def test_slides_follow_the_powerpoint_output(tmp_path):
    styles = '<text:list-style style:name="B"><text:list-level-style-bullet text:level="1" text:bullet-char="-"/></text:list-style>'
    points = "".join(f'<text:list text:style-name="B">{item(text)}</text:list>' for text in ("North", "South"))
    markdown = convert(tmp_path / "x.odp", f"""<draw:page><draw:frame presentation:class="outline" svg:x="1cm" svg:y="5cm"><draw:text-box>{points}
</draw:text-box></draw:frame><draw:frame presentation:class="title" svg:x="1cm" svg:y="1cm"><draw:text-box><text:p>Sales</text:p></draw:text-box></draw:frame>
<presentation:notes><draw:frame presentation:class="notes"><draw:text-box><text:p>Smile</text:p></draw:text-box></draw:frame></presentation:notes>
</draw:page><draw:page><draw:frame><draw:text-box><text:p>End</text:p></draw:text-box></draw:frame></draw:page>""", styles).markdown
    assert markdown.startswith("<!-- Slide number: 1 -->\n\n# Sales\n\n- North\n- South\n\n### Notes:\n\nSmile")
    assert "<!-- Slide number: 2 -->\n\nEnd" in markdown


@pytest.mark.parametrize("text, expected", [
    ("of:=[.C4]*[.D4]", "C4*D4"),
    ("of:=SUM([.A1:.A3];2)", "SUM(A1:A3,2)"),
    ("of:=[$'Sales 2025'.B2]&\"a;b\"", "'Sales 2025'!B2&\"a;b\""),
])
def test_formulas_are_written_as_excel_does(text, expected):
    assert excel_formula(text) == expected


def test_a_formula_without_an_exact_form_is_unreadable():
    with pytest.raises(Unreadable):
        excel_formula("of:=MULTIPLE.OPERATIONS([.A1];[.B1];[.C1])")


def test_workbooks_keep_values_formulas_merges_charts_and_hidden_sheets(tmp_path):
    chart = content("""<office:chart><chart:chart><chart:title><text:p>Growth</text:p></chart:title><chart:plot-area>
<chart:axis><chart:title><text:p>Month</text:p></chart:title></chart:axis><chart:series chart:label-cell-address="Data.B1" chart:values-cell-range-address="Data.$B$2:.$B$3"/></chart:plot-area></chart:chart></office:chart>""")
    percent = """<number:percentage-style style:name="N"><number:number number:decimal-places="1" number:min-decimal-places="1"/><number:text>%</number:text>
</number:percentage-style><style:style style:name="p" style:family="table-cell" style:data-style-name="N"/>
<style:style style:name="gone" style:family="table"><style:table-properties table:display="false"/></style:style>"""
    frame = '<draw:frame><draw:object xlink:href="./Object 1"/></draw:frame>'
    body = sheet(cell("Item") + cell("Price"), cell("Pen") + cell("2500", "float", office_value="2500"),
                 cell("Total") + cell("2500", "float", office_value="2500", table_formula="of:=SUM([.B2:.B2])"),
                 cell("Rate") + cell("12.5%", "percentage", office_value="0.125", table_style_name="p"),
                 f"<table:table-cell>{frame}</table:table-cell>")
    result = convert(tmp_path / "x.ods", body + sheet(cell("Secret"), name="Other", more=' table:style-name="gone"'), percent,
                     {"Object 1/content.xml": chart})
    assert re.search(r"\| Item \| Price \|\n.*\n\| Pen \| 2500 \|\n\| Total \| 2500 \|\n\| Rate \| 12\.5% \|", result.markdown)
    assert "- B3: `=SUM(B2:B2)`" in result.markdown
    assert "Growth; Price; Month (data: `Data!$B$2:$B$3`)" in result.markdown
    assert "Secret" not in result.markdown and any("Hidden worksheet" in warning for warning in result.warnings)


def test_a_negative_number_that_is_only_red_gets_its_minus(tmp_path):
    digits = '<number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/>'
    look = f"""<number:number-style style:name="P">{digits}</number:number-style>
<number:number-style style:name="N"><style:text-properties fo:color="#ff0000"/>{digits}
<style:map style:condition="value()&gt;=0" style:apply-style-name="P"/></number:number-style>
<style:style style:name="c" style:family="table-cell" style:data-style-name="N"/>"""
    rows = [cell("Profit") + cell("Loss")] + [
        "".join(cell("1,234.50", "float", office_value=value, table_style_name="c") for value in ("1234.5", "-1234.5"))]
    assert "| 1,234.50 | -1,234.50 |" in convert(tmp_path / "x.ods", sheet(*rows), look).markdown


def test_repeated_rows_and_cells_do_not_explode(tmp_path):
    empty = f'<table:table-cell table:number-columns-repeated="{HUGE}"/>'
    rows = f'<table:table-row table:number-rows-repeated="{HUGE}">{empty}</table:table-row>'
    markdown = convert(tmp_path / "x.ods", sheet(cell("Only") + empty).replace("</table:table>", rows + "</table:table>")).markdown
    assert "Only" in markdown and len(markdown) < 200


def test_filled_repetition_is_refused_and_not_unrolled(tmp_path):
    wide = f'<table:table-row table:number-rows-repeated="{HUGE}">{cell("1", "float", office_value="1", table_number_columns_repeated=HUGE)}</table:table-row>'
    nested = ('<table:table><table:table-row table:number-rows-repeated="100"><table:table-cell table:number-columns-repeated="100">' * 5
              + "<text:p>x</text:p>" + "</table:table-cell></table:table-row></table:table>" * 5)
    for path, body in ((tmp_path / "x.ods", f'<table:table table:name="A">{wide}</table:table>'), (tmp_path / "x.odt", nested)):
        with pytest.raises(UnsupportedSource, match="more than"):
            convert(path, body)


def test_repeated_cells_are_all_kept_below_the_limit(tmp_path):
    rows = f'<table:table-row table:number-rows-repeated="30">{cell("Pen") + cell("2", "float", office_value="2")}</table:table-row>'
    markdown = convert(tmp_path / "x.ods", f'<table:table table:name="A">{rows}</table:table>', max_cells=20).markdown
    assert markdown.count("| Pen | 2 |") == 30


def test_a_picture_too_large_to_open_costs_only_itself(tmp_path):
    picture = BytesIO()
    Image.new("1", (8, 8)).save(picture, "PNG")
    data = bytearray(picture.getvalue())
    data[16:24] = (60000).to_bytes(4, "big") * 2
    data[29:33] = crc32(data[12:29]).to_bytes(4, "big")
    frame = '<table:table-cell><draw:frame><draw:image xlink:href="Pictures/a.png"/></draw:frame></table:table-cell>'
    result = convert(tmp_path / "x.ods", sheet(cell("Kept") + frame), parts={"Pictures/a.png": bytes(data)})
    assert "Kept" in result.markdown and any("picture" in warning for warning in result.warnings)


@pytest.mark.parametrize("suffix", [".odt", ".ods", ".odp"])
def test_text_never_becomes_active(tmp_path, suffix):
    text = ('&lt;script&gt;alert(1)&lt;/script&gt; [c](javascript:alert(2)) <text:a xlink:href="JavaScript:alert(3)">go</text:a>')
    body = {".odt": f"<text:p>{text}</text:p>", ".ods": sheet(cell(text)),
            ".odp": f"<draw:page><draw:frame><draw:text-box><text:p>{text}</text:p></draw:text-box></draw:frame></draw:page>"}[suffix]
    markdown = convert(tmp_path / ("x" + suffix), body).markdown
    assert not re.search(r"(?<!\\)<script|\]\(<?JavaScript", markdown) and not re.search(r"(?<!\\)\]\(<?javascript", markdown)
    assert "alert(1)" in markdown and "go" in markdown


def test_pictures_come_from_the_package_only(tmp_path):
    Image.new("RGB", (4, 4), "red").save(tmp_path / "outside.png", "PNG")
    picture = BytesIO()
    Image.new("RGB", (4, 4), "blue").save(picture, "PNG")
    frames = "".join(f'<text:p><draw:frame><draw:image xlink:href="{name}"/></draw:frame></text:p>'
                     for name in ("Pictures/in.png", "../outside.png", (tmp_path / "outside.png").as_uri()))
    assert convert(tmp_path / "x.odt", frames, parts={"Pictures/in.png": picture.getvalue()}).markdown.count("data:image/png") == 1


@pytest.mark.parametrize("suffix", [".odt", ".ods"])
def test_a_broken_part_costs_that_part_only(tmp_path, suffix):
    good = "<text:p>First &amp; kept</text:p>" if suffix == ".odt" else sheet(cell("First &amp; kept"))
    result = convert(tmp_path / ("x" + suffix), good + "<text:p>\x01<text:span></text:p>")
    assert "First & kept" in result.markdown.replace("&amp;", "&")
    assert any("damaged" in warning for warning in result.warnings)


@pytest.mark.parametrize("suffix", [".odt", ".ods", ".odp"])
def test_locked_and_unreadable_files_say_so(tmp_path, suffix):
    manifest = "<manifest><encryption-data/></manifest>"
    with pytest.raises(UnsupportedSource, match="password"):
        convert(tmp_path / ("x" + suffix), "", parts={"META-INF/manifest.xml": manifest})
    path = tmp_path / ("y" + suffix)
    for data in ("not XML", content("").partition(" xmlns:text")[0]):
        with ZipFile(path, "w") as archive:
            archive.writestr("mimetype", "application/vnd.oasis.opendocument." + {".odt": "text", ".ods": "spreadsheet", ".odp": "presentation"}[suffix])
            archive.writestr("content.xml", data)
        with pytest.raises(UnsupportedSource, match="damaged"):
            ConverterRouter().convert(path)


@pytest.mark.parametrize("depth", [150, 3000])
def test_deep_nesting_costs_the_structure_at_most(tmp_path, depth):
    for name in ("text:span", "text:section"):
        inner = f"<{name}>" * depth + ("deep" if name == "text:span" else "<text:p>deep</text:p>") + f"</{name}>" * depth
        result = convert(tmp_path / "x.odt", "<text:p>top</text:p>" + (f"<text:p>{inner}</text:p>" if name == "text:span" else inner))
        assert "top" in result.markdown and result.warnings
        assert depth == 3000 or "deep" in result.markdown  # libxml2 reads 256 levels
