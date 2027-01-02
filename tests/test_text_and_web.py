"""HTML, CSV, JSON, XML and text: readable Markdown for ordinary documents."""
import re

import pytest

from document_converter.core.encoding import decode_text
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter
from document_converter.core.markdown_escaping import pipe_table


def convert(tmp_path, name, content):
    source = tmp_path / name
    source.write_bytes(content if isinstance(content, bytes) else content.encode("utf-8"))
    options = ConversionOptions(pdf_mode="images", metadata_mode="omit", encoding="auto")
    return ConverterRouter(options=options).convert(source)


def web(tmp_path, body):
    return convert(tmp_path, "page.html", "<!doctype html><meta charset=utf-8>" + body)


# HTML

@pytest.mark.parametrize("body, expected", [
    # A pipe, a line break, a list and a short row must all stay inside their cells.
    ("<table><tr><th>A</th><th>B</th></tr><tr><td>1|2 <code>x|y</code></td><td>p<br>q</td></tr><tr><td>short</td></tr>"
     "<tr><td><ul><li>i</li><li>j</li></ul></td><td><p>k</p><p>l</p></td></tr></table>",
     "| A | B |\n| --- | --- |\n| 1\\|2 `x\\|y` | p<br>q |\n| short |  |\n| - i<br>- j | k<br>l |"),
    # One header only, also with several groups and a leading <tfoot>.
    ("<table><caption>Cap</caption><thead><tr><td>A</td><td>B</td></tr></thead><tfoot><tr><td>sum</td><td>3</td></tr></tfoot>"
     "<tbody><tr><td>1</td><td>1</td></tr></tbody><tbody><tr><td>2</td><td>2</td></tr></tbody></table>",
     "Cap\n\n| A | B |\n| --- | --- |\n| 1 | 1 |\n| 2 | 2 |\n| sum | 3 |"),
    ("<table><tr><th>A</th></tr><tr><td>use &lt;br></td></tr></table>", "| A |\n| --- |\n| use \\<br> |"),
    # colspan=1 merges nothing.
    ('<table><tr><th colspan="1">A</th></tr><tr><td rowspan="1">1</td></tr><tr><td>2</td></tr></table>',
     "| A |\n| --- |\n| 1 |\n| 2 |"),
    # Omitted end tags.
    ("<table><tr><th>A<th>B<tr><td>1<td>2</table>", "| A | B |\n| --- | --- |\n| 1 | 2 |"),
    ("<ul><li>a<li>b<ul><li>c</ul><li>d</ul>", "- a\n- b\n  - c\n- d"),
    ("<ul><li>a</li><ul><li>b</li></ul></ul>", "- a\n  - b"),
])
def test_html_tables_and_lists(tmp_path, body, expected):
    assert web(tmp_path, body).markdown == expected


def test_html_layout_tables_become_text_but_data_tables_do_not(tmp_path):
    result = web(tmp_path, "<table><tr><td><table><tr><td><h2>News</h2><p>Body</p></td><td>side</td></tr></table></td></tr></table>")
    assert result.markdown == "## News\n\nBody\n\nside"
    assert any("layout" in warning for warning in result.warnings)
    data = web(tmp_path, "<table><tr><td>a</td><td>b</td></tr><tr><td>1</td><td>2</td></tr></table>")
    assert "| 1 | 2 |" in data.markdown and not data.warnings


def test_html_merged_table_keeps_only_meaningful_attributes(tmp_path):
    result = web(tmp_path, '<table class="wikitable" style="x"><tr><th colspan="2" class="c"><span class="s">H</span></th></tr>'
                           '<tr><td>1</td>\n\n<td><a href="https://e.org" title="t" class="l">2</a></td></tr></table>')
    assert result.markdown == ('<table><tr><th colspan="2">H</th></tr>\n<tr><td>1</td> '
                               '<td><a href="https://e.org">2</a></td></tr>\n</table>')


def test_html_code_keeps_lines_language_and_list_position(tmp_path):
    markdown = web(tmp_path, '<ol><li>Run<pre><code class="language-python">a = 1\n\nb = 2\n</code></pre>then</li><li>next</li></ol>'
                             '<div class="highlight-sh notranslate"><pre>one<br>two</pre></div>'
                             "<blockquote><pre>q\nr</pre></blockquote>").markdown
    assert "1. Run\n\n   ```python\n   a = 1\n\n   b = 2\n   ```\n\n   then\n2. next" in markdown
    assert "```sh\none\ntwo\n```" in markdown
    assert "> ```\n> q\n> r\n> ```" in markdown


def test_html_definition_list_is_not_indented_code(tmp_path):
    assert web(tmp_path, "<dl><dt>Term</dt><dd>One</dd><dd>Two<p>more</p></dd></dl>").markdown == (
        "**Term**\n\n- One\n- Two\n\n  more")


@pytest.mark.parametrize("body, expected", [
    ("<p>a<b>\nbold</b> c<i>&nbsp;d</i></p>", "a **bold** c *d*"),
    ("<p>a<b> </b>b</p>", "a b"),
    # A wrapped source line is not a new list or heading.
    ("<p>costs about\n1. million\n# units</p>", "costs about 1. million # units"),
    ("<select><option>one<option>two</select>", "one two"),
    ("<p><ruby>漢<rt>kan</rt></ruby></p>", "漢(kan)"),
    ("<p>10<sup><i>n</i></sup></p>", "10<sup>n</sup>"),
])
def test_html_words_are_not_glued(tmp_path, body, expected):
    assert web(tmp_path, body).markdown == expected


def test_html_links_around_blocks_and_permalink_marks(tmp_path):
    result = web(tmp_path, '<a href="https://e.org/a"><img src="https://e.org/i.png" alt="i"><h3>Card</h3><p>text</p></a>'
                           '<a href="https://e.org/b"><div>one</div><div>two</div></a><h2>Part<a href="#part">¶</a></h2>')
    assert "### [Card](https://e.org/a)\n\ntext" in result.markdown
    assert re.search(r"\[\s*one\s+two\s*\]\(https://e\.org/b\)|\[one +two\]\(https://e\.org/b\)", result.markdown)
    assert result.markdown.endswith("## Part")
    assert any("Permalink" in warning for warning in result.warnings)


def test_html_formula_is_written_once(tmp_path):
    tex = '<annotation encoding="application/x-tex">{}</annotation>'
    markdown = web(tmp_path, '<p><span class="katex"><span class="katex-mathml"><math><semantics><mi>E</mi>' + tex.format("E=mc^2")
                   + '</semantics></math></span><span class="katex-html" aria-hidden="true">E=mc2</span></span></p>'
                   '<p><span style="display:none"><math><semantics><mi>y</mi>' + tex.format(r"{\displaystyle y}")
                   + r'</semantics></math></span><img src="https://e.org/y.svg" alt="{\displaystyle y}"></p>'
                   "<p><math><mfrac><mn>1</mn><mn>2</mn></mfrac><mo>+</mo><msup><mi>x</mi><mn>2</mn></msup></math></p>").markdown
    assert markdown == "$E=mc^2$\n\n$y$\n\n1/2+x^2"


def test_html_text_and_attributes_cannot_become_live_markup(tmp_path):
    markdown = web(tmp_path, '<p>[x](javascript:alert(1)) <a href="script">script</a></p>'
                             '<a href="https://e.org" title="a\n\n<img src=x onerror=alert(1)>">t</a>'
                             '<img src="https://e.org/a b.png" alt="[a](javascript:b)\n\n<svg onload=c>">'
                             "<code>a<p></p>&lt;img src=x onerror=d></code>"
                             '<math><annotation encoding="application/x-tex">&lt;img src=x onerror=e></annotation></math>').markdown
    outside_code = re.sub(r"```.*?```", "", markdown, flags=re.S)
    assert re.search(r"(?<!\\)<(?:img|svg|script)", outside_code) is None
    assert re.search(r"(?<!\\)\]\((?:<)?javascript", markdown) is None
    assert "https://e.org/a%20b.png" in markdown


@pytest.mark.parametrize("body", [
    r"<p>\&lt;img src=x onerror=a></p>",
    r"<p>\<b></b>&lt;img src=x onerror=a></p>",
    "<p><ruby>x<rt>&lt;img src=x onerror=a></rt></ruby></p>",
    "<![CDATA[<img src=x onerror=a>]]>",
    "<p>`</p><p>` <code>&lt;img src=x onerror=a></code></p>",
])
def test_html_escapes_hold_next_to_backslashes_and_backticks(tmp_path, body):
    markdown = web(tmp_path, body).markdown
    outside_code = re.sub(r"(?<!\\)`.+?(?<!\\)`", "", markdown)
    assert all(len(match[1]) % 2 for match in re.finditer(r"(\\*)<img", outside_code))


def test_txt_backslash_before_a_tag_does_not_undo_the_escape(tmp_path):
    assert convert(tmp_path, "a.txt", "\\\\<img onerror=x> \\<b>").markdown == "\\\\\\<img onerror=x> \\<b>"


def test_html_code_block_inside_a_heading_stays_code(tmp_path):
    assert "\n\n```\n<img src=x>\n```" in web(tmp_path, "<h2>T<pre>&lt;img src=x></pre></h2>").markdown


def test_html_office_conditionals_and_comments_are_not_text(tmp_path):
    assert web(tmp_path, "<p><![if !supportLists]>a<![endif]><!-- no --></p>").markdown == "a"


def test_html_broken_address_and_deep_nesting_do_not_fail_the_page(tmp_path):
    assert "kept" in web(tmp_path, '<a href="http://[x">kept</a><img src="http://[y">').markdown
    deep = web(tmp_path, "<p>top</p>" + "<div>" * 2000 + "bottom" + "</div>" * 2000)
    assert "top" in deep.markdown and "bottom" in deep.markdown
    assert any("too deeply" in warning for warning in deep.warnings)


def test_html_text_outside_body_and_title_over_logo_heading_are_kept(tmp_path):
    markdown = convert(tmp_path, "x.html", '<html><head><title>Report</title></head><body><h1><img src="https://e.org/l.png"></h1>'
                                           "<p>in</p></body></html><p>after</p>").markdown
    assert markdown.startswith("# Report\n") and "in" in markdown and "after" in markdown


def test_html_addresses_without_scheme_are_kept(tmp_path):
    assert web(tmp_path, '<img src="//e.org/a.png" alt="i"><a href="//e.org/b">b</a>').markdown == (
        "[Picture: i](https://e.org/a.png)[b](https://e.org/b)")


def test_html_lazy_image_uses_its_real_address(tmp_path):
    markdown = web(tmp_path, '<img src="data:image/gif;base64,R0lGOD" data-src="https://e.org/real.jpg" alt="photo">'
                             '<img data-src="javascript:x" alt="bad">').markdown
    assert "[Picture: photo](https://e.org/real.jpg)" in markdown and "javascript" not in markdown


# CSV

@pytest.mark.parametrize("text, first_row, last_row", [
    ("Name\tAge\tCity, Region\nAni\t12\tBandung, Jabar\n", "| Name | Age | City, Region |", "| Ani | 12 | Bandung, Jabar |"),
    ("Item;Price\nRice;10,5\nSugar;12,75\nTea;3,25\n", "| Item | Price |", "| Tea | 3,25 |"),
    ("sep=;\nName;Age\nAni;12\n", "| Name | Age |", "| Ani | 12 |"),
    ("Name\nAni\nBudi\n", "| Name |", "| Budi |"),
    ('"name", "city"\n"Ani", "Jakarta, DKI"\n', "| name | city |", "| Ani | Jakarta, DKI |"),
    ('name, city\nAni, "Jakarta, DKI"\n', "| name | city |", "| Ani | Jakarta, DKI |"),
    ("a,b,,\n\n1,2,,\n,,,\n", "| a | b |", "| 1 | 2 |"),
    ("id,text\n1," + "x" * 200_000 + "\n", "| id | text |", "| 1 | " + "x" * 200_000 + " |"),
])
def test_csv_columns(tmp_path, text, first_row, last_row):
    result = convert(tmp_path, "data.csv", text)
    lines = result.markdown.strip().split("\n")
    assert (lines[0], lines[-1]) == (first_row, last_row)
    assert all("sep=" in warning for warning in result.warnings)


def test_csv_titles_above_the_header_are_paragraphs(tmp_path):
    markdown = convert(tmp_path, "report.csv", "Sales 2024;;\nMade: 1, 2;;\n;;\nDate;Item;Qty\n1/1;Rice;10\n2/1;Tea;5\n").markdown
    assert markdown == "Sales 2024\n\nMade: 1, 2\n\n| Date | Item | Qty |\n| --- | --- | --- |\n| 1/1 | Rice | 10 |\n| 2/1 | Tea | 5 |\n"
    # A blank first header cell or a two-column header with a blank name is still the header.
    assert convert(tmp_path, "blank.csv", "name,\nAni,12\n").markdown.startswith("| name |  |\n| --- | --- |")


def test_csv_over_the_cell_limit_is_kept_as_text(tmp_path):
    source = tmp_path / "big.csv"
    source.write_bytes(b"a,b\n" + b"1,2\n" * 10)
    result = ConverterRouter(options=ConversionOptions(max_cells=5)).convert(source)
    assert result.markdown.startswith("```csv\na,b\n1,2\n")
    assert any("more than 20 cells" in warning for warning in result.warnings)


def test_table_cells_stay_readable_and_inside_the_row():
    assert pipe_table([["first_name", "R&D", "C:\\temp", "_x_", "&lt;", "a\\|b", "<i>"]]).splitlines()[0] == (
        "| first_name | R&D | C:\\temp | \\_x\\_ | &amp;lt; | a\\\\\\|b | \\<i> |")


# JSON, XML and encodings

def test_json_lines_are_not_reported_as_invalid(tmp_path):
    assert not convert(tmp_path, "log.json", '{"a":1}\n{"a":2}\n').warnings
    assert convert(tmp_path, "bad.json", '{"a":1}\n{"a":\n').warnings


def test_xml_declared_encoding_is_honoured(tmp_path):
    text = '<?xml version="1.0" encoding="ISO-8859-2"?>\n<r>Zażółć gęślą jaźń</r>'
    result = convert(tmp_path, "pl.xml", text.encode("iso-8859-2"))
    assert text in result.markdown and not result.warnings


def test_wrong_declaration_does_not_break_utf8_and_web_labels_are_wide(tmp_path):
    page = "<meta charset={}><p>{}</p>"
    assert convert(tmp_path, "a.html", page.format("iso-8859-1", "東京 café").encode("utf-8")).markdown == "東京 café"
    assert convert(tmp_path, "b.html", page.format("shift_jis", "①髙").encode("cp932")).markdown == "①髙"


@pytest.mark.parametrize("data, expected, warned", [
    ("Harga: €5 – “murah”\n".encode() * 20 + b"caf\xe9\n", "Harga: €5 – “murah”\n" * 20 + "café\n", "1 invalid"),
    ("Harga: €5 – “murah”\n".encode() * 20 + "€".encode()[:2], "Harga: €5 – “murah”\n" * 20 + "â‚", "invalid"),
    ("Biaya é\r\n".encode("utf-16-le") * 5, "Biaya é\r\n" * 5, "UTF-16-LE"),
    ("Biaya é\r\n".encode("utf-16-be") * 5, "Biaya é\r\n" * 5, "UTF-16-BE"),
    ("これは日本語のテキストです。東京都と大阪府の人口を比較します。".encode("euc_jp"), "これは日本語のテキストです。東京都と大阪府の人口を比較します。", "euc"),
])
def test_damaged_or_unmarked_encodings(data, expected, warned):
    text, warning = decode_text(data, "auto")
    assert text == expected and warned in warning


@pytest.mark.parametrize("label", ["hex", "rot13", "undefined", "idna", "punycode", "unicode_escape", "cp037"])
def test_a_declared_codec_that_is_no_text_encoding_is_ignored(tmp_path, label):
    source = tmp_path / "page.html"
    source.write_bytes(b'<meta charset="%s"><p>C:\\new and C:\\u0041</p>' % label.encode())
    assert ConverterRouter().convert(source).markdown.strip() == r"C:\new and C:\u0041"


def test_html_line_starts_stay_text_and_marked_data_tables_stay_tables(tmp_path):
    result = web(tmp_path, "<p># 5 apples</p><p>one<br>&gt; two</p><p>---</p>"
                           '<table role="table"><tr><td>a<table><tr><td>b</td><td>c</td></tr></table></td><td>d</td></tr></table>')
    assert "\\# 5 apples" in result.markdown and "\n\\> two" in result.markdown and "\n\\---" in result.markdown
    assert "<table><tr><td>b</td><td>c</td></tr>" in result.markdown and "<td>d</td>" in result.markdown


def test_notes_about_a_page_are_in_plain_words(tmp_path):
    result = web(tmp_path, '<p hidden>gone</p><p><a href="next.html">next</a><img src="none.png"></p>'
                           '<table><tr><td colspan="2">a</td></tr><tr><td>b</td><td>c</td></tr></table>')
    assert set(result.warnings) == {
        "Hidden parts of the page were left out.",
        "Some links lead to files beside the original page. They work only where those files are.",
        "A picture of this page was not found beside it, or its kind is not supported.",
        "A table with merged cells or a table inside was written as an HTML table."}
