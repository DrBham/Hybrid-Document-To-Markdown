"""Big files finish: the work grows with the size, and long steps say that they move on."""
import random
from zipfile import ZipFile

from bs4 import BeautifulSoup
from bs4.element import PageElement
from markdownify import MarkdownConverter
import openpyxl
import pytest

from document_converter.converters import html_converter, fast_html_search
from document_converter.core import progress
from document_converter.core.models import UnsupportedSource
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter


def convert(source):
    return ConverterRouter(options=ConversionOptions()).convert(source)


def steps_of(source):
    steps = []
    progress.listen(lambda done, total: steps.append((done, total)))
    try:
        return convert(source), steps
    finally:
        progress.listen(None)


def book(path, chapters):
    names = [f"c{number}.xhtml" for number in range(len(chapters))]
    with ZipFile(path, "w") as archive:
        archive.writestr("META-INF/container.xml", '<container><rootfiles><rootfile full-path="b.opf"/></rootfiles></container>')
        archive.writestr("b.opf", '<package xmlns:dc="http://purl.org/dc/elements/1.1/"><metadata><dc:title>Book</dc:title></metadata><manifest>'
                         + "".join(f'<item id="{name}" href="{name}"/>' for name in names) + "</manifest><spine>"
                         + "".join(f'<itemref idref="{name}"/>' for name in names) + "</spine></package>")
        for name, body in zip(names, chapters):
            archive.writestr(name, f"<html><head><title>x</title></head><body>{body}</body></html>")
    return path


def test_each_chapter_of_a_book_converts_and_reports_on_its_own(tmp_path):
    chapters = ["<h1>One</h1><p>a <b>b</b></p>", "loose text", "<ul><li>x</li></ul>", "", "<p>1 &lt; 2</p>" + "<div>" * 3000 + "deep",
                '<p><a href="javascript:x()">y</a><script>alert(1)</script></p>']
    result, steps = steps_of(book(tmp_path / "x.epub", chapters))
    assert result.markdown.startswith("# Book\n\n# One\n\na **b**\n\nloose text\n\n- x\n\n1 < 2")
    assert "deep" in result.markdown and "javascript" not in result.markdown and "alert" not in result.markdown
    counted = list(dict.fromkeys(steps))
    assert [step for step in counted if step[1] == 12] == [(number, 12) for number in range(1, 13)]


def test_a_page_cannot_name_the_mark_between_parts(tmp_path):
    source = tmp_path / "x.html"
    source.write_text("<p>a</p><!--part--><p>b</p>", encoding="utf-8")
    assert convert(source).markdown == "a\n\nb"
    assert html_converter.PART_SEPARATOR not in convert(source).markdown


def test_a_damaged_book_is_named(tmp_path):
    source = book(tmp_path / "x.epub", ["<p>text</p>" * 50])
    source.write_bytes(source.read_bytes()[:-60])
    with pytest.raises(UnsupportedSource, match="damaged"):
        convert(source)


@pytest.mark.parametrize("seed", range(30))
def test_the_writer_gives_what_markdownify_gives(seed):
    pick = random.Random(seed)

    def node(depth):
        if depth == 0 or pick.random() < .35:
            return pick.choice(["one", " two ", "\n", " ", "a_b*", "<br>", "<!-- c -->", "x\n y"])
        name = pick.choice(["p", "ul", "ol", 'ol start="4"', "li", "li", "b", "h2", "code", "pre", "blockquote", "table", "tr", "tr", "td", "th", "div"])
        return f"<{name}>" + "".join(node(depth - 1) for _ in range(pick.randrange(5))) + f"</{name.split()[0]}>"

    page = "".join(node(6) for _ in range(8))
    expected = MarkdownConverter(heading_style="atx", bullets="-").convert_soup(BeautifulSoup(page, "html.parser"))
    assert html_converter.BaseMarkdownWriter(bullets="-").convert_soup(BeautifulSoup(page, "html.parser")) == expected


def test_list_items_are_counted_once_per_list(monkeypatch, tmp_path):
    search = PageElement.find_previous_siblings

    def watched(self, name=None, *args, **options):
        assert name != "li", "searches all earlier items for each item"
        return search(self, name, *args, **options)

    monkeypatch.setattr(PageElement, "find_previous_siblings", watched)
    source = tmp_path / "x.html"
    items = "".join(f"<li>i{number}</li>" for number in range(300))
    source.write_text(f"<ol>{items}</ol><table><tr><td><ol>{items}</ol></td></tr><tr><td>b</td></tr></table>", encoding="utf-8")
    markdown = convert(source).markdown
    assert "\n300. i299" in markdown and "<br>300. i299" in markdown


def test_a_child_is_found_from_the_place_of_the_last_one():
    soup = BeautifulSoup("<p>" + "<b>x</b><i>y</i>" * 40 + "</p>", "html.parser")
    paragraph, pick = soup.p, random.Random(3)
    for _ in range(300):
        child = pick.choice(paragraph.contents)
        assert paragraph.contents[paragraph.index(child)] is child
        if pick.random() < .2:
            child.extract()
            with pytest.raises(ValueError):
                paragraph.index(child)


def test_end_tags_do_not_search_the_void_tags_before_them(monkeypatch):
    searched = []
    original = fast_html_search._original_handle_endtag
    monkeypatch.setattr(fast_html_search, "_original_handle_endtag", lambda *args: (searched.append(args[1]), original(*args)))
    soup = BeautifulSoup("<p>a<br>b</br><img src='x'><b>c</b></p>" * 3, "html.parser")
    assert len(soup("p")) == 3 and set(searched) == {"br", "img"}


def test_long_steps_give_signs_of_life(tmp_path):
    page = tmp_path / "x.html"
    page.write_text("<p>a</p>" * 6000, encoding="utf-8")
    assert len(steps_of(page)[1]) >= 5
    workbook = openpyxl.Workbook()
    workbook.active.append(["a", 1])
    workbook.create_sheet("Two").append(["b", 2])
    workbook.save(tmp_path / "x.xlsx")
    assert (1, 2) in steps_of(tmp_path / "x.xlsx")[1]
