"""Big files finish: the work grows with the size, and long steps say that they move on."""
import random

from bs4 import BeautifulSoup
from bs4.element import PageElement
from markdownify import MarkdownConverter
import openpyxl
import pytest

from document_converter.converters import html_converter, fast_html_search
from document_converter.core import progress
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
