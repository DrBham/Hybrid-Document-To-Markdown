"""The short search loops give what Beautiful Soup itself gives."""
import random
import re

from bs4 import BeautifulSoup
import pytest

from document_converter.converters import fast_html_search

QUERIES = ["p", "o:p", ["p", "li"], ("b",), {"td", "o:p"}, frozenset({"i"}), [], None, True, re.compile("^t"), ["p", re.compile("^l")], "nothing"]
OPTIONS = [{}, {"recursive": False}, {"limit": 2}, {"attrs": {"class": "x"}}, {"id": True}, {"string": "one"}]


def tree(seed):
    pick = random.Random(seed)

    def node(depth):
        if depth == 0 or pick.random() < .3:
            return pick.choice(["one", "two ", "<!-- c -->", "<br>", ""])
        name, extra = pick.choice(["p", "ul", "li", "b", "i", "td", "table", "o:p", "div"]), pick.choice(["", ' class="x"', ' id="k"'])
        return f"<{name}{extra}>" + "".join(node(depth - 1) for _ in range(pick.randrange(4))) + f"</{name}>"

    return BeautifulSoup("".join(node(5) for _ in range(6)), "html.parser")


@pytest.mark.parametrize("seed", range(12))
def test_searches_equal_the_originals(seed):
    soup = tree(seed)
    nodes = [soup, *random.Random(seed).sample(soup.find_all(True), 8)] if len(soup.find_all(True)) >= 8 else [soup]
    for node in nodes:
        for name in QUERIES:
            for options in OPTIONS:
                expected = list(map(id, fast_html_search._original_find_all(node, name, **options)))
                assert list(map(id, node.find_all(name, **options))) == list(map(id, node(name, **options))) == expected
                once = {key: value for key, value in options.items() if key != "limit"}
                assert node.find(name, **once) is fast_html_search._original_find(node, name, **once)
            for options in ({}, {"limit": 1}, {"attrs": {"class": "x"}}, {"id": True}):
                assert list(map(id, node.find_parents(name, **options))) == list(map(id, fast_html_search._original_find_parents(node, name, **options)))
                if "limit" not in options:
                    assert node.find_parent(name, **options) is fast_html_search._original_find_parent(node, name, **options)
        for text in node.find_all(string=True)[:5]:
            assert text.find_parent("p") is fast_html_search._original_find_parent(text, "p")
