"""Search a Beautiful Soup tree by tag name without its general matching rules.

Most of the time of a conversion through HTML went into these searches. Importing this module
puts the short loops below in front of the originals, which still answer every other search.
"""
from bs4.builder._htmlparser import BeautifulSoupHTMLParser
from bs4.element import PageElement, ResultSet, Tag

from ..core import progress

_find, _find_all = Tag.find, Tag.find_all
_find_parent, _find_parents = PageElement.find_parent, PageElement.find_parents
_end_tag = BeautifulSoupHTMLParser.handle_endtag


def _names(name):
    """The tag names to look for, or None where the original has to decide."""
    if type(name) is str:
        return None if ":" in name else (name,)
    if type(name) in {list, tuple, set, frozenset} and name and all(type(one) is str and ":" not in one for one in name):
        return name if len(name) < 5 else frozenset(name)
    return None


def _below(root, names, only_first):
    found = []
    if root.contents:
        node, stop = root.contents[0], root._last_descendant(accept_self=True).next_element
        while node is not stop and node is not None:
            if node.name in names:  # the name of a text is None
                found.append(node)
                if only_first:
                    break
            node = node.next_element
    return found


def find(self, name=None, attrs=None, recursive=True, string=None, **kwargs):
    if recursive and not attrs and string is None and not kwargs and (names := _names(name)):
        found = _below(self, names, True)
        return found[0] if found else None
    return _find(self, name, attrs, recursive, string, **kwargs)


def find_all(self, name=None, attrs=None, recursive=True, string=None, limit=None, **kwargs):
    if recursive and not attrs and string is None and not limit and not kwargs and (names := _names(name)):
        return ResultSet(None, _below(self, names, False))
    return _find_all(self, name, attrs, recursive, string, limit, **kwargs)


def find_parent(self, name=None, attrs=None, **kwargs):
    if not attrs and not kwargs and (names := _names(name)):
        node = self.parent
        while node is not None and node.name not in names:
            node = node.parent
        return node
    return _find_parent(self, name, attrs, **kwargs)


def find_parents(self, name=None, attrs=None, limit=None, **kwargs):
    if not attrs and not limit and not kwargs and (names := _names(name)):
        return ResultSet(None, [node for node in self.parents if node.name in names])
    return _find_parents(self, name, attrs, limit, **kwargs)


def index(self, element):
    """The place of a child, looked for around the last one asked for: most callers go from child to child."""
    contents = self.contents
    count = len(contents)
    below = min(self.__dict__.get("_asked", 0), count - 1)
    above = below + 1
    while below >= 0 or above < count:
        if below >= 0:
            if contents[below] is element:
                self._asked = below
                return below
            below -= 1
        if above < count:
            if contents[above] is element:
                self._asked = above
                return above
            above += 1
    raise ValueError("Tag.index: element not in tag")


def handle_endtag(self, tag, check_already_closed=True):
    """Only an end tag such as </br> can repeat one of the thousands of <br> the parser has closed itself."""
    self._ended = self.__dict__.get("_ended", 0) + 1
    if self._ended % 5000 == 0:
        progress.still_working()
    if tag in (self.soup.builder.empty_element_tags or (tag,)):
        _end_tag(self, tag, check_already_closed)
    else:
        self.soup.handle_endtag(tag)


BeautifulSoupHTMLParser.handle_endtag = handle_endtag
Tag.find, Tag.find_all, Tag.__call__, Tag.index = find, find_all, find_all, index
PageElement.find_parent, PageElement.find_parents = find_parent, find_parents
