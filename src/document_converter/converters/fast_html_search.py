"""Makes searches by tag name in Beautiful Soup faster.

Most of the time of a conversion through HTML went into these searches. Importing this module replaces the methods of
Beautiful Soup by the short loops below; the original methods still answer every other kind of search.
"""
from bs4.builder._htmlparser import BeautifulSoupHTMLParser
from bs4.element import PageElement, ResultSet, Tag

from ..core import progress

_original_find, _original_find_all = Tag.find, Tag.find_all
_original_find_parent, _original_find_parents = PageElement.find_parent, PageElement.find_parents
_original_handle_endtag = BeautifulSoupHTMLParser.handle_endtag


def _plain_tag_names(name):
    """The tag names to look for, or None where the original has to decide."""
    if type(name) is str:
        return None if ":" in name else (name,)
    is_collection = type(name) in {list, tuple, set, frozenset}
    if is_collection and name and all(type(tag_name) is str and ":" not in tag_name for tag_name in name):
        return name if len(name) < 5 else frozenset(name)  # a few are found faster in a list than in a set
    return None


def _find_descendants(root, names, only_first):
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
    if recursive and not attrs and string is None and not kwargs and (names := _plain_tag_names(name)):
        found = _find_descendants(self, names, True)
        return found[0] if found else None
    return _original_find(self, name, attrs, recursive, string, **kwargs)


def find_all(self, name=None, attrs=None, recursive=True, string=None, limit=None, **kwargs):
    if recursive and not attrs and string is None and not limit and not kwargs and (names := _plain_tag_names(name)):
        return ResultSet(None, _find_descendants(self, names, False))
    return _original_find_all(self, name, attrs, recursive, string, limit, **kwargs)


def find_parent(self, name=None, attrs=None, **kwargs):
    if not attrs and not kwargs and (names := _plain_tag_names(name)):
        node = self.parent
        while node is not None and node.name not in names:
            node = node.parent
        return node
    return _original_find_parent(self, name, attrs, **kwargs)


def find_parents(self, name=None, attrs=None, limit=None, **kwargs):
    if not attrs and not limit and not kwargs and (names := _plain_tag_names(name)):
        return ResultSet(None, [node for node in self.parents if node.name in names])
    return _original_find_parents(self, name, attrs, limit, **kwargs)


def index(self, element):
    """The place of a child, searched from the last one found outwards: most callers go from child to child."""
    contents = self.contents
    count = len(contents)
    lower = min(self.__dict__.get("_last_found_index", 0), count - 1)
    upper = lower + 1
    while lower >= 0 or upper < count:
        if lower >= 0:
            if contents[lower] is element:
                self._last_found_index = lower
                return lower
            lower -= 1
        if upper < count:
            if contents[upper] is element:
                self._last_found_index = upper
                return upper
            upper += 1
    raise ValueError("Tag.index: element not in tag")


def handle_endtag(self, tag, check_already_closed=True):
    """Only an end tag such as </br> can repeat one of the thousands of <br> the parser has closed itself."""
    self._end_tag_count = self.__dict__.get("_end_tag_count", 0) + 1
    if self._end_tag_count % 5000 == 0:
        progress.still_working()
    if tag in (self.soup.builder.empty_element_tags or (tag,)):
        _original_handle_endtag(self, tag, check_already_closed)
    else:
        self.soup.handle_endtag(tag)


BeautifulSoupHTMLParser.handle_endtag = handle_endtag
Tag.find, Tag.find_all, Tag.__call__, Tag.index = find, find_all, find_all, index
PageElement.find_parent, PageElement.find_parents = find_parent, find_parents
