"""The structure that office programs save in a PDF: what is a heading, a list item, a table cell or a paragraph.

Such a "tagged" PDF holds a tree of its parts. Every character carries the number of its mark on the page, and the page
knows for each number the part that it belongs to.
"""
from __future__ import annotations

import re
from collections import Counter
from contextlib import suppress
from dataclasses import dataclass

_BLOCK_KINDS = {"P", "LI", "TD", "TH", "TOCI", "Caption", "BlockQuote", "Note", "FENote", "Title", "Div", "Formula"}
_MAX_DEPTH = 60  # a damaged tree can lead in circles


@dataclass(frozen=True, slots=True)
class TextTag:
    """The part of the document that some text belongs to."""

    block: int  # the same number for all text of a paragraph, also on the next page
    level: int = 0  # of a heading; 0 for other text
    is_list_item: bool = False
    cell: int = 0  # the number of the table cell around it, and of its row and table; 0 outside a table
    row: int = 0
    table: int = 0
    outer_table: int = 0  # of the table that holds this one in a cell


class TagReader:
    """Finds the tags of the text on the pages of a PDF; a document without them has none."""

    def __init__(self, document):
        from pdfminer.data_structures import NumberTree
        from pdfminer.pdftypes import resolve1
        self._tag_by_part: dict[int, TextTag | None] = {}
        self._parts_by_page: dict[int, object] = {}
        self._part_by_row: dict[int, object] = {}
        self._part_by_table: dict[int, object] = {}
        self._role_map = {}
        with suppress(AttributeError, KeyError, TypeError, ValueError, RecursionError):
            tree = resolve1(document.doc.catalog["StructTreeRoot"])
            self._role_map = resolve1(tree.get("RoleMap")) or {}
            self._parts_by_page = dict(NumberTree(tree["ParentTree"]).values)

    def read_page(self, page) -> dict[int, TextTag]:
        """{number of a mark on the page: tag of its text}"""
        from pdfminer.pdftypes import resolve1
        number = resolve1(page.page_obj.attrs.get("StructParents"))
        parts = resolve1(self._parts_by_page.get(number)) if isinstance(number, int) else None
        if not isinstance(parts, list):
            return {}
        tags = {mark: self._find_tag(part) for mark, part in enumerate(parts)}
        return {mark: tag for mark, tag in tags.items() if tag is not None}

    def _find_tag(self, part) -> TextTag | None:
        """The tag of the text in a part of the tree, from this part and those around it."""
        from pdfminer.pdftypes import resolve1
        number = getattr(part, "objid", None)
        if number is None:
            return None
        if number in self._tag_by_part:
            return self._tag_by_part[number]
        facts: dict[str, int] = {}
        with suppress(AttributeError, KeyError, TypeError, ValueError):
            around = part
            for _ in range(_MAX_DEPTH):
                attributes = resolve1(around)
                if not isinstance(attributes, dict) or "S" not in attributes:
                    break
                kind = self._kind(attributes["S"])
                if kind == "TR":
                    self._part_by_row[around.objid] = around
                elif kind == "Table":
                    self._part_by_table[around.objid] = around
                self._add_facts(facts, kind, around.objid)
                around = attributes["P"]
        tag = self._tag_by_part[number] = TextTag(**facts) if "block" in facts else None
        return tag

    def has_rows_of_cells(self, table) -> bool:
        """Whether at least two rows of a table have more than one cell, on whatever page they are."""
        from pdfminer.pdftypes import resolve1
        found = 0
        with suppress(AttributeError, KeyError, TypeError, ValueError):
            for part in self._parts_in(self._part_by_table[table]):
                is_row = self._kind(resolve1(part)["S"]) == "TR"
                for row in [part] if is_row else self._parts_in(part):  # a table can keep its rows in groups
                    kinds = [self._kind(resolve1(cell)["S"]) for cell in self._parts_in(row)]
                    found += sum(kind in ("TD", "TH") for kind in kinds) > 1
                    if found == 2:
                        return True
            return False
        return True

    @staticmethod
    def _parts_in(part) -> list:
        from pdfminer.pdftypes import resolve1
        parts = resolve1(resolve1(part).get("K"))
        return parts if isinstance(parts, list) else [] if parts is None else [parts]

    def cells_of_row(self, row) -> list[tuple[int, int, int]]:
        """(number, columns, rows) of every cell in a row of a table, in order; the last two tell how many it covers."""
        from pdfminer.pdftypes import resolve1
        cells = []
        with suppress(AttributeError, KeyError, TypeError, ValueError):
            for part in self._parts_in(self._part_by_row[row]):
                attributes = resolve1(part)
                if isinstance(attributes, dict) and self._kind(attributes["S"]) in ("TD", "TH"):
                    layouts = resolve1(attributes.get("A"))
                    spans = {}
                    for layout in layouts if isinstance(layouts, list) else [layouts]:
                        spans.update(resolve1(layout) if isinstance(resolve1(layout), dict) else {})
                    cells.append((getattr(part, "objid", 0), *(
                        max(1, min(int(resolve1(spans.get(name, 1))), 100)) for name in ("ColSpan", "RowSpan"))))
        return cells

    def _kind(self, name) -> str:
        """The standard name of a kind of part; a program may use names of its own."""
        from pdfminer.pdftypes import resolve1
        kind = resolve1(name).name
        for _ in range(5):
            standard = resolve1(self._role_map.get(kind))
            if standard is None or standard.name == kind:
                break
            kind = standard.name
        return kind

    @staticmethod
    def _add_facts(facts, kind, number):
        """Add what a part says about the text inside it; the parts come from the inside to the outside."""
        level = re.fullmatch(r"H([1-6]?)", kind)
        if "block" not in facts and (level or kind in _BLOCK_KINDS):
            facts["block"] = number
            if level:
                facts["level"] = int(level[1] or 1)
            elif kind == "Title":
                facts["level"] = 1
        if "cell" in facts:
            if kind == "TR":
                facts.setdefault("row", number)
            elif kind == "Table":
                facts["outer_table" if "table" in facts else "table"] = number
        elif kind in ("TD", "TH"):
            facts["cell"] = number
        elif kind == "LI":
            facts["is_list_item"] = True


def main_tag(chars, tags) -> TextTag | None:
    """The tag of most characters of a line."""
    counts = Counter(tags.get(char.get("mcid")) for char in chars if char["text"].strip())
    return counts.most_common(1)[0][0] if counts else None
