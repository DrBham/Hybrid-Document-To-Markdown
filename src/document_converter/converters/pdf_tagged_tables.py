"""Tables of a tagged PDF: the document itself tells which text stands in which cell, also where no rules are drawn."""
from __future__ import annotations

import re

from .pdf_table_parts import TableCell, boxes_overlap
from .pdf_tables import TableBlock, count_header_rows, repair_wrapped_text
from .pdf_words import text_of_chars

_MAX_COLUMNS = 100
_COLUMN_LENGTH = 1000  # characters
_PARAGRAPH_LENGTH = 300
_SECTION_NUMBER_PATTERN = re.compile(r"\d{1,2}(?:\.\d{1,2})+\.?")  # "1.2."


def apply_tagged_tables(page, page_number, words, ruled_tables, tags, tag_reader) -> list[TableBlock]:
    """The tables of a page: the ruled ones, and the tagged ones in the place of those that put text into other cells."""
    chars_by_table: dict[int, dict] = {}
    for char in page.chars:
        tag = tags.get(char.get("mcid"))
        if tag is not None and tag.table:
            chars_by_table.setdefault(tag.table, {}).setdefault(tag.row, {}).setdefault(tag.cell, []).append(char)
    for tag in tags.values():
        chars_by_table.pop(tag.outer_table, None)  # a table that holds others only arranges the page
    tables = list(ruled_tables)
    for number, rows in chars_by_table.items():
        rows = {row: cells for row, cells in rows.items() if any(_has_text(chars) for chars in cells.values())}
        rows_of_cells = [cells for cells in rows.values() if sum(_has_text(chars) for chars in cells.values()) > 1]
        if not rows_of_cells:
            continue  # a box around text
        if len(rows_of_cells) == 1 and _only_places_text(rows_of_cells[0], tag_reader.has_rows_of_cells(number)):
            continue
        rows = dict(sorted(rows.items(), key=lambda item: _box_around(item[1].values())[1]))
        box = _box_around([chars for cells in rows.values() for chars in cells.values()])
        in_same_place = [table for table in tables if boxes_overlap(table.bbox, box)]
        if len(in_same_place) == 1 and _has_same_cells(in_same_place[0], rows):
            table = in_same_place[0]
        else:
            table = _build_table(page, page_number, words, rows, box, tags, tag_reader)
            if table is None:
                continue
            tables = [other for other in tables if other not in in_same_place] + [table]
        table.part, table.first_row, table.last_row = number, next(iter(rows)), next(reversed(rows))
    return sorted(tables, key=lambda table: table.bbox[1])


def _only_places_text(cells, has_other_rows):
    """Whether the only row with text puts parts of the page beside each other: columns of text, or a heading."""
    texts = ["".join(char["text"] for char in chars).strip() for chars in cells.values()]
    if sum(len(text) > _COLUMN_LENGTH for text in texts) > 1:
        return True
    return not has_other_rows and any(
        len(text) > _PARAGRAPH_LENGTH or _SECTION_NUMBER_PATTERN.fullmatch(text) for text in texts)


def _has_text(chars):
    return any(char["text"].strip() for char in chars)


def _box_around(groups):
    chars = [char for chars in groups for char in chars if char["text"].strip()]
    return (min(char["x0"] for char in chars), min(char["top"] for char in chars),
            max(char["x1"] for char in chars), max(char["bottom"] for char in chars))


def _has_same_cells(table, rows):
    """Whether a ruled table holds the text of every tagged cell in a cell of its own."""
    boxes = [cell.bbox for row in table.rows for cell in row if cell.bbox]
    used = set()
    for cells in rows.values():
        for chars in cells.values():
            places = set()
            for char in chars:
                if char["text"].strip():
                    x, y = (char["x0"] + char["x1"]) / 2, (char["top"] + char["bottom"]) / 2
                    places.add(next((index for index, (x0, top, x1, bottom) in enumerate(boxes)
                                     if x0 <= x < x1 and top <= y < bottom), None))
            if len(places) > 1 or None in places or places & used:
                return False
            used |= places
    return True


def _build_table(page, page_number, words, rows, box, tags, tag_reader):
    """The block of a tagged table, or None when its cells do not stand where a table has them."""
    grid, column_count = _place_cells(rows, tag_reader)
    if not 1 < column_count <= _MAX_COLUMNS:
        return None
    lefts = [[] for _ in range(column_count)]
    row_boxes = []
    for row, cells in zip(rows.values(), grid):
        placed = [(column, _box_around([row[number]])) for number, column, _colspan, _rowspan in cells
                  if _has_text(row.get(number, ()))]
        if any(box[2] > next_box[0] + 1 for (_column, box), (_next_column, next_box) in zip(placed, placed[1:])):
            return None
        for column, cell_box in placed:
            lefts[column].append(cell_box[0])
        row_boxes.append(_box_around(row.values()))
    if any(upper[1] + 0.5 * (upper[3] - upper[1]) > lower[1] for upper, lower in zip(row_boxes, row_boxes[1:])):
        return None
    edges = [box[0]]
    for column_lefts in lefts[1:]:
        edges.append(max(edges[-1], min(column_lefts) - 1 if column_lefts else edges[-1]))
    edges.append(max(edges[-1], box[2]) + 1)
    tops = [row_box[1] for row_box in row_boxes] + [box[3] + 1]
    blocks = []
    for index, (row, cells) in enumerate(zip(rows.values(), grid)):
        block_row = []
        for number, column, colspan, rowspan in cells:
            right = edges[min(column + colspan, column_count)]
            cell_box = (edges[column], tops[index], right, tops[min(index + rowspan, len(rows))])
            text = _cell_text(row.get(number, ()), edges[column], right, words, tags)
            block_row.append(TableCell(text, colspan, rowspan, cell_box))
        blocks.append(block_row)
    geometry = {"page": page_number, "bbox": list(box),
                "cells": [list(cell.bbox) for row in blocks for cell in row],
                "rows": [[cell.text for cell in row] for row in blocks]}
    return TableBlock(page_number, page.height, box, tuple(edges), blocks, geometry, segments=[geometry],
                      header_row_count=count_header_rows(blocks))


def _place_cells(rows, tag_reader):
    """([(number of the cell, column, colspan, rowspan)] for every row, number of columns)."""
    grid = []
    rows_left = {}  # {column: rows that a cell from above still covers}
    for row, chars_by_cell in rows.items():
        cells = tag_reader.cells_of_row(row)
        if not {number for number, _colspan, _rowspan in cells}.issuperset(chars_by_cell):
            cells = [(number, 1, 1) for number in chars_by_cell]
        placed, column, new_rows_left = [], 0, {}
        for number, colspan, rowspan in cells:
            while rows_left.get(column):
                column += 1
            placed.append((number, column, colspan, rowspan))
            new_rows_left.update(dict.fromkeys(range(column, column + colspan), rowspan))
            column += colspan
        rows_left = {column: count - 1 for column, count in {**rows_left, **new_rows_left}.items() if count > 1}
        grid.append(placed)
    column_count = max(column + colspan for placed in grid for _number, column, colspan, _rowspan in placed)
    for placed in grid:  # a row that ends early gets empty cells
        end = max((column + colspan for _number, column, colspan, _rowspan in placed), default=0)
        if not any(colspan > 1 or rowspan > 1 for cells in grid for _number, _column, colspan, rowspan in cells):
            placed += [(None, column, 1, 1) for column in range(end, column_count)]
    return grid, column_count


def _cell_text(chars, left, right, words, tags):
    """The text of a cell: one line for every paragraph, and the line breaks that the author made."""
    paragraphs: dict[int, list] = {}
    for char in chars:
        paragraphs.setdefault(tags[char["mcid"]].block, []).append(char)
    texts = []
    for paragraph in paragraphs.values():
        if _has_text(paragraph):
            _x0, top, _x1, bottom = _box_around([paragraph])
            texts.append(repair_wrapped_text(text_of_chars(paragraph), (left, top, right, bottom), words)[0])
    return "\n".join(texts)
