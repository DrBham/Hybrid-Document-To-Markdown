"""PDF tables: ruled grids, tables aligned by white space, and their Markdown."""
from __future__ import annotations

from bisect import bisect_left, bisect_right
from dataclasses import dataclass, field
from functools import cache
import html
import json
import re
import statistics

from ..core.markdown_escaping import code_fence, metadata_section, pipe_table as pipe_table
from .pdf_text import BULLET_CHARACTERS, LIST_MARKER_PATTERN, font_style, join_lines
from .pdf_words import cell_texts

@dataclass
class _Cell:
    text: str
    colspan: int = 1
    rowspan: int = 1
    bbox: tuple[float, float, float, float] | None = None
    media_tokens: list[str] = field(default_factory=list)


@dataclass
class TableBlock:
    page: int
    page_height: float
    bbox: tuple[float, float, float, float]
    columns: tuple[float, ...]
    rows: list[list[_Cell]]
    geometry: dict
    repair_count: int = 0
    suppressed: bool = False
    merged_into: TableBlock | None = None
    segments: list[dict] = field(default_factory=list)
    headers: int = 1  # rows of headings
    text: str = ""  # finished Markdown of a table whose rows are not drawn

    def root(self) -> TableBlock:
        return self.merged_into.root() if self.merged_into is not None else self


_PLAIN_NUMBER = re.compile(r"[\d.,:/%+$€£()-]+")


def _repair_cell_text(value: str, full=None) -> tuple[str, int]:
    """Repair line wraps that split one structured token inside a table cell.

    Stacked values ("73.2", "76.4") and sentences or labels that end a line are
    separate lines, not halves of one token, so they are never glued together.
    ``full`` tells for each line whether it reaches the side of the cell: digits are only broken there, or inside code.
    """
    lines = value.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    if len(lines) < 2:
        return value, 0
    repaired = lines[0]
    changes = 0
    for number, right in enumerate(lines[1:]):
        left = repaired.rstrip()
        right_stripped = right.lstrip()
        if not left or not right_stripped:
            repaired += "\n" + right
            continue
        left_token, right_token = left.split()[-1], right_stripped.split()[0]
        left_char, right_char = left[-1], right_stripped[0]
        stacked = _PLAIN_NUMBER.fullmatch(left_token) or _PLAIN_NUMBER.fullmatch(right_token)
        structured = len(left_token) > 5 and re.search(r"[._:@=/{\"]", left_token[:-1])
        digit_fragment = left_char.isdigit() and right_char.isdigit() and not _PLAIN_NUMBER.fullmatch(left_token) and (
            not full or full[number] or structured)
        punctuation_fragment = (
            left_char in "_@={[("
            or (left_char in ".:" and structured and (right_char.islower() or right_char.isdigit()))
            or (left_char in "-/" and len(left_token) > 1 and left_token[-2:] not in {",-", ".-"})  # a price: "Rp 5.000,-"
            or right_char in ",;)]}"
            or (right_char in "._:@=" and not stacked)
        )
        if digit_fragment or punctuation_fragment:
            repaired = left + right_stripped
            changes += 1
        else:
            repaired += "\n" + right
    return repaired, changes


def _cell_lines(cell, words):
    x0, top, x1, bottom = cell
    return group_words_into_rows([w for w in words if x0 <= (w["x0"] + w["x1"]) / 2 < x1 and top <= (w["top"] + w["bottom"]) / 2 < bottom])


def _by_baselines(value, lines):
    """The text of a cell with the words of several sizes on one line in their order; their tops differ."""
    same = len(lines) <= value.count("\n") and sorted(c for line in lines for w in line for c in w["text"]) == sorted("".join(value.split()))
    return "\n".join(" ".join(w["text"] for w in line) for line in lines) if same else value


def _line_rooms(value, cell, lines):
    """The lines of words in a cell, each with the width it leaves free; nothing when they are not the lines of its text."""
    if len(lines) != value.count("\n") + 1:
        return []
    x0, _top, x1, _bottom = cell
    left, right = min(line[0]["x0"] for line in lines), max(line[-1]["x1"] for line in lines)
    height = statistics.median(w["bottom"] - w["top"] for line in lines for w in line)
    room = x1 - x0 - 2 * max(0, min(left - x0, x1 - right, 0.8 * height))
    return [(line, room - line[-1]["x1"] + line[0]["x0"]) for line in lines]


def _unwrapped(value, lines):
    """The text of a cell with the lines joined that only end because the next word did not fit."""
    texts = value.split("\n")
    joined = texts[0]
    for (line, room), (after, _room), text in zip(lines, lines[1:], texts[1:]):
        word = after[0]
        needed = 0.2 * (word["bottom"] - word["top"]) + word["x1"] - word["x0"]
        numbers = _PLAIN_NUMBER.fullmatch(line[-1]["text"]) and _PLAIN_NUMBER.fullmatch(word["text"])
        if needed < room or numbers or word["text"] in BULLET_CHARACTERS or LIST_MARKER_PATTERN.match(text + " "):
            joined += "\n" + text
        else:
            joined = join_lines(joined, text)
    return joined


def _same_columns(first: TableBlock, second: TableBlock) -> bool:
    return len(first.columns) == len(second.columns) and all(
        abs(left - right) <= 3.0
        for left, right in zip(first.columns, second.columns)
    )


def _row_text(row: list[_Cell]) -> tuple[str, ...]:
    return tuple(" ".join(cell.text.split()).casefold() for cell in row)


def _repeated_header(first: TableBlock, second: TableBlock) -> bool:
    if not first.root().rows or not second.rows:
        return False
    original = _row_text(first.root().rows[0])
    candidate = _row_text(second.rows[0])
    return bool(original) and original == candidate and any(original)


def _continuation_row(previous: list[_Cell], current: list[_Cell]) -> bool:
    if len(previous) != len(current):
        return False
    previous_text = [cell.text.strip() for cell in previous]
    current_text = [cell.text.strip() for cell in current]
    if current_text and not current_text[0] and any(current_text[1:]):
        return True
    return any(
        left and right and left.rstrip().endswith(("/", "-", "_", ":", ","))
        for left, right in zip(previous_text, current_text)
    ) and any(not value for value in current_text)


def _join_fragments(left: str, right: str) -> str:
    left, right = left.rstrip(), right.lstrip()
    if not left:
        return right
    if not right:
        return left
    repaired, changes = _repair_cell_text(left + "\n" + right)
    return repaired if changes else left + " " + right


def _merge_table(root: TableBlock, continuation: TableBlock) -> None:
    if root.rows and continuation.rows and _continuation_row(
        root.rows[-1], continuation.rows[0]
    ):
        previous = root.rows[-1]
        current = continuation.rows.pop(0)
        for left, right in zip(previous, current):
            left.text = _join_fragments(left.text, right.text)
    root.rows.extend(continuation.rows)
    root.segments.append(continuation.geometry)
    root.repair_count += continuation.repair_count
    continuation.suppressed = True
    continuation.merged_into = root


def join_continued_tables(pages) -> int:
    joined = 0
    for previous_page, current_page in zip(pages, pages[1:]):
        if not previous_page.tables or not current_page.tables:
            continue
        previous = previous_page.tables[-1]
        current = current_page.tables[0]
        if (
            previous.bbox[3] < previous.page_height * 0.80
            or current.bbox[1] > current.page_height * 0.20
            or not _same_columns(previous, current)
            or _repeated_header(previous, current)
        ):
            continue
        _merge_table(previous.root(), current)
        joined += 1
    return joined


def render_table(table: TableBlock, metadata_mode: str) -> str:
    if table.text:
        return table.text
    if metadata_mode != "embedded" and not any(cell.colspan > 1 or cell.rowspan > 1 or cell.media_tokens
                                               for row in table.rows for cell in row):
        return _pipe([[cell.text for cell in row] for row in table.rows])
    content = ["<table>"]
    for number, row in enumerate(table.rows):
        cells = []
        tag = "th" if number < table.headers else "td"
        for cell in row:
            text = "<br>".join(html.escape(cell.text).splitlines())  # a bare "\r" would end the HTML in a viewer
            if cell.media_tokens:
                separator = "<br>" if text else ""
                text += separator + "<br>".join(cell.media_tokens)
            spans = (f' colspan="{cell.colspan}" rowspan="{cell.rowspan}"'
                     if cell.colspan > 1 or cell.rowspan > 1 else "")
            cells.append(f"<{tag}{spans}>{text}</{tag}>")
        content.append("<tr>" + "".join(cells) + "</tr>")
    content.append("</table>")
    if metadata_mode == "embedded":
        geometry = table.geometry if len(table.segments) == 1 else {
            "pages": [segment["page"] for segment in table.segments],
            "segments": table.segments,
        }
        content.append(metadata_section(
            "Table source geometry",
            code_fence(json.dumps(geometry, ensure_ascii=False), "json"),
            "pdf-table-geometry",
        ))
    return "\n".join(content)


def _without_white(page, height=0):
    """The page without the boxes nobody can see that are taller than ``height``."""
    def visible(obj):
        if obj["bottom"] - obj["top"] < height:
            return True
        # White boxes without an outline sit behind pasted text; nobody sees a grid there.
        if obj.get("stroke") or not obj.get("fill"):
            return True
        color = obj.get("non_stroking_color")
        color = tuple(color) if isinstance(color, (list, tuple)) else (color,)
        return color not in {(1,), (1, 1, 1), (0, 0, 0, 0)}

    drawn = page.filter(visible)
    drawn._objects = {kind: list(filter(visible, items)) if kind in ("rect", "curve") else items
                      for kind, items in page.objects.items()}
    return drawn


def _ruled_tables(page, drawn, words):
    """Tables from drawn lines, without the grids that only decorate or cut through text."""
    from pdfplumber.table import Table

    middles = sorted([((w["top"] + w["bottom"]) / 2, w["x0"], w["x1"]) for w in words])
    heights = [y for y, _x0, _x1 in middles]
    found = []
    for table in drawn.find_tables():
        cells = []
        for row in table.rows:
            line = [cell for cell in row.cells if cell is not None]
            for cell in line:
                last = cells[-1] if cells else None
                # A word running across a cell edge shows that edge is not a border.
                if last and cell is not line[0] and last[1::2] == cell[1::2] and last[2] == cell[0] and any(
                    x0 < cell[0] - 1 and x1 > cell[0] + 1
                    for _y, x0, x1 in middles[bisect_right(heights, cell[1]):bisect_left(heights, cell[3])]
                ):
                    cells[-1] = (last[0], last[1], cell[2], cell[3])
                else:
                    cells.append(cell)
        cells = _joined_lines(cells, words)
        if _nested(cells):
            cells = _cut_around(cells, words)
        found.append((Table(page, cells), _nested(cells)))
    strips = [table.cells for table, _nested in found if len(table.rows) == 1]
    for cells in _row_rule_grids(page, words, strips):
        x0, top, x1, bottom = Table(page, cells).bbox
        inside = [table for table, _nested in found
                  if table.bbox[0] < x1 and table.bbox[2] > x0 and table.bbox[1] < bottom and table.bbox[3] > top]
        if all(len(table.rows) == 1 for table in inside):  # nothing, or only the header strip
            found = [entry for entry in found if entry[0] not in inside] + [(Table(page, cells), False)]
    return found


def _joined_lines(cells, words):
    """The cells without the slivers between the two lines of a double border, or between a border and the shading of the text."""
    def snap(values, gap, room=0, used=()):
        places, last, before = {}, None, 0
        for value in sorted(values):
            if last is None or value - last > gap and not (
                    value - before < 7 and value - last < room and not any(before < place < value for place in used)):
                last = value
            places[value] = last
            before = value
        return places

    top, bottom = min((cell[1] for cell in cells), default=0), max((cell[3] for cell in cells), default=0)
    middles = [(w["x0"] + w["x1"]) / 2 for w in words if top < w["bottom"] and w["top"] < bottom]
    xs = snap({x for cell in cells for x in (cell[0], cell[2])}, 6, 15, middles)
    ys = snap({y for cell in cells for y in (cell[1], cell[3])}, 3)
    joined = [(xs[x0], ys[top], xs[x1], ys[bottom]) for x0, top, x1, bottom in cells]
    joined = [cell for cell in dict.fromkeys(joined) if cell[0] < cell[2] and cell[1] < cell[3]]
    return joined if 0 < len(joined) < len(cells) else cells


def _nested(cells):
    """Whether cells lie inside other cells: they would repeat their text, so that grid is not a table."""
    rows: dict[tuple, list] = {}
    for x0, top, x1, bottom in cells:
        rows.setdefault((top, bottom), []).append((x0, x1))
    return any(
        (a != b or inner is not outer) and b[0] - 1 < a[0] and a[1] < b[1] + 1
        for (top, bottom), inner in rows.items() for (above, below), outer in rows.items()
        if above - 1 < top and bottom < below + 1 for a in inner for b in outer)


def _cut_around(cells, words):
    """The grid with the few cells cut up that reach around others: the rest of a row whose total alone is boxed."""
    if len(cells) > 1000:
        return cells

    def within(outer):
        x0, top, x1, bottom = outer
        return [c for c in cells if c is not outer and x0 - 1 < c[0] and c[2] < x1 + 1 and top - 1 < c[1] and c[3] < bottom + 1]

    middles = sorted([((w["top"] + w["bottom"]) / 2, (w["x0"] + w["x1"]) / 2) for w in words])
    if 2 * sum(any(x0 < x < x1 for _y, x in middles[bisect_right(middles, (top, 1e6)):bisect_left(middles, (bottom,))])
               for x0, top, x1, bottom in cells) < len(cells):
        return cells  # a drawing
    whole = []
    for outer in cells:
        x0, top, x1, bottom = outer
        inner = within(outer)
        if not inner:
            whole.append(outer)
            continue
        if len(inner) > 12 or 10 * (len(cells) - len(inner)) < 9 * len(cells):
            return cells
        held = [w for w in words if w["x0"] < x1 and x0 < w["x1"] and w["top"] < bottom and top < w["bottom"]]
        levels = sorted({top, bottom, *(y for c in inner for y in c[1::2])})
        for above, below in zip(levels, levels[1:]):
            beside = [c for c in inner if c[1] < below - 1 and above + 1 < c[3]]
            edges = sorted({x0, x1, *(x for c in beside for x in c[::2])})
            whole += [(a, above, b, below) for a, b in zip(edges, edges[1:])
                      if b - a > 1 and below - above > 1 and not any(c[0] < (a + b) / 2 < c[2] for c in beside)]
            if any(w["x0"] < x - 1 and w["x1"] > x + 1 and above < (w["top"] + w["bottom"]) / 2 < below for x in edges for w in held) or any(
                    w["top"] < below - 2 and w["bottom"] > below + 2 and x0 < (w["x0"] + w["x1"]) / 2 < x1 for w in held if below < bottom):
                return cells  # text runs through the cuts
    return whole


def _row_rule_grids(page, words, strips):
    """Cells of tables whose rows are parted by horizontal rules alone, the usual invoice layout.

    The columns are those of a boxed header row, else the white gaps through every row.
    """
    levels: list[list] = []
    for edge in sorted((e for e in page.edges if e["orientation"] == "h"), key=lambda e: e["top"]):
        if levels and edge["top"] - levels[-1][0] < 3:
            levels[-1][1].append((edge["x0"], edge["x1"]))
        else:
            levels.append([edge["top"], [(edge["x0"], edge["x1"])]])
    stacks: list[list] = []
    for y, spans in levels:
        merged = _merge_spans(spans, 2)
        if len(merged) != 1:
            continue
        x0, x1 = merged[0]
        if stacks and abs(stacks[-1][-1][1] - x0) < 4 and abs(stacks[-1][-1][2] - x1) < 4:
            stacks[-1].append((y, x0, x1))
        else:
            stacks.append([(y, x0, x1)])
    for stack in stacks:
        bands = []
        for (top, x0, x1), (bottom, *_rest) in zip(stack, stack[1:]):
            held = [w for w in words if top < (w["top"] + w["bottom"]) / 2 < bottom
                    and x0 < (w["x0"] + w["x1"]) / 2 < x1]
            if held:
                bands.append((top, bottom, held))
            elif len(bands) > 1:
                break
            else:
                bands = []
        if len(bands) < 3:
            continue
        height = statistics.median(w["bottom"] - w["top"] for *_edges, held in bands for w in held)
        columns = _merge_spans([(w["x0"], w["x1"]) for *_edges, held in bands for w in held], 0.6 * height)
        for strip in strips:
            if abs(strip[0][1] - bands[0][0]) < 4 and len(strip) > len(columns) and not any(
                w["x0"] < cell[0] - 1 and w["x1"] > cell[0] + 1 for cell in strip for *_edges, held in bands for w in held
            ):
                columns = [(cell[0], cell[2]) for cell in strip]
        texts = [[[w for w in held if x0 < (w["x0"] + w["x1"]) / 2 < x1] for x0, x1 in columns] for *_edges, held in bands]
        # Two columns with several lines each are several rows between two rules.
        if any(sum(max(w["bottom"] for w in cell) - min(w["bottom"] for w in cell) > 0.5 * height
                   for cell in row if cell) > 1 for row in texts):
            continue
        if len(columns) < 3 or sum(bool(cell) for row in texts for cell in row) < 0.6 * len(bands) * len(columns):
            continue
        left, right = stack[0][1:]
        edges = [left, *((a[1] + b[0]) / 2 for a, b in zip(columns, columns[1:])), right]
        yield [(x0, top, x1, bottom) for top, bottom, _held in bands for x0, x1 in zip(edges, edges[1:])]


def _open_tables(page, drawn, words):
    """Tables framed by horizontal rules alone, as (bbox, Markdown, columns): books, papers and reports set them so."""
    from .pdf_regions import is_text_in_columns

    if sum(map(len, page.objects.values())) - len(page.chars) > 5000:
        return []  # a drawing
    levels: list[list] = []
    for edge in sorted((e for e in page.edges if e["orientation"] == "h"), key=lambda e: e["top"]):
        if levels and edge["top"] - levels[-1][0] < 2:
            levels[-1][1].append((edge["x0"], edge["x1"]))
        else:
            levels.append([edge["top"], [(edge["x0"], edge["x1"])]])
    rules = [(y, x0, x1) for y, spans in levels for x0, x1 in _merge_spans(spans, 2)]
    if len(rules) > 400:
        return []
    upright = [(round(e["x0"]), e["top"], e["bottom"]) for e in page.edges if e["orientation"] == "v" and e["bottom"] - e["top"] > 5]
    stacks: list[list] = []
    for rule in rules:
        if rule[2] - rule[1] < 90 or rule[2] - rule[1] > 0.97 * page.width:  # short, or the edge of a slide
            continue
        for stack in stacks:
            if abs(stack[-1][1] - rule[1]) < 4 and abs(stack[-1][2] - rule[2]) < 4:
                stack.append(rule)
                break
        else:
            stacks.append([rule])
    found = []
    for stack in stacks:
        x0, x1 = min(rule[1] for rule in stack), max(rule[2] for rule in stack)
        run: list[list] = []
        for (top, *_), (bottom, *_rest) in zip(stack, stack[1:]):
            held = [w for w in words if top < (w["top"] + w["bottom"]) / 2 < bottom and x0 < (w["x0"] + w["x1"]) / 2 < x1]
            lines = group_words_into_rows(held)
            # Text running over the sides, prose and the columns of the page stand between tables.
            table = bool(lines) and not is_prose_between_rules(lines, x1 - x0) and not any(
                w["x0"] < side - 3 and w["x1"] > side + 3 for side in (x0, x1) for w in words
                if top < (w["top"] + w["bottom"]) / 2 < bottom
            ) and not (len(lines) > 8 and _few_numbers(held) and is_text_in_columns(held, (x0, top, x1, bottom))
                       and not (run and _has_headings(run[-1][2], lines)))
            if table and not (run and _CAPTION.match(lines[0][0]["text"])):
                run.append([top, bottom, lines])
                continue
            if bottom - top < 6 and run:  # a double rule
                continue
            if run:
                found.append((run, x0, x1))
            run = [[top, bottom, lines]] if table else []
        if run:
            found.append((run, x0, x1))
    tables = []
    visible = {round(e["top"]) + step for e in drawn.edges if e["orientation"] == "h" for step in (-1, 0, 1)}
    for run, x0, x1 in (part for run, x0, x1 in found for part in _tables_in_frame(run, x0, x1)):
        while len(run) > 1 and (all(len(_pieces(line)) == 1 for line in run[0][2]) or _CAPTION.match(run[0][2][0][0]["text"])):
            run = run[1:]  # a title between rules
        top, bottom = run[0][0], run[-1][1]
        if len(run) == 1 and bottom - top > 0.6 * page.height:
            continue  # the border of the page, or its head and foot rule
        if sum(round(y) in visible for y in {y for band in run for y in band[:2]}) < 2:
            continue  # white boxes behind the lines of pasted text
        inside = [w for w in words if top < (w["top"] + w["bottom"]) / 2 < bottom]
        if any(w["x0"] < side - 3 and w["x1"] > side + 3 for side in (x0, x1) for w in inside):
            continue  # the rules do not frame the text
        sides: dict[int, list] = {}
        for x, start, end in upright:
            if x0 + 4 < x < x1 - 4 and run[0][1] + 2 < end < bottom + 2 and top - 2 < start:
                sides.setdefault(x, []).append((start, end))
        upper = {x: _merge_spans(spans, 2) for x, spans in sides.items()}  # from the headings down without a gap
        upper = {x for x, spans in upper.items() if len(spans) == 1 and spans[0][0] < run[0][1] + 3}
        reach = {x: sum(b - a for a, b in _merge_spans(spans, 2)) / (bottom - top) for x, spans in sides.items()}
        if any(part < 0.3 and x not in upper for x, part in reach.items()):
            continue  # boxes or a chart
        borders: list[float] = []
        for x in sorted(upper.union(x for x, part in reach.items() if part > 0.6)):
            if (not borders or x - borders[-1] > 4) and not any(
                    w["x0"] < x - 2 and w["x1"] > x + 2 for w in inside if w["top"] > run[0][1]):
                borders.append(x)
        # Lines of cells right outside the rules belong to the table: only some of its rows are shaded or parted.
        gutters = _gutters([line for band in run for line in band[2]])
        height = statistics.median(w["bottom"] - w["top"] for w in inside) if inside else 0
        beside = group_words_into_rows([w for w in words if x0 < (w["x0"] + w["x1"]) / 2 < x1
                              and not top < (w["top"] + w["bottom"]) / 2 < bottom]) if gutters else []

        def fits(line):
            pieces = _pieces(line)
            if len(pieces) > max(2, 0.8 * len(gutters)) and len({
                    sum(a + b < piece[0]["x0"] + piece[-1]["x1"] for a, b in gutters) for piece in pieces}) == len(pieces):
                return True  # titles in the middle over values at the right
            return sum(any(a["x1"] - 1 <= left and right <= b["x0"] + 1 for a, b in zip(line, line[1:]))
                       for left, right in gutters) >= max(1, len(gutters) / 2)

        above = []
        for line in reversed([line for line in beside if line[0]["bottom"] < top + 0.4 * height]):
            away, middle = top - line[0]["bottom"], (line[0]["x0"] + line[-1]["x1"]) / 2
            # A title over a rule names the group of the columns below it.
            named = above and away < 2.5 * height and any(
                line[0]["bottom"] - 2 < y < top and x0 - 3 < a < middle < b < x1 + 3 for y, a, b in rules)
            if not named and (away > 1.5 * height or not (fits(line) or above and len(_pieces(line)) > 2)):
                break
            top = min(w["top"] for w in line) - 0.5
            above.insert(0, line)
        if above:
            run.insert(0, [top, above[-1][0]["bottom"], above])
        taken, rows, end = [], 0, bottom  # a row whose cells have no common lines counts as a whole
        below = [line for line in beside if line[0]["top"] > bottom - 0.4 * height]
        for line in below:
            if line[0]["top"] > end + height or any(
                    piece[0]["x0"] < a - 1 and b + 1 < piece[-1]["x1"] for a, b in gutters for piece in _pieces(line)):
                break
            taken.append(line)
            end = max(w["bottom"] for w in line)
            if fits(line) or rows and line[0]["x0"] > gutters[0][0]:
                rows = len(taken)
        taken = taken[:rows]
        for part in [[line] for line in taken] if all(map(fits, taken)) else [taken]:
            bottom = max(w["bottom"] for w in part[-1]) + 0.5
            run.append([part[0][0]["top"], bottom, part])
        inside = [w for band in run for line in band[2] for w in line]
        short = [rule for rule in rules if top + 3 < rule[0] < bottom - 3 and rule[1] > x0 - 3 and rule[2] < x1 + 3
                 and rule[2] - rule[1] < x1 - x0 - 8]
        fonts = [font_style(c.get("fontname", ""))[1] for c in page.chars
                 if x0 < c["x0"] < x1 and top < c["top"] < bottom and c["text"].strip()]
        if 2 * sum(fonts) > len(fonts) and _few_numbers(inside):
            continue  # code, no typewriter
        if len(run) == 1:  # rules under the headings of each group of columns part them from the rows
            for y in sorted({rule[0] for rule in short}, reverse=True):
                under = sum(b - a for a, b in _merge_spans([rule[1:] for rule in short if abs(rule[0] - y) < 1], 0))
                head = [line for line in run[0][2] if line[0]["top"] < y]
                if under > 0.8 * (x1 - x0) and 0 < len(head) < 5 and len(head) < len(run[0][2]):
                    run = [[top, y, head], [y, bottom, run[0][2][len(head):]]]
                    break
        text, count = _framed_table([band[2] for band in run], short, borders)
        if text and len(inside) == sum(
                x0 - 1 <= (w["x0"] + w["x1"]) / 2 <= x1 + 1 and top <= (w["top"] + w["bottom"]) / 2 <= bottom for w in words) and not (
                _few_numbers(inside) and is_text_in_columns(words, (x0, top, x1, bottom))
                and not (len(run) > 1 and _has_headings(run[0][2], [line for band in run[1:] for line in band[2]]))):
            tables.append((count, len(run), (x0 - 1, top, x1 + 1, bottom), text, count))
    kept: list[tuple] = []
    for _columns, _bands, *table in sorted(tables, reverse=True):  # frames of several widths can hold the same text
        if not any(_overlap(table[0], other[0]) for other in kept):
            kept.append(table)
    return kept


def _has_headings(head, lines):
    """Whether columns of text are those of a table: each has its heading, and one holds short labels."""
    gutters = _gutters(lines)
    if len(gutters) < 2 or len(head) > 3:
        return False

    def columns(line):
        return {sum((a + b) / 2 < (piece[0]["x0"] + piece[-1]["x1"]) / 2 for a, b in gutters) for piece in _pieces(line)}

    held = [columns(line) for line in lines]
    crossed = any(piece[0]["x0"] < a and b < piece[-1]["x1"] for line in head for piece in _pieces(line) for a, b in gutters)
    return not crossed and len(set().union(*map(columns, head))) >= len(gutters) and any(
        sum(n in row for row in held) < 0.7 * len(lines) for n in range(len(gutters) + 1))


def _overlap(first, second):
    return first[0] < second[2] and second[0] < first[2] and first[1] < second[3] and second[1] < first[3]


def _few_numbers(words):
    return 4 * sum(any(c.isdigit() for c in w["text"]) for w in words) < len(words)


_NEAR = 20  # bands that show the columns around a place: to look at all of them each time takes minutes for a few hundred


def _tables_in_frame(run, x0, x1):
    """Part a run of bands at a title between rules when other columns follow below it, and at text that runs across the columns."""
    start = 0
    for at in range(1, len(run)):
        lines = run[at][2]
        gutters = _gutters([line for band in run[max(start, at - _NEAR):at] for line in band[2]]) if len(lines) > 4 else ()
        if len(gutters) > 1 and 2 * sum(any(piece[0]["x0"] < a - 1 and b + 1 < piece[-1]["x1"] for piece in _pieces(line) for a, b in gutters)
                                        for line in lines) > len(lines):
            yield run[start:at], x0, x1
            start = at
        elif at < len(run) - 1 and all(len(_pieces(line)) == 1 for line in run[at][2]):
            above, below = (len(_gutters([line for band in part for line in band[2]])) for part in (run[max(start, at - _NEAR):at], run[at + 1:at + 1 + _NEAR]))
            if above != below:
                yield run[start:at], x0, x1
                start = at
    yield run[start:], x0, x1


_CAPTION = re.compile(r"(?:Table|Tabel|TABLE|TABEL|Tab\.)$")


def group_words_into_rows(words):
    """Words grouped into lines, each sorted from left to right."""
    rows: list[list] = []
    for word in sorted(words, key=lambda w: w["bottom"]):
        if rows and word["bottom"] - rows[-1][0]["bottom"] <= max(2, 0.3 * (word["bottom"] - word["top"])):
            rows[-1].append(word)
        else:
            rows.append([word])
    return [sorted(row, key=lambda w: w["x0"]) for row in rows]


def is_prose_between_rules(lines, width):
    """Whether most lines between two rules run from side to side without a gap."""
    full = sum(len(_pieces(line)) == 1 and line[-1]["x1"] - line[0]["x0"] > 0.6 * width for line in lines)
    return len(lines) > 2 and (2 * full >= len(lines) or full > 3 and 4 * full >= len(lines))


def _pieces(line, gap=0.6):
    """The stretches of a line between gaps wider than ``gap`` letter heights, as lists of words."""
    pieces = [[line[0]]]
    for word in line[1:]:
        last = pieces[-1][-1]
        if word["x0"] - last["x1"] > (gap if gap < 0.45 or not _two_numbers(last, word) else 0.45) * (word["bottom"] - word["top"]):
            pieces.append([word])
        else:
            pieces[-1].append(word)
    return pieces


def _gutters(lines, head=()):
    """White gaps that part the columns: (left, right) stretches hardly any line with several pieces crosses."""
    # A narrow gap that stands open through many lines is no space between words.
    rows = [pieces for pieces in (_pieces(line, 0.6 if len(lines) < 6 else 0.35) for line in lines) if len(pieces) > 1]
    if not rows:
        return []
    height = statistics.median(w["bottom"] - w["top"] for pieces in rows for piece in pieces for w in piece)
    spans = [[(piece[0]["x0"], max(w["x1"] for w in piece)) for piece in pieces] for pieces in rows]
    events = sorted(event for row in spans for x0, x1 in row for event in ((x0, 1), (x1, -1)))
    titles = [(piece[0]["x0"], max(w["x1"] for w in piece)) for line in head for piece in _pieces(line)]

    def gaps(spare):
        depth, start = 0, events[0][0]
        edge = True  # no full column on the left side of this stretch
        for x, step in [*events, (events[-1][0], spare + 1)]:
            depth += step
            if depth <= spare and start is None:
                start = x
            elif depth > spare and start is not None:
                last = x == events[-1][0]
                # Text that stands inside the gap is a column with few entries.
                held = _merge_spans([(x0, x1) for spans_of, room in ((titles, height), *((row, 0.4 * height) for row in spans))
                                     for x0, x1 in spans_of if start + (-1 if edge else room) < x0 and x1 < x + (1 if last else -room)], 0)
                stops = [*([] if edge else [start]), *(side for span in held for side in span), *([] if last else [x])]
                stops = stops[1:] if edge else stops
                yield from ((a, b) for a, b in zip(stops[::2], stops[1::2]) if b - a > 0.4 * height)
                start, edge = None, False

    gutters = list(gaps(len(rows) // 10))
    # Titles over a group of rows cross a gap that most rows leave open.
    for a, b in gaps(len(rows) // 4):
        crossed = sum(any(x0 < a - 1 and x1 > b + 1 for x0, x1 in row) for row in spans)
        open_rows = sum(any(left[1] <= a + 1 and right[0] >= b - 1 and right[0] - left[1] < 12 * height
                            for left, right in zip(row, row[1:])) for row in spans)
        if open_rows > max(4, 3 * crossed) and not any(a < right + 1 and left - 1 < b for left, right in gutters):
            gutters.append((a, b))
    # Labels over several lines beside values set in their middle have a line of their own.
    labels = [max(w["x1"] for w in line) for line in lines if len(_pieces(line)) == 1 and line[-1]["x1"] < events[0][0]]
    if len(labels) > 1 and max(labels) + 0.4 * height < events[0][0]:
        gutters.append((max(labels), events[0][0]))
    return sorted(gutters)


def _without_empty_halves(gutters, head, body, sides):
    """The gutters without those between two neighbours that no line fills both: a title beside the values of its column.

    Where borders are drawn between the columns, the titles do not prove any other gutter.
    """
    centres = [[[(piece[0]["x0"] + piece[-1]["x1"]) / 2 for piece in _pieces(line)] for line in lines] for lines in (head, body)]

    def filled(lines):
        middles = [(a + b) / 2 for a, b in gutters]
        return [{bisect_right(middles, x) for x in line} for line in lines]

    drawn = [len(sides) > 1 and any(a - 2 < side < b + 2 for side in sides) for a, b in gutters]
    for bordered in (False, True):
        at = 0 if len(sides) > 1 else 1  # many a label stands beside no value, and its values one line lower
        while at < len(gutters):
            titled = bordered or len(sides) < 2
            if drawn[at] != bordered or titled and {at, at + 1} <= set().union(*filled(centres[0])) or any(
                    {at, at + 1} <= columns for columns in filled(centres[1])):
                at += 1
            else:
                del gutters[at], drawn[at]
    return gutters


def _framed_table(bands, short, sides=()):
    """Markdown and number of columns of the lines between the rules of a table, or (None, 0).

    The first of several bands is the header.
    """
    head = bands[0] if len(bands) > 1 else []
    body = [line for band in bands[1:] for line in band] if head else bands[0]
    spans = [(piece[0]["x0"], piece[-1]["x1"]) for line in head for piece in _pieces(line)]
    labelled = sum(len(_pieces(line)) > 1 and line[0]["x0"] < min(row[0]["x0"] for row in head + body) + 9 for line in head)
    values = sum(2 * sum(bool(_PLAIN_NUMBER.fullmatch(w["text"])) for w in line) > len(line) for line in head)
    if len(head) > 15 or len(spans) > 200 or any(sum(a < (c + d) / 2 < b for a, b in spans) > 6 for c, d in spans) or labelled > 2 or values > 1:
        head, body = [], head + body
    parts = bands[1:] if head else bands

    def over_columns(piece, lines):
        """Whether a title stands over a rule with several titles below it: it names their group, not a column."""
        middle, bottom = (piece[0]["x0"] + piece[-1]["x1"]) / 2, piece[0]["bottom"]
        return any(-2 < y - bottom < 12 and left < middle < right and any(
            sum(left < (other[0]["x0"] + other[-1]["x1"]) / 2 < right for other in _pieces(line)) > 1 for line in lines) for y, left, right in short)

    titles = [piece for n, line in enumerate(head) for piece in _pieces(line) if not over_columns(piece, [*head[n + 1:], *body[:1]])]
    gutters = _gutters(body, titles) or _gutters(head + body)
    for side, before in zip(sides, [-1e6, *sides]):
        at = next((n for n, (a, b) in enumerate(gutters) if a - 2 < side < b + 2), None)
        if at is None:
            gutters.append((side, side))
        elif gutters[at][0] - 2 < before and any(before < piece[0]["x0"] and piece[-1]["x1"] < side for line in head for piece in _pieces(line)):
            gutters[at:at + 1] = [(gutters[at][0], before), (side, gutters[at][1])]  # only a title stands between the two
    gutters = _without_empty_halves(sorted(gutters), head, body, sides) if head else sorted(gutters)
    count = len(gutters) + 1
    if count < 2 or len(body) < (2 if count > 2 or head else 3) and not (head and count > 2):
        return None, 0
    if not head and count == 2 and 2 * sum(any(c.isdigit() for w in line for c in w["text"]) for line in body) < len(body):
        return None, 0
    pieces = [piece for line in body for piece in _pieces(line)]
    if 4 * sum(all(set(w["text"]) <= {"."} for w in piece) for piece in pieces) > len(pieces):
        return None, 0  # leaders of a form
    middles = [(a + b) / 2 for a, b in gutters]
    columns = [*zip([-1e6, *(b for _a, b in gutters)], [*(a for a, _b in gutters), 1e6])]

    def place(line, header):
        """Cells of a line: {first column: [last column, text]}."""
        cells: dict[int, list] = {}
        middle_of = [(piece[0]["x0"] + max(w["x1"] for w in piece)) / 2 for piece in _pieces(line)]
        for piece in _pieces(line):
            parts = [[piece[0]]]
            for before, word in zip(piece, piece[1:]):
                gap = word["x0"] - before["x1"]
                if gap > 0.3 * (word["bottom"] - word["top"]) and (any(before["x1"] < side < word["x0"] for side in sides) or not header and any(
                    before["x1"] - 1 <= a and b <= word["x0"] + 1 or before["x1"] <= (a + b) / 2 <= word["x0"] and word["x1"] > b
                    for a, b in gutters  # a word inside the gap ends a long label
                )):
                    parts.append([word])
                else:
                    parts[-1].append(word)
            for part in parts:
                x0, x1 = part[0]["x0"], max(w["x1"] for w in part)
                over = [n for n, (a, b) in enumerate(columns) if min(b, x1) - max(a, x0) > min(2, (x1 - x0) / 4)]
                # Text inside a gap belongs to the nearer column.
                first, last = (over[0], over[-1]) if over else [sum(middle < (x0 + x1) / 2 for middle in middles)] * 2
                if header:
                    y = part[0]["bottom"]
                    for rule_y, left, right in short:
                        # The rule under a heading of two lines counts for both.
                        near = -2 < rule_y - y < 12 or 0 < rule_y - y < 30 and any(
                            y + 2 < other[0]["bottom"] < rule_y + 2 for other in head) and all(
                            sum(left < (piece[0]["x0"] + piece[-1]["x1"]) / 2 < right for piece in _pieces(other)) < 2
                            for other in head if y + 2 < other[0]["bottom"] < rule_y + 2)
                        if near and left - 3 < (x0 + x1) / 2 < right + 3 and right - left > x1 - x0 - 4 and sum(
                            left < x < right for x in middle_of) == 1:
                            first = min(first, sum(middle < left + 2 for middle in middles))
                            last = max(last, sum(middle < right - 2 for middle in middles))
                            break
                    under = [n for n, (a, b) in enumerate(gutters) for side in sides if a - 2 < side < b + 2 and x0 + 2 < side < x1 - 2]
                    if under:  # the title stands over a border that begins below it
                        first, last = min(first, under[0]), max(last, under[-1] + 1)
                text = _phrase(part, part[-1] is not line[-1])
                if first in cells:
                    cells[first] = [max(last, cells[first][0]), cells[first][1] + " " + text]
                else:
                    cells[first] = [last, text]
        for first, after in zip(sorted(cells), sorted(cells)[1:]):
            cells[first][0] = min(cells[first][0], after - 1)
        return cells

    rows: list[dict] = []
    pending: dict[int, list] = {}
    for line in head:
        cells = place(line, True)
        if any(last > first for first, (last, _text) in cells.items()):
            if pending:
                rows.append(pending)
            spans = {first: cell for first, cell in cells.items() if cell[0] > first}
            if rows and not pending and {first: cell[0] for first, cell in rows[-1].items()} == {
                    first: cell[0] for first, cell in spans.items()}:
                for first, (_last, text) in spans.items():  # the second line of the same headings
                    rows[-1][first][1] = join_lines(rows[-1][first][1], text)
            else:
                rows.append(spans)
            pending = {first: cell for first, cell in cells.items() if cell[0] == first}
        else:
            for first, (last, text) in cells.items():
                pending[first] = [last, join_lines(pending[first][1], text) if first in pending else text]
    if pending:
        rows.append(pending)
    header_rows = len(rows)
    steps = [b[0]["bottom"] - a[0]["bottom"] for a, b in zip(body, body[1:])]
    pitch = statistics.median(steps) if steps else 0
    height = statistics.median(w["bottom"] - w["top"] for line in body for w in line)
    held = []  # the stretches of a line in each column: {column: (left edge, right edge, width of the first word)}
    for line in body:
        held.append({})
        for piece in _pieces(line):
            at = sum(middle < piece[0]["x0"] + 1 for middle in middles)
            held[-1].setdefault(at, (piece[0]["x0"], max(w["x1"] for w in piece), piece[0]["x1"] - piece[0]["x0"]))
    rights = [max((spans[at][1] for spans in held if at in spans), default=0) for at in range(count)]
    lefts = []  # where the entries of each column start, if most start at one place
    for at in range(count):
        starts = [round(spans[at][0]) for spans in held if at in spans]
        left = statistics.mode(starts or [0])
        lefts.append(left if 2 * starts.count(left) > len(starts) else 1e6)
    placed = {id(line): place(line, False) for line in body}
    above: dict[int, tuple] = {}
    close_lines, gaps = [], []  # how far each line stands below the last one of its columns
    for line, spans in zip(body, held):
        y = line[0]["bottom"]
        gaps.append(min((y - above[at][0] for at in spans if at in above), default=None))
        close_lines.append((gaps[-1], id(line), any(
            y - above[at][0] < gaps[-1] + 1 and above[at][1] + 0.25 * height + spans[at][2] < rights[at] for at in spans if at in above)))
        above.update((at, (y, spans[at][1])) for at in spans)
    known = [gap for gap in gaps if gap]
    least = min(known, default=0)
    tight = 1.15 * least
    # Lines set closer than the rows are, where the next word had no room or the label is missing, go on with the row above.
    close_lines = [line for line in close_lines if line[0] and line[0] <= tight]
    values = sum(any(at and _is_value(text) for at, (_last, text) in placed[line].items()) for _gap, line, _roomy in close_lines)
    clear = not any(1.06 * least < gap <= 1.15 * least for gap in known)
    spaced = sum(gap > (1 if clear else 1.2) * tight for gap in known) > 0.25 * len(known) and 2 * values <= len(close_lines) and (
        5 * min(sum(roomy for *_line, roomy in close_lines), sum(0 in placed[line] for _gap, line, _roomy in close_lines)) <= len(close_lines))
    parting = set() if clear else {line for _gap, line, roomy in close_lines if roomy}  # the gaps alone do not tell rows from lines
    spans_of = {id(line): spans for line, spans in zip(body, held)}

    def one_row(band):
        """Whether the cells of a band have no common lines: most of them are set in the middle beside a longer one."""
        if 2 * sum(len(spans_of[id(line)]) > 0.8 * count for line in band) > len(band) > 2:
            return False
        places = [[line[0]["bottom"] for line in band if at in spans_of[id(line)]] for at in range(count)]
        places = [levels for levels in places if levels]
        centres = [levels[0] + levels[-1] for levels in places]
        return max(centres) - min(centres) < 1.2 * height and 2 * sum(len(levels) < max(map(len, places)) for levels in places) >= len(places)

    # Between rules that part single rows, everything in a band is one row.
    single = len(bands) > 2 and all(sum(len(placed[id(line)]) > 1 for line in band) < 2 or one_row(band) for band in parts)
    starts = {id(band[0]) for band in parts}
    before = None
    for line, spans, after in zip(body, held, [*body[1:], None]):
        cells = {first: [first, text] for first, (_last, text) in placed[id(line)].items()}
        y = line[0]["bottom"]
        old = rows[-1] if len(rows) > header_rows else None
        label = cells.get(0, [0, ""])[1]
        # The second line of an entry stands further right than the entries of its columns do.
        hanging = any(spans) and all(0.4 * height < x0 - lefts[at] < 3 * height for at, (x0, *_span) in spans.items()) and not any(
            _is_value(text) for _last, text in cells.values())
        step = y - before[0]["bottom"] if before else 0
        close = before and step < 1.3 * pitch
        # A cell of two lines beside its label, set in the middle, begins above it.
        lifted = 0 not in cells and after and 0 in placed[id(after)] and after[0]["bottom"] - y < 0.6 * min(step, pitch)
        label_below = old and 0 in cells and 0 not in old and step < 0.6 * pitch
        # Values below values are a row of their own, but for a list that goes on and an error in brackets.
        stacked = old and any(_is_value(text) and at in old and _is_value(old[at][1]) and old[at][1][-1] not in ",;-\u2013" and (
            text[0] != "(" or "(" in old[at][1]) for at, (_last, text) in cells.items())
        wrapped = old and id(line) not in starts if single else label_below or close and old and not lifted and not stacked and (
            (spaced and id(line) not in parting and max((y - ends[at] for at in cells if at in ends), default=step) <= tight) or hanging or
            (0 not in cells and step < 0.8 * pitch)
            or (cells.keys() < old.keys() and (label[:1].islower() or label[:1] == "(" or old.get(0, [0, ""])[1][-1:] == "-"))
            or (0 in cells and list(old) == [0] and label[:1].islower()))
        if wrapped:
            for first, (last, text) in cells.items():
                old[first] = [last, join_lines(old[first][1], text) if first in old else text]
        else:
            rows.append(cells)
            ends = {}  # the last line of each column of this row
        ends.update(dict.fromkeys(cells, y))
        before = line
    filled = sum(map(len, rows[header_rows:]))
    named = header_rows and len(rows[header_rows - 1]) > 0.8 * count and count > 3  # a chart of crosses may be sparse
    if filled < (0.15 if named else 0.45 if len(body) > 2 else 0.7) * count * (len(rows) - header_rows):
        return None, 0
    if count > 2 and 5 * sum(len(row) > 1 for row in rows) < 2 * len(rows):
        return None, 0  # a flow chart
    labels = [row[0][1] for row in rows[header_rows:] if 0 in row]
    if count == 2 and 2 * sum(label in BULLET_CHARACTERS or bool(LIST_MARKER_PATTERN.fullmatch(label + " ")) for label in labels) >= len(labels):
        return None, 0  # a list
    # Chance gaps in prose and labels of a drawing do not share a left edge, right edge or centre.
    ends: list[list] = [[] for _ in range(count)]
    for line in body:
        for piece in _pieces(line):
            x0, x1 = piece[0]["x0"], max(w["x1"] for w in piece)
            at = {sum(middle < x for middle in middles) for x in (x0 + 1, x1 - 1)}
            if len(at) == 1:
                ends[at.pop()].append((x0, x1))
    known = sum(map(len, ends))
    aligned = sum(sum(min(abs(x0 - a), abs(x1 - b), abs(x0 + x1 - a - b) / 2) < 2.5 for a, b in column) > 1
                  for column in ends for x0, x1 in column)
    if len(body) > 2 and aligned < 0.7 * known:
        return None, 0
    words = [[len(row[n][1].split()) for row in rows[header_rows:] if n in row] for n in range(count)]
    if not all(words) and not head or min(statistics.median(held) for held in words if held) > 4:
        return None, 0
    if any(last > first for row in rows for first, (last, _text) in row.items()):
        cells = []
        for row in rows:
            line, column = [], 0
            while column < count:
                last, text = row.get(column, (column, ""))
                line.append(_Cell(text, last - column + 1))
                column = last + 1
            cells.append(line)
        return render_table(TableBlock(0, 0, (0, 0, 0, 0), (), cells, {}, headers=header_rows), "omit"), count
    return _pipe([[row.get(n, (n, ""))[1] for n in range(count)] for row in rows]), count


def _pipe(grid):
    # A bracket is only live Markdown in front of "(": keep citations such as [41] readable.
    return re.sub(r"&#91;([^&]*)&#93;(?!\()", r"[\1]", pipe_table(grid)).rstrip("\n")


def _merge_spans(spans, gap):
    """Join spans that overlap or lie within ``gap`` of each other."""
    merged: list[tuple[float, float]] = []
    for start, end in sorted(spans):
        if merged and start - merged[-1][1] <= gap:
            merged[-1] = (merged[-1][0], max(merged[-1][1], end))
        else:
            merged.append((start, end))
    return merged


def _is_value(text):
    """Whether a cell holds numbers and their signs, without words."""
    return any(c.isdigit() for c in text) and not re.search(r"[^\W\d_]{3}", text)


def _two_numbers(left, right):
    """Whether two neighbours are numbers of two or more digits: a wide space between them parts two columns."""
    digits = [sum(c.isdigit() for c in w["text"]) for w in (left, right)]
    return min(digits) > 1 and 2 * digits[0] >= len(left["text"]) and 2 * digits[1] >= len(right["text"])


# A text of a signature block: words, or the dotted line for a name.
_PAIRED = re.compile(r"[^\W\d_]{3}|^\(?[.\u2026_\s]{6,}\)?$")


def _phrase(words, leads):
    """The text of a cell without the dots that only lead to the next one; dots set apart are an ellipsis."""
    text = " ".join(w["text"] for w in words)
    if ".." not in text and ". ." not in text:
        return text
    if leads:
        text = re.sub(r"(?<=[^.\s])\s*(?:\. ?){5,}$", "", text)
    return re.sub(r"(?<![.\w])(?:\. \. ?\.|\.\. \.)(?! ?\.)(?: (?=,))?", "...", text)


def _segments(row):
    """Split one text row into cells at gaps wider than a letter height."""
    row = sorted(row, key=lambda w: w["x0"])
    height = statistics.median(w["bottom"] - w["top"] for w in row)
    cells = [[row[0]]]
    for word in row[1:]:
        marker = len(cells) == len(cells[0]) == 1 and (
            row[0]["text"] in BULLET_CHARACTERS or LIST_MARKER_PATTERN.match(row[0]["text"] + " "))
        dots = word["text"] == "." or all(w["text"] == "." for w in cells[-1])  # leaders are not cells
        if word["x0"] - cells[-1][-1]["x1"] > (0.45 if _two_numbers(cells[-1][-1], word) else 1) * height and not marker and not dots:
            cells.append([word])
        else:
            cells[-1].append(word)
    return [(cell[0]["x0"], max(w["x1"] for w in cell), _phrase(cell, cell is not cells[-1]), len(cell), cell[-1]["x0"]) for cell in cells]


def find_aligned_tables(words, bold_rows, mono_rows, min_columns, max_words, refused=lambda box: False):
    """Find tables set only by alignment, as (bbox, Markdown), without those whose box is ``refused``.

    Rows that split at wide gaps into cells form a table when the cells of at least
    three rows (two for four or more columns) line up into shared columns.
    """
    rows: list[list] = []
    for word in sorted(words, key=lambda w: w["bottom"]):
        if rows and word["bottom"] - rows[-1][0]["bottom"] <= 2:
            rows[-1].append(word)
        else:
            rows.append([word])
    runs: list[list] = [[]]
    for row in rows:
        top, bottom = min(w["top"] for w in row), max(w["bottom"] for w in row)
        height = statistics.median(w["bottom"] - w["top"] for w in row)
        cells = _segments(row)
        single = len(cells) == 1
        labelled = [before["cells"] for before in runs[-1][-20:] if any(cell[2][0] == ":" for cell in before["cells"][1:])]
        if len(labelled) > 1 and not any(cell[2][0] == ":" for cell in cells) and (
                not single or cells[0][0] < labelled[0][1][0] - 3):
            runs.append([])  # "Label : value" lines end before a row or a line of another kind
        if single and all(len(before["cells"]) == 1 for before in runs[-1][-2:]):
            runs.append([])  # three lines in a row without cells are a paragraph
        if runs[-1]:
            before = runs[-1][-1]
            if top - before["bottom"] > 2 * height or height > 1.3 * before["height"]:
                runs.append([])
        if round(bottom) in mono_rows or (single and (cells[0][3] > 12 or round(bottom) in bold_rows)):
            runs.append([])
        elif runs[-1] or not single:
            runs[-1].append({"top": top, "bottom": bottom, "height": height, "cells": cells})
    found = []
    while runs:
        run = runs.pop(0)
        result = _aligned_table(run, min_columns, max_words)
        if result is None or refused(result[0]):
            runs = _rows_of_cells(run, min_columns) + runs
            continue
        (x0, top, x1, bottom), text, held = result
        # The text under the table leaves the page: it must all be in the table.
        if held == sum(x0 <= (w["x0"] + w["x1"]) / 2 <= x1 and top <= (w["top"] + w["bottom"]) / 2 <= bottom
                       for w in words):
            found.append(((x0, top, x1, bottom), text))
    return found


def _rows_of_cells(run, min_columns):
    """The stretches of a run where hardly a row has too few cells: text above or below hides the table between."""
    parts: list[list] = [[]]
    missing = 0
    for row in run:
        missing = 0 if len(row["cells"]) >= min_columns else missing + 1
        if not missing or parts[-1] and missing < 3:
            parts[-1].append(row)
        elif parts[-1]:
            parts.append([])
    for part in parts:
        while part and len(part[-1]["cells"]) < min_columns:
            part.pop()
    return [part for part in parts if 2 < len(part) < len(run)]


def find_name_value_lists(words, bold_rows, mono_rows):
    """Five and more rows of short names and values far apart: the columns of the page would be cut between the two."""
    from .pdf_regions import crosses_text_columns, is_text_in_columns

    found = []
    for box, text in find_aligned_tables(words, bold_rows, mono_rows, 2, 4):
        x0, top, x1, bottom = box
        lines = group_words_into_rows([w for w in words if x0 < (w["x0"] + w["x1"]) / 2 < x1 and top < (w["top"] + w["bottom"]) / 2 < bottom])
        gaps = [b[0]["x0"] - a[-1]["x1"] for line in lines for a, b in zip(_pieces(line), _pieces(line)[1:])]
        height = statistics.median(w["bottom"] - w["top"] for line in lines for w in line)
        if text.count("\n") > 5 and gaps and statistics.median(gaps) > 2.5 * height and not is_text_in_columns(
                words, box) and not crosses_text_columns(words, box, prose=False):
            found.append((box, text))
    return found


def find_two_column_lines(words, mono_rows):
    """Two or more rows of two short texts far apart, such as the names below a contract, as (bbox, Markdown)."""
    rows: list[list] = []
    for word in sorted(words, key=lambda w: w["bottom"]):
        if rows and word["bottom"] - rows[-1][0]["bottom"] <= 2:
            rows[-1].append(word)
        else:
            rows.append([word])
    runs: list[list] = [[]]
    for row in rows:
        top, bottom = min(w["top"] for w in row), max(w["bottom"] for w in row)
        height, cells, run = bottom - top, _segments(row), runs[-1]

        def side(cell):
            """The column whose texts share an edge or the centre with this one."""
            return next((n for n in (0, 1) if any(min(
                abs(cell[0] - other[0]), abs(cell[1] - other[1]), abs(cell[0] + cell[1] - other[0] - other[1]) / 2) < 3
                for before in run[-20:] for other in [before["cells"][n]] if other)), None)

        sizes = [w["bottom"] - w["top"] for w in row]  # a title beside small print is no pair
        pair = (len(cells) == 2 and round(bottom) not in mono_rows and cells[1][0] - cells[0][1] > 3 * height
                and max(sizes) < 1.4 * min(sizes)
                and all(cell[3] <= 8 and _PAIRED.search(cell[2]) for cell in cells))
        near = run and top - run[-1]["bottom"] < 9 * height
        if pair:
            if not (near and side(cells[0]) == 0 and side(cells[1]) == 1):
                runs.append([])
            runs[-1].append({"top": top, "bottom": bottom, "cells": cells})
        elif near and len(cells) == 1 and side(cells[0]) is not None and (side(cells[0]) or top - run[-1]["bottom"] < height):
            run.append({"top": top, "bottom": bottom, "cells": [None, cells[0]] if side(cells[0]) else [cells[0], None]})
        else:
            runs.append([])
    found = []
    for run in runs:
        while run and not run[-1]["cells"][1]:
            run.pop()  # a note below the block
        if sum(all(row["cells"]) for row in run) < 2:
            continue
        cells = [cell for row in run for cell in row["cells"] if cell]
        x0, top = min(cell[0] for cell in cells) - 1, run[0]["top"] - 0.5
        x1, bottom = max(cell[1] for cell in cells) + 1, run[-1]["bottom"] + 0.5
        if sum(cell[3] for cell in cells) == sum(
                x0 <= (w["x0"] + w["x1"]) / 2 <= x1 and top <= (w["top"] + w["bottom"]) / 2 <= bottom for w in words):
            found.append(((x0, top, x1, bottom), pipe_table([[cell[2] if cell else "" for cell in row["cells"]] for row in run]).rstrip("\n")))
    return found


def _aligned_table(run, min_columns, max_words):
    many = [row for row in run if len(row["cells"]) > 1]
    if len(many) < 2:
        return None

    def overlaps(cell, start, end):
        return min(cell[1], end) - max(cell[0], start) > min(1, (cell[1] - cell[0]) / 2)

    spans = [[cell[:2] for cell in row["cells"]] for row in many]

    @cache
    def spanning(x0, x1):
        """Whether text from x0 to x1 lies over two cells of another row."""
        least = min(1, (x1 - x0) / 2)
        for row in spans:
            over = 0
            for start, end in row:
                if (end if end < x1 else x1) - (start if start > x0 else x0) > least:
                    over += 1
            if over > 1:
                return True
        return False

    narrow = [cell for row in many for cell in row["cells"] if not spanning(*cell[:2])]
    if len(narrow) < 0.75 * sum(len(row["cells"]) for row in many):
        return None
    columns: list[list[float]] = []
    for cell in sorted(narrow):
        if columns and cell[0] < columns[-1][1] - 1:
            columns[-1][1] = max(columns[-1][1], cell[1])
        else:
            columns.append([cell[0], cell[1]])
    if len(columns) < min_columns or len(many) < (2 if len(columns) >= 4 else 3):
        return None
    if len(many) == 2 and len(many[0]["cells"]) != len(many[1]["cells"]):
        return None
    members = [[cell for cell in narrow if overlaps(cell, *column)] for column in columns]
    if not all(members) or len(narrow) < 0.35 * len(many) * len(columns) or sum(len(m) > 1 for m in members) < min_columns:
        return None
    lengths = [statistics.median(cell[3] for cell in m) for m in members]
    if min(lengths) > 2:  # columns of text, not of values
        return None
    for column, cells, length in zip(columns, members, lengths):
        # Long cells that fill their column are lines of prose; ragged ones are labels.
        filled = sum(cell[1] > column[1] - 2 * many[0]["height"] for cell in cells)
        if length > max_words and (length > 12 or 2 * filled >= len(cells)):
            return None
    # Chance gaps in prose do not share a left edge, right edge or centre.
    aligned = sum(
        any(other is not cell and min(abs(cell[0] - other[0]), abs(cell[1] - other[1]),
                                      abs(cell[0] + cell[1] - other[0] - other[1]) / 2) < 2.5 for other in m)
        for m in members for cell in m)
    if aligned < 0.7 * len(narrow):
        return None

    def column_of(cell):
        return next((n for n, column in enumerate(columns) if overlaps(cell, *column)), None)

    while run and len(run[0]["cells"]) == 1:
        run = run[1:]

    def stray(cell):
        """A line below the table: in its first column or none, or in line with no cell of its column."""
        at = column_of(cell)
        if at and -2.5 < cell[0] - min(other[0] for other in members[at] if other is not cell) < 2 * run[-1]["height"]:
            return False  # a value goes on below ": value"
        return not at or min(abs(a - b) for other in members[at] if other is not cell for a, b in (
            (cell[0], other[0]), (cell[1], other[1]), ((cell[0] + cell[1]) / 2, (other[0] + other[1]) / 2))) > 2.5

    while len(run[-1]["cells"]) == 1 and stray(run[-1]["cells"][0]):
        run = run[:-1]
    # Baseline steps between rows that have a first cell: the pitch of real rows.
    steps = [b["bottom"] - a["bottom"] for a, b in zip(run, run[1:]) if column_of(b["cells"][0]) == 0]
    pitch = statistics.median(steps) if steps else 0
    grid: list[list[str]] = []
    crowded = 0
    for index, row in enumerate(run):
        texts = [""] * len(columns)
        for cell in row["cells"]:
            at = column_of(cell)
            if at is None:
                at = max((n for n, column in enumerate(columns) if column[0] <= cell[0] + 1), default=0)
            label, _space, last = cell[2].rpartition(" ")
            tail = column_of((cell[4], cell[1]))
            if label and at == 0 and tail and not texts[tail] and len(row["cells"]) > 1 and _is_value(last):
                texts[at], texts[tail] = label, last  # the label reaches up to the first value
                continue
            crowded += bool(texts[at])
            texts[at] = (texts[at] + " " + cell[2]).strip()
        # A row with no first cell that hugs the row above holds that row's wrapped text.
        if grid and not texts[0] and (row["bottom"] - run[index - 1]["bottom"] < 0.75 * pitch
                                      or len(columns) == 2 and grid[-1][1][:1] == ":" != texts[1][:1]):
            grid[-1] = [join_lines(old, new) if old and new else old or new for old, new in zip(grid[-1], texts)]
        else:
            grid.append(texts)
    if len(grid) < 2 or crowded > 0.1 * len(run):
        return None
    bbox = (min(cell[0] for row in run for cell in row["cells"]) - 1, run[0]["top"] - 0.5,
            max(cell[1] for row in run for cell in row["cells"]) + 1, run[-1]["bottom"] + 0.5)
    return bbox, _pipe(grid), sum(cell[3] for row in run for cell in row["cells"])


def _table_keeps_text(table, rows, page):
    """Reject a detected table whose cells hold under half the text lying beneath it, or mostly sideways text."""
    x0, top, x1, bottom = table.bbox
    under = [c for c in page.chars if not c["text"].isspace()
             and x0 <= (c["x0"] + c["x1"]) / 2 <= x1 and top <= (c["top"] + c["bottom"]) / 2 <= bottom]
    beneath = len(under)
    if 2 * sum(not c.get("upright", True) for c in under) > beneath:
        return False  # cells would hold reversed fragments; read_rotated_text() reads such text
    held = sum(len("".join((value or "").split())) for row in rows for value in row)
    return held * 2 >= beneath


def find_ruled_tables(page, number, words, counts, options):
    """The ruled tables of a page as blocks, and those with horizontal rules only as (bbox, Markdown)."""
    drawn = _without_white(page)
    detected_tables = _ruled_tables(page, drawn, words)
    framed = _open_tables(_without_white(page, 40), drawn, words)
    if sum(len(table.cells) for table, _nested in detected_tables) > options.max_cells:
        raise ValueError("PDF tables exceed max_cells on a page")
    table_blocks: list[TableBlock] = []
    for detected, nested in detected_tables:
        x0, top, x1, bottom = detected.bbox
        if any(box[0] < x0 + 5 and x1 - 5 < box[2] and box[1] < top + 5 and bottom - 5 < box[3] and bottom - top < 0.8 * (box[3] - box[1])
               and count >= max(len(row.cells) for row in detected.rows) and (len(detected.rows) < 4 or any(
                   top < (w["top"] + w["bottom"]) / 2 < bottom and (box[0] < w["x0"] and w["x1"] < x0 or x1 < w["x0"] and w["x1"] < box[2]) for w in words))
               for box, _text, count in framed):
            continue  # shaded or boxed rows of a larger table
        if any(box[0] < x0 + 5 and box[2] > x1 - 5 and box[2] - box[0] > x1 - x0 + 10 for box, _text in find_aligned_tables(
            [w for w in words if top < (w["top"] + w["bottom"]) / 2 < bottom], (), (), 3, 5
        )):
            continue  # rules around the inner columns only: read the whole table by alignment
        raw_rows = cell_texts(page.chars, detected.rows)
        if _is_coarse(raw_rows):
            text = _grid_by_lines(detected, words)
            if text:
                block = TableBlock(number, page.height, tuple(detected.bbox), (), [[_Cell(text)]], {}, segments=[{}], text=text)
                table_blocks.append(block)
                continue
        if not any(sum(bool(value) for value in row) > 1 for row in raw_rows) and not (options.pdf_mode == "images" and _holds_image(page, detected)):
            continue  # a box around text, not a table: the text is read with the page
        # A grid that captures text it cannot place in cells would remove that text, and
        # one whose side runs through words would tear them apart.
        torn = sum(top < (w["top"] + w["bottom"]) / 2 < bottom
                   and any(w["x0"] < side - 1.5 and w["x1"] > side + 1.5 for side in (x0, x1)) for w in words)
        if nested or torn > 1 or not _table_keeps_text(detected, raw_rows, page):
            counts["dropped_tables"] += 1
            continue
        repaired_rows: list[list[str]] = []
        repair_count = 0
        for row, places in zip(raw_rows, detected.rows):
            repaired_row = []
            for value, place in zip(row, places.cells):
                value = value or ""
                lines = _cell_lines(place, words) if "\n" in value else []
                value = _by_baselines(value, lines)
                lines = _line_rooms(value, place, lines)
                repaired, changes = _repair_cell_text(value, [room < w["bottom"] - w["top"] for (*_line, w), room in lines])
                if not changes and lines:
                    repaired = _unwrapped(repaired, lines)
                repaired_row.append(repaired)
                repair_count += changes
            repaired_rows.append(repaired_row)

        xs = sorted({value for cell in detected.cells for value in (cell[0], cell[2])})
        ys = sorted({value for cell in detected.cells for value in (cell[1], cell[3])})
        rows: list[list[_Cell]] = []
        lefts = sorted({cell[0] for cell in detected.cells})
        named = [any(values) for values in zip(*repaired_rows)]  # the others are slivers between borders
        covered: dict[float, float] = {}  # down to where each column is taken by a cell over several rows
        for detected_row, values in zip(detected.rows, repaired_rows):
            cells = []
            line = detected_row.bbox[1]
            for left, holds, cell, value in zip(lefts, named, detected_row.cells, values):
                if cell is None:
                    if holds and covered.get(left, 0) <= line + 1:
                        cells.append(_Cell(""))  # no rules are drawn around this place, such as the corner of the table
                    continue
                x0, y0, x1, y1 = cell
                covered.update((x, y1) for x in lefts if x0 <= x < x1)
                cells.append(_Cell(
                    value,
                    xs.index(x1) - xs.index(x0),
                    ys.index(y1) - ys.index(y0),
                    tuple(cell),
                ))
            rows.append(cells)

        rows = _without_halves(_with_labels_apart(rows, words))
        geometry = {
            "page": number,
            "bbox": list(detected.bbox),
            "cells": [list(cell) for cell in detected.cells],
            "rows": repaired_rows,
        }
        if repair_count:
            geometry["raw_rows"] = raw_rows
        table_blocks.append(TableBlock(
            page=number,
            page_height=page.height,
            bbox=tuple(detected.bbox),
            columns=tuple(xs),
            rows=rows,
            geometry=geometry,
            repair_count=repair_count,
            segments=[geometry],
            headers=_header_rows(rows),
        ))
    return table_blocks, [(box, text) for box, text, _count in framed if not any(_overlap(box, t.bbox) for t in table_blocks)]


def _without_halves(rows):
    """The rows without those that only go on with the row above: shading that stands behind the text alone parts a row in two."""
    whole: list[list[_Cell]] = []
    reaching = []  # cells that go on below the last row, and the row where they end
    for row in rows:
        above = {cell.bbox[::2] for cell in whole[-1] if cell.text and cell.rowspan == 1 and cell.bbox} if whole else ()
        reaching = [(cell, end) for cell, end in reaching if end > len(whole)]
        if reaching and all(not cell.text and cell.bbox and cell.bbox[::2] in above for cell in row):
            for cell, _end in reaching:
                cell.rowspan -= 1
            reaching = [(cell, end - 1) for cell, end in reaching]
        else:
            reaching += [(cell, len(whole) + cell.rowspan) for cell in row if cell.rowspan > 1]
            whole.append(row)
    return whole


def _with_labels_apart(rows, words):
    """The rows with a cell over several of them cut up when each of its lines stands beside a row of its own: only the values are boxed."""
    for number, row in enumerate(rows):
        for cell in [cell for cell in row if cell.rowspan > 2 and "\n" in cell.text]:
            lines = _line_rooms(cell.text, cell.bbox, _cell_lines(cell.bbox, words))
            beside = rows[number:number + cell.rowspan]
            tops = [min((other.bbox[1] for other in line if other.bbox and other is not cell), default=cell.bbox[3]) for line in beside]
            places = [bisect_right(tops, (line[0]["top"] + line[0]["bottom"]) / 2) - 1 for line, _room in lines]
            if 2 * len(lines) < cell.rowspan or len(lines) < 3 or len(beside) < cell.rowspan or len({*places, -1}) <= len(places) or tops != sorted(tops):
                continue
            texts = dict(zip(places, cell.text.split("\n")))
            x0, _top, x1, bottom = cell.bbox
            for at, line in enumerate(beside):
                part = _Cell(texts.get(at, ""), cell.colspan, 1, (x0, tops[at], x1, tops[at + 1] if at + 1 < len(tops) else bottom))
                if at:
                    line.insert(sum(bool(other.bbox) and other.bbox[0] < x0 for other in line), part)
                else:
                    line[line.index(cell)] = part
    return rows


def _header_rows(rows):
    """How many rows of a drawn grid are headings: the first, and the next below an empty row or a title over several columns."""
    count = 1
    for number, row in enumerate(rows[:4]):
        if number < count:
            titles = [cell for cell in row if cell.text]
            below = next((line for line in rows[number + 1:] if any(cell.text for cell in line)), ())
            edges = {cell.bbox[0] for cell in below if cell.bbox}
            if not titles or any(cell.bbox and any(cell.bbox[0] < x < cell.bbox[2] for x in edges) for cell in titles):
                count = max([number + 2, *(number + cell.rowspan for cell in titles)])
    return min(count, 5, max(1, len(rows) - 1))


def _is_coarse(rows):
    """Whether a drawn row holds several rows of values: only the outline and the columns have rules."""
    for row in rows:
        stacks = [value.split("\n") for value in row if value and value.count("\n") > 1]
        if len(stacks) > 1 and any(
            sum(all(map(_PLAIN_NUMBER.fullmatch, line.split())) for line in lines) > 0.8 * len(lines)
            and any(abs(len(other) - len(lines)) < 2 for other in stacks if other is not lines) for lines in stacks
        ):
            return True
    return False


def _grid_by_lines(table, words):
    """Markdown of a drawn grid with one row for every line of text, or None."""
    x0, top, x1, bottom = table.bbox
    inside = [w for w in words if x0 < (w["x0"] + w["x1"]) / 2 < x1 and top < (w["top"] + w["bottom"]) / 2 < bottom]
    levels = sorted({edge for row in table.rows for edge in (row.bbox[1], row.bbox[3])})
    bands = [group_words_into_rows([w for w in inside if a < (w["top"] + w["bottom"]) / 2 < b]) for a, b in zip(levels, levels[1:])]
    sides = [(cell[0], cell[2]) for cell in table.cells if cell[2] - cell[0] < x1 - x0 - 8]
    short = [(cell[3], cell[0], cell[2]) for cell in table.cells if cell[2] - cell[0] < x1 - x0 - 8]
    bands = [band for band in bands if band]
    return _framed_table(bands, short, {x for side in sides for x in side if x0 + 4 < x < x1 - 4})[0] if bands else None


def _holds_image(page, table):
    x0, top, x1, bottom = table.bbox
    return len(table.cells) > 1 and any(
        x0 <= (image["x0"] + image["x1"]) / 2 <= x1 and top <= (image["top"] + image["bottom"]) / 2 <= bottom
        for image in page.images)
