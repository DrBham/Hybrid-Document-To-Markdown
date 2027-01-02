"""Parts that all readers of PDF tables share: cells and their Markdown, and the places of words, lines and rules.

Words are the dicts of ``pdf_words.text_words``, and boxes are (x0, top, x1, bottom). These terms are used
in all modules about tables:

- line: words beside each other, sorted from left to right
- piece: the words of a line between two wide gaps
- span: the left and the right end of something
- rule: a drawn horizontal line, as (y, left, right)
"""
from __future__ import annotations

from dataclasses import dataclass, field
import html
import re

from ..core.markdown_escaping import pipe_table


@dataclass
class TableCell:
    text: str
    colspan: int = 1
    rowspan: int = 1
    bbox: tuple[float, float, float, float] | None = None
    media_tokens: list[str] = field(default_factory=list)


# How the line above or below a table or a figure starts; a space has to follow the text.
CAPTION_PATTERN = re.compile(
    r"^(?:fig(?:ure|\.)?|table|chart|graph|exhibit|source|notes?|gambar|tabel|grafik|bagan|sumber|catatan)\b[\s.:\d]",
    re.I)
_CURRENCY_SIGNS = ("$", "€", "£", "¥", "₹", "Rp", "US$")
NUMBER_PATTERN = re.compile(r"[\d.,:/%+$€£()-]+")


def render_pipe_table(rows):
    # A bracket is only live Markdown in front of "(": keep citations such as [41] readable.
    return re.sub(r"&#91;([^&]*)&#93;(?!\()", r"[\1]", pipe_table(rows)).rstrip("\n")


def render_html_table(rows, header_row_count):
    """The HTML of a table whose cells can span others and hold pictures."""
    content = ["<table>"]
    for row_index, row in enumerate(rows):
        cells = []
        tag = "th" if row_index < header_row_count else "td"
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
    return "\n".join(content)


def group_rules_by_height(page, max_distance):
    """The horizontal rules of a page as [y, [(left, right), ...]], from top to bottom.

    Rules less than ``max_distance`` points apart share an entry.
    """
    levels: list[list] = []
    horizontal_edges = [edge for edge in page.edges if edge["orientation"] == "h"]
    for edge in sorted(horizontal_edges, key=lambda edge: edge["top"]):
        if levels and edge["top"] - levels[-1][0] < max_distance:
            levels[-1][1].append((edge["x0"], edge["x1"]))
        else:
            levels.append([edge["top"], [(edge["x0"], edge["x1"])]])
    return levels


def merge_spans(spans, max_gap):
    """Join the spans that overlap or lie within ``max_gap`` of each other; returned from left to right."""
    merged: list[tuple[float, float]] = []
    for start, end in sorted(spans):
        if merged and start - merged[-1][1] <= max_gap:
            merged[-1] = (merged[-1][0], max(merged[-1][1], end))
        else:
            merged.append((start, end))
    return merged


def boxes_overlap(first, second):
    return first[0] < second[2] and second[0] < first[2] and first[1] < second[3] and second[1] < first[3]


def words_between(words, top, bottom):
    """The words whose middle lies between two heights of the page."""
    return [word for word in words if top < (word["top"] + word["bottom"]) / 2 < bottom]


def words_inside(words, box):
    """The words whose centre lies inside a box."""
    x0, top, x1, bottom = box
    return [word for word in words if top < (word["top"] + word["bottom"]) / 2 < bottom
            and x0 < (word["x0"] + word["x1"]) / 2 < x1]


def count_words_inside(words, box):
    """How many words have their centre inside a box or on its edge."""
    x0, top, x1, bottom = box
    return sum(x0 <= (word["x0"] + word["x1"]) / 2 <= x1 and top <= (word["top"] + word["bottom"]) / 2 <= bottom
               for word in words)


def group_words_into_rows(words):
    """Words grouped into lines, each sorted from left to right."""
    rows: list[list] = []
    for word in sorted(words, key=lambda word: word["bottom"]):
        if rows and word["bottom"] - rows[-1][0]["bottom"] <= max(2, 0.3 * (word["bottom"] - word["top"])):
            rows[-1].append(word)
        else:
            rows.append([word])
    return [sorted(row, key=lambda word: word["x0"]) for row in rows]


def measure_span(words):
    """The left and right end of words beside each other."""
    return words[0]["x0"], max([word["x1"] for word in words])


def split_at_gaps(line, max_gap=0.6):
    """The pieces of a line between gaps wider than ``max_gap`` letter heights, as lists of words."""
    pieces = [[line[0]]]
    for word in line[1:]:
        if starts_new_cell(pieces[-1][-1], word, max_gap, word["bottom"] - word["top"]):
            pieces.append([word])
        else:
            pieces[-1].append(word)
    return pieces


def is_prose_between_rules(lines, width):
    """Whether most lines between two rules run from side to side without a gap."""
    full_count = sum(len(split_at_gaps(line)) == 1 and line[-1]["x1"] - line[0]["x0"] > 0.6 * width for line in lines)
    return len(lines) > 2 and (2 * full_count >= len(lines) or full_count > 3 and 4 * full_count >= len(lines))


def are_two_numbers(left, right):
    """Whether two neighbours are numbers of two or more digits: a wide space between them parts two columns."""
    left_digits, right_digits = [sum(char.isdigit() for char in word["text"]) for word in (left, right)]
    return (min(left_digits, right_digits) > 1
            and 2 * left_digits >= len(left["text"]) and 2 * right_digits >= len(right["text"]))


def starts_new_cell(left, right, usual_gap, height):
    """Whether two neighbours stand in two cells: more than ``usual_gap`` letter heights apart, numbers less."""
    gap = right["x0"] - left["x1"]
    if gap > usual_gap * height:
        return True
    if gap <= 0.15 * height:
        return False
    if right["text"].startswith(_CURRENCY_SIGNS) and is_amount(left["text"]):
        return True  # the sign stands at the left edge of its column, close to the number before it
    return gap > 0.45 * height and are_two_numbers(left, right)


def is_amount(text):
    """Whether a word is a number or the dash in its place, with or without a currency sign."""
    return is_value(text) or text.lstrip("".join(_CURRENCY_SIGNS)) in {"-", "–", "—"}


def is_price(word):
    return word["text"].startswith(_CURRENCY_SIGNS) and is_amount(word["text"])


def join_currency_signs(words):
    """The words of a page, with every currency sign that stands apart put in front of its number."""
    if not any(word["text"] in _CURRENCY_SIGNS for word in words):
        return words
    joined = []
    for row in group_words_into_rows(words):
        sign = None
        for word in row:
            if sign and is_amount(word["text"]) and word["x0"] - sign["x1"] < 10 * (word["bottom"] - word["top"]):
                joined[-1] = {**word, "text": sign["text"] + word["text"], "x0": sign["x0"]}
            else:
                joined.append(word)
            sign = word if word["text"] in _CURRENCY_SIGNS else None
    return joined


def is_value(text):
    """Whether a cell holds numbers and their signs, without words."""
    return any(char.isdigit() for char in text) and not re.search(r"[^\W\d_]{3}", text)


def join_words(words, has_next_cell):
    """The text of a cell without the dots that only lead to the next cell; dots set apart are an ellipsis."""
    text = " ".join(word["text"] for word in words)
    if ".." not in text and ". ." not in text:
        return text
    if has_next_cell:
        text = re.sub(r"(?<=[^.\s])\s*(?:\. ?){5,}$", "", text)
    return re.sub(r"(?<![.\w])(?:\. \. ?\.|\.\. \.)(?! ?\.)(?: (?=,))?", "...", text)


def count_aligned_spans(spans):
    """How many of these (left, right) share the left end, the right end or the centre with another one of them."""
    aligned_count = 0
    for span in spans:
        left, right = span
        for other in spans:
            other_left, other_right = other
            if other is not span and min(abs(left - other_left), abs(right - other_right),
                                         abs(left + right - other_left - other_right) / 2) < 2.5:
                aligned_count += 1
                break
    return aligned_count
