"""Plain text as Markdown that reads like the original.

The words stay as they are. Markdown would join the lines of an address, show an indented
paragraph as code and close the gaps between columns, so line breaks, indents, tables and
code fences are added or removed. Text that is Markdown already comes back unchanged.
"""
import csv
import io
import re
from collections import Counter

from ..core.markdown_escaping import code_fence, pipe_table

_CODE_FENCE_PATTERN = re.compile(r"^ {0,3}(?:```|~~~)", re.M)
# Two headings, a link, or the line below the header of a table: the text is Markdown already.
_MARKDOWN_PATTERN = re.compile(
    r"^#{1,6} .*\n(?:.*\n)*?#{1,6} |\]\([^\s()]+\)|^\|?(?: *:?-{3,}:? *\|)+", re.M)
_CODE_LINE_PATTERN = re.compile(
    r"[;{}]\s*$|^\s*(?://|/\*|\*/|#include|#define|import \w|from \w+ import|def \w+\(|return\b|end\s*$)"
    r"|\w\(.*\)\s*[:{]\s*$")
HORIZONTAL_RULE_PATTERN = re.compile(r"^(?=.*[-=_*+~]{3})[\s\-=_*+|.~]*$")
_SETTING_PATTERN = re.compile(r"^\s*[\w.\[\]-]{1,60}\s*[<>~!]?=")
# Box-drawing characters, or a line between "+" or "|" signs: a table or picture drawn with characters.
_DRAWING_PATTERN = re.compile("[\u2500-\u259f]|^\\s*[+|].*[+|]\\s*$")
_LIST_ITEM_PATTERN = re.compile(
    r"^(?:[\u2022\u00b7\u25aa\u25e6\u2023]\s*|(?:[-*+]|\(?(?:\d{1,3}|[A-Za-z]|[ivxIVX]{1,5})[.)])\s+)(?=\S)")
_BULLET_PATTERN = re.compile(r"^[\u2022\u00b7\u25aa\u25e6\u2023]\s*(?=\S)")
# The dots between a title and its page number in a table of contents.
_DOTS_TO_PAGE_NUMBER_PATTERN = re.compile(r"(?<!\.)(?<!\. )(?:\. ?){4,}+\s*\w+$")
# A number on the next line belongs to these words and is no list item: "ayat" / "(1) ...".
_ENDS_WITH_REFERENCE_WORD_PATTERN = re.compile(
    r"\b(?:ayat|huruf|angka|nomor|butir|pasal|paragraph|section|article|clause)$", re.I)
_FIELD_PATTERN = re.compile(r"^\s*[\w ()/.-]{1,40}:(?:\s|$)")  # "Name: ..."
_TAB_WIDTH = 8
_LONG_LINE = 1000


def to_readable_markdown(text: str) -> str:
    """Return ``text`` with its paragraphs, line breaks and column layouts made visible to Markdown."""
    text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\f", "\n\n")
    if _CODE_FENCE_PATTERN.search(text):
        return text
    lines = [line.rstrip() for line in text.split("\n")]
    filled_lines = [line for line in lines if line]
    if _is_code(filled_lines) or _is_settings_file(filled_lines):
        return code_fence(text.strip("\n"))
    if _MARKDOWN_PATTERN.search(text):
        return text
    wrap_width = editor_wrap_width(filled_lines)
    output, start = [], 0
    for first, end, kind in find_layout_blocks(lines) + [(len(lines), len(lines), "")]:
        output.extend(_paragraphs_to_markdown(lines[start:first], wrap_width))
        if kind == "table":
            rows = [[remove_quotes(cell) for cell in line.split("\t")] for line in lines[first:end]]
            output.append(pipe_table(rows).rstrip("\n"))
        elif kind:
            output.append(code_fence("\n".join(lines[first:end])).rstrip("\n"))
        start = end
    return "\n\n".join(output) + "\n" if output else ""


def _is_code(lines):
    code_line_count = sum(_looks_like_code(line) for line in lines)
    return len(lines) >= 5 and code_line_count > len(lines) * 0.3


def _looks_like_code(line):
    if len(line) >= _LONG_LINE:  # both ends are enough, and quick
        line = line[:_LONG_LINE // 2] + line[-_LONG_LINE // 2:]
    return _CODE_LINE_PATTERN.search(line) is not None


def _is_settings_file(lines):
    """Lines such as "name = value"; a "#" starts a comment there and not a heading."""
    setting_count = sum(_SETTING_PATTERN.match(line) is not None for line in lines)
    return setting_count > 1 and all(_SETTING_PATTERN.match(line) or line.lstrip()[:1] in "#;[" for line in lines)


def remove_quotes(cell):
    """A cell of a spreadsheet that was copied as text, without the quotes around it."""
    is_quoted = len(cell) > 1 and cell[0] == cell[-1] == '"'
    return cell[1:-1].replace('""', '"') if is_quoted else cell


def find_table_delimiter(text: str) -> str | None:
    """The character that makes the whole text one table: a spreadsheet saved as text."""
    sample = text[:200_000]
    if len(sample) < len(text):
        sample = sample.rpartition("\n")[0]
    for delimiter, min_columns, min_rows in (("\t", 2, 3), (";", 3, 4), (",", 3, 4), ("|", 3, 4)):
        if sample.count(delimiter) < (min_columns - 1) * min_rows:
            continue
        try:
            widths = [len(row) for row in csv.reader(io.StringIO(sample, newline=""), delimiter=delimiter) if any(row)]
        except csv.Error:
            continue
        width, count = Counter(widths).most_common(1)[0]
        if width >= min_columns and count >= min_rows and count >= len(widths) * 0.95:
            return delimiter
    return None


def editor_wrap_width(lines):
    """The column at which the author's editor wrapped lines; 0 when every line is a paragraph."""
    lengths = sorted(len(line) for line in lines)
    width = lengths[len(lengths) * 9 // 10] if lengths else 0
    return 0 if width > 140 else max(width, 40)


def _cell_edges(line):
    """Columns where cells begin or end, for lines with a wide gap or a tab inside."""
    line = line.expandtabs(_TAB_WIDTH)
    if not re.search(r"\S {3,}\S", line):
        return frozenset()
    cells = [match.span() for match in re.finditer(r"\S+(?: \S+)*", line)]
    return frozenset({("starts", start) for start, _ in cells[1:]} | {("ends", end) for _, end in cells[1:]})


def _indent(line):
    line = line.expandtabs(_TAB_WIDTH)
    return len(line) - len(line.lstrip())


def _find_end_of_tab_table(lines, start):
    """The end of a run of lines with the same number of tabs between words, or ``start``."""
    tab_count = lines[start].strip().count("\t")
    end = start
    while tab_count and end < len(lines) and lines[end].count("\t") == tab_count and lines[end][:1].strip():
        end += 1
    return end if end - start >= 3 else start


def _find_end_of_outline(lines, start):
    """The end of a run of lines whose changing indents show a hierarchy, or ``start``."""
    end = start
    while end < len(lines) and lines[end]:
        end += 1
    outline = lines[start:end]
    indents = [_indent(line) for line in outline]
    change_count = sum(indent != next_indent for indent, next_indent in zip(indents, indents[1:]))
    if len(set(indents)) < 3 or change_count < max(4, len(outline) // 4):
        return start
    sentence_count = sum(len(line.split()) >= 7 for line in outline)
    field_count = sum(_FIELD_PATTERN.match(line) is not None for line in outline)
    return end if sentence_count < len(outline) / 2 or field_count >= len(outline) / 4 else start


def find_layout_blocks(lines):
    """Parts that are not paragraphs, as ``(first line, line after the last, "table" or "fence")``."""
    edges = [_cell_edges(line) for line in lines]
    blocks, index = [], 0
    while index < len(lines):
        end, kind = _find_end_of_tab_table(lines, index), "table"
        if end == index:
            kind = "fence"
            starts_paragraph = lines[index] and (not index or not lines[index - 1])
            if starts_paragraph:
                end = _find_end_of_outline(lines, index)
        if end == index and (edges[index] or _DRAWING_PATTERN.search(lines[index])):
            end = _find_end_of_columns(lines, edges, index)
            if end > index:
                first_allowed = blocks[-1][1] if blocks else 0
                index = _include_header_lines(lines, edges, index, first_allowed)
        if end > index:
            blocks.append((index, end, kind))
            index = end
        else:
            index += 1
    return blocks


def _find_end_of_columns(lines, edges, start):
    """The end of a run of lines whose cells stand below each other, or that are a drawing; or ``start``."""
    last, row_count, skipped_count, shared_count = start, 1, 0, 0
    last_edges = edges[start]
    for index in range(start + 1, len(lines)):
        if skipped_count > 3:
            break
        line = lines[index]
        shared_edges = edges[index] & last_edges
        if shared_edges or (_DRAWING_PATTERN.search(line) and _DRAWING_PATTERN.search(lines[last])):
            last, last_edges = index, edges[index]
            row_count, skipped_count, shared_count = row_count + 1, 0, len(shared_edges)
        elif line and HORIZONTAL_RULE_PATTERN.match(line):
            last = index
        elif len(line) > 70 and not edges[index]:
            break  # a line of a paragraph
        else:
            skipped_count += 1
    is_table = row_count >= 3 or row_count == 2 and shared_count >= 2
    return last + 1 if is_table else start


def _include_header_lines(lines, edges, first, first_allowed):
    """The first line of a table together with the lines above it that have cells or are a rule."""
    while (first > first_allowed and lines[first - 1]
            and (edges[first - 1] or HORIZONTAL_RULE_PATTERN.match(lines[first - 1]))):
        first -= 1
    return first


def _paragraphs_to_markdown(lines, wrap_width):
    blocks, current = [], []
    for line in lines + [""]:
        if line:
            current.append(line)
        elif current:
            blocks.append(current)
            current = []
    output, item_text_column = [], 0  # where the text of the list item above begins; 0 outside a list
    for block in blocks:
        indent = min(map(_indent, block))
        item = _LIST_ITEM_PATTERN.match(block[0].lstrip())
        if not item and indent >= 4 and is_code_block(block):
            output.append("\n".join(block))
            continue
        belongs_to_item_above = not item and item_text_column and indent >= max(item_text_column, 2)
        margin = " " * item_text_column if belongs_to_item_above else ""
        output.append("\n".join((margin + line).rstrip(" ") + ("  " if line.endswith("  ") else "")
                                for line in join_paragraph_lines(block, wrap_width)))
        if not belongs_to_item_above:
            item_text_column = item.end() if item else 0
    return output


def is_code_block(block):
    text = "\n".join(block)
    word_length = sum(char.isalpha() or char in " \n,.'\"-" for char in text)
    return word_length < len(text) * 0.75 and any(
        _looks_like_code(line) or re.search(r"[=<>{}\\]|::|->", line) for line in block)


def join_paragraph_lines(block, wrap_width):
    """Keep the line breaks the author made; leave those of the editor's word wrap to Markdown."""
    lines, indents = [line.strip() for line in block], [_indent(line) for line in block]
    was_broken_early = _find_early_breaks(block, lines, wrap_width)
    output = []
    for index, line in enumerate(lines):
        is_last = index + 1 == len(lines)
        line = _BULLET_PATTERN.sub("- ", line)
        if index:
            is_numbered = (_LIST_ITEM_PATTERN.match(line) and line[0] not in "-*+"
                           and not _LIST_ITEM_PATTERN.match(lines[index - 1]))
            next_indent = indents[index] if is_last else indents[index + 1]
            is_indented_first_line = (indents[index - 1] + 1 < indents[index] and next_indent + 1 < indents[index]
                                      and len(line) > 40)
            # Markdown starts a numbered list only after an empty line; an indented line opens a paragraph.
            if is_numbered or is_indented_first_line:
                output[-1] = output[-1].rstrip()
                output.append("")
        keeps_break = not is_last and _keeps_line_break(line, lines[index + 1], was_broken_early[index])
        is_rule = HORIZONTAL_RULE_PATTERN.match(line)
        output.append(line + "  " if keeps_break and not is_rule else line)  # two spaces are a line break in Markdown
    return output


def _find_early_breaks(block, lines, wrap_width):
    """For every line but the last: whether the first word of the next one would still have fitted into it."""
    lengths = [len(line.expandtabs(_TAB_WIDTH)) for line in block]
    lengths_with_next_word = [length + 1 + len(next_line.split()[0]) for length, next_line in zip(lengths, lines[1:])]
    longest = max(lengths)
    if wrap_width and longest >= 40 and all(length > longest for length in lengths_with_next_word):
        wrap_width = longest
    was_broken_early = [not wrap_width or length <= wrap_width for length in lengths_with_next_word]
    if sum(was_broken_early) < len(was_broken_early) / 2:  # a paragraph from a proportional font has uneven lines
        was_broken_early = [not wrap_width or length <= wrap_width * 0.8 for length in lengths_with_next_word]
    return was_broken_early


def _keeps_line_break(line, next_line, was_broken_early):
    if not _LIST_ITEM_PATTERN.match(next_line):
        return bool(was_broken_early or _DOTS_TO_PAGE_NUMBER_PATTERN.search(line))
    # "(1)" and "a." are no list for Markdown, which would run them together.
    is_list_for_markdown = not re.match(r"[(A-Za-z]", next_line)
    if is_list_for_markdown or _ENDS_WITH_REFERENCE_WORD_PATTERN.search(line):
        return False
    return bool(was_broken_early or _LIST_ITEM_PATTERN.match(line) or line.endswith((".", ":", ";")))
