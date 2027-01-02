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

_FENCE = re.compile(r"^ {0,3}(?:```|~~~)", re.M)
_MARKDOWN = re.compile(r"^#{1,6} .*\n(?:.*\n)*?#{1,6} |\]\([^\s()]+\)|^\|?(?: *:?-{3,}:? *\|)+", re.M)
_CODE_LINE = re.compile(r"[;{}]\s*$|^\s*(?://|/\*|\*/|#include|#define|import \w|from \w+ import|def \w+\(|return\b|end\s*$)|\w\(.*\)\s*[:{]\s*$")
HORIZONTAL_RULE_PATTERN = re.compile(r"^(?=.*[-=_*+~]{3})[\s\-=_*+|.~]*$")
_SETTING = re.compile(r"^\s*[\w.\[\]-]{1,60}\s*[<>~!]?=")
_ART = re.compile("[\u2500-\u259f]|^\\s*[+|].*[+|]\\s*$")
_ITEM = re.compile(r"^(?:[\u2022\u00b7\u25aa\u25e6\u2023]\s*|(?:[-*+]|\(?(?:\d{1,3}|[A-Za-z]|[ivxIVX]{1,5})[.)])\s+)(?=\S)")
_LEADER = re.compile(r"(?<!\.)(?<!\. )(?:\. ?){4,}+\s*\w+$")
_BULLET = re.compile(r"^[\u2022\u00b7\u25aa\u25e6\u2023]\s*(?=\S)")
_REFERS = re.compile(r"\b(?:ayat|huruf|angka|nomor|butir|pasal|paragraph|section|article|clause)$", re.I)  # "ayat" / "(1) ..."
_FIELD = re.compile(r"^\s*[\w ()/.-]{1,40}:(?:\s|$)")


def to_readable_markdown(text: str) -> str:
    """Return ``text`` with its paragraphs, line breaks and column layouts made visible to Markdown."""
    text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\f", "\n\n")
    if _FENCE.search(text):
        return text
    lines = [line.rstrip() for line in text.split("\n")]
    filled = [line for line in lines if line]
    if len(filled) >= 5 and sum(bool(_CODE_LINE.search(_ends(line))) for line in filled) > len(filled) * 0.3:
        return code_fence(text.strip("\n"))
    settings = sum(bool(_SETTING.match(line)) for line in filled)
    if settings > 1 and all(_SETTING.match(line) or line.lstrip()[:1] in "#;[" for line in filled):
        return code_fence(text.strip("\n"))  # a file of settings: "#" starts a comment there
    if _MARKDOWN.search(text):
        return text
    width = editor_wrap_width(filled)
    output, start = [], 0
    for first, last, kind in find_layout_blocks(lines) + [(len(lines), len(lines), "")]:
        output.extend(_paragraphs(lines[start:first], width))
        if kind == "table":
            output.append(pipe_table([[remove_quotes(cell) for cell in line.split("\t")] for line in lines[first:last]]).rstrip("\n"))
        elif kind:
            output.append(code_fence("\n".join(lines[first:last])).rstrip("\n"))
        start = last
    return "\n\n".join(output) + "\n" if output else ""


def _ends(line):
    """The two ends of a very long line; the patterns for code only look there."""
    return line if len(line) < 1000 else line[:500] + line[-500:]


def remove_quotes(cell):
    return cell[1:-1].replace('""', '"') if len(cell) > 1 and cell[0] == cell[-1] == '"' else cell


def find_table_delimiter(text: str) -> str | None:
    """The character that makes the whole text one table: a spreadsheet saved as text."""
    sample = text[:200_000]
    if len(sample) < len(text):
        sample = sample.rpartition("\n")[0]
    for candidate, columns, rows in (("\t", 2, 3), (";", 3, 4), (",", 3, 4), ("|", 3, 4)):
        if sample.count(candidate) < (columns - 1) * rows:
            continue
        try:
            widths = [len(row) for row in csv.reader(io.StringIO(sample, newline=""), delimiter=candidate) if any(row)]
        except csv.Error:
            continue
        width, count = Counter(widths).most_common(1)[0]
        if width >= columns and count >= rows and count >= len(widths) * 0.95:
            return candidate
    return None


def editor_wrap_width(lines):
    """The column at which the author's editor wrapped lines; 0 when every line is a paragraph."""
    lengths = sorted(len(line) for line in lines)
    width = lengths[len(lengths) * 9 // 10] if lengths else 0
    return 0 if width > 140 else max(width, 40)


def _edges(line):
    """Columns where cells begin or end, for lines with a wide gap or a tab inside."""
    line = line.expandtabs(8)
    if not re.search(r"\S {3,}\S", line):
        return frozenset()
    cells = [match.span() for match in re.finditer(r"\S+(?: \S+)*", line)]
    return frozenset({("starts", start) for start, _ in cells[1:]} | {("ends", end) for _, end in cells[1:]})


def _indent(line):
    line = line.expandtabs(8)
    return len(line) - len(line.lstrip())


def _tabbed(lines, index):
    """The end of a run of lines with the same number of tabs between words, or ``index``."""
    count = lines[index].strip().count("\t")
    end = index
    while count and end < len(lines) and lines[end].count("\t") == count and lines[end][:1].strip():
        end += 1
    return end if end - index >= 3 else index


def _outline(lines, index):
    """The end of a run of lines whose changing indents show a hierarchy, or ``index``."""
    end = index
    while end < len(lines) and lines[end]:
        end += 1
    run = lines[index:end]
    indents = [_indent(line) for line in run]
    changes = sum(one != other for one, other in zip(indents, indents[1:]))
    if len(set(indents)) < 3 or changes < max(4, len(run) // 4):
        return index
    prose = sum(len(line.split()) >= 7 for line in run)
    return end if prose < len(run) / 2 or sum(bool(_FIELD.match(line)) for line in run) >= len(run) / 4 else index


def find_layout_blocks(lines):
    """Parts that are not paragraphs, as ``(first, after last, "table" or "fence")``."""
    edges = [_edges(line) for line in lines]
    blocks, index = [], 0
    while index < len(lines):
        end = _tabbed(lines, index)
        kind = "table" if end > index else "fence"
        if end == index and lines[index] and (not index or not lines[index - 1]):
            end = _outline(lines, index)
        if end > index:
            blocks.append((index, end, kind))
            index = end
            continue
        if not edges[index] and not _ART.search(lines[index]):
            index += 1
            continue
        last, rows, open_edges, cursor, skipped, shared = index, 1, edges[index], index + 1, 0, 0
        while cursor < len(lines) and skipped <= 3:
            line = lines[cursor]
            if (edges[cursor] & open_edges) or (_ART.search(line) and _ART.search(lines[last])):
                rows, last, skipped, shared = rows + 1, cursor, 0, len(edges[cursor] & open_edges)
                open_edges = edges[cursor]
            elif HORIZONTAL_RULE_PATTERN.match(line) and line:
                last = cursor
            elif len(line) > 70 and not edges[cursor]:
                break  # a line of prose
            else:
                skipped += 1
            cursor += 1
        if rows >= 3 or rows == 2 and shared >= 2:
            floor = blocks[-1][1] if blocks else 0
            while index > floor and lines[index - 1] and (edges[index - 1] or HORIZONTAL_RULE_PATTERN.match(lines[index - 1])):
                index -= 1
            blocks.append((index, last + 1, "fence"))
            index = last + 1
        else:
            index += 1
    return blocks


def _paragraphs(lines, width):
    blocks, current = [], []
    for line in lines + [""]:
        if line:
            current.append(line)
        elif current:
            blocks.append(current)
            current = []
    output, margin = [], 0  # margin: where the text of the list item above begins
    for block in blocks:
        indent = min(map(_indent, block))
        item = _ITEM.match(block[0].lstrip())
        if not item and indent >= 4 and is_code_block(block):
            output.append("\n".join(block))
            continue
        inside = 0 if item or indent < max(margin, 2) else margin
        output.append("\n".join((" " * inside + line).rstrip(" ") + "  " * line.endswith("  ") for line in join_paragraph_lines(block, width)))
        if not inside:
            margin = item.end() if item else 0
    return output


def is_code_block(block):
    text = "\n".join(block)
    words = sum(char.isalpha() or char in " \n,.'\"-" for char in text)
    return words < len(text) * 0.75 and any(_CODE_LINE.search(_ends(line)) or re.search(r"[=<>{}\\]|::|->", line) for line in block)


def join_paragraph_lines(block, width):
    """Keep the line breaks the author made; leave those of the editor's word wrap to Markdown."""
    lines, indents = [line.strip() for line in block], [_indent(line) for line in block]
    lengths = [len(line.expandtabs(8)) for line in block]
    reach = [length + 1 + len(line.split()[0]) for length, line in zip(lengths, lines[1:])]
    if width and max(lengths) >= 40 and all(end > max(lengths) for end in reach):
        width = max(lengths)
    short = [not width or end <= width for end in reach]
    if sum(short) < len(short) / 2:  # a paragraph from a proportional font has uneven lines
        short = [not width or end <= width * 0.8 for end in reach]
    output = []
    for index, line in enumerate(lines):
        line, last = _BULLET.sub("- ", line), index + 1 == len(lines)
        if index:
            above, below = indents[index - 1], indents[index] if last else indents[index + 1]
            numbered = _ITEM.match(line) and line[0] not in "-*+" and not _ITEM.match(lines[index - 1])
            # Markdown starts a numbered list only after an empty line; an indented line opens a paragraph.
            if numbered or above + 1 < indents[index] and below + 1 < indents[index] and len(line) > 40:
                output[-1] = output[-1].rstrip()
                output.append("")
        item = not last and _ITEM.match(lines[index + 1])
        if item:  # "(1)" and "a." are no list for Markdown, which would run them together
            breaks = re.match(r"[(A-Za-z]", lines[index + 1]) and not _REFERS.search(line) and (
                short[index] or _ITEM.match(line) or line.endswith((".", ":", ";")))
        else:
            breaks = not last and (short[index] or _LEADER.search(line))
        output.append(line + "  " * bool(breaks) if not HORIZONTAL_RULE_PATTERN.match(line) else line)
    return output
