"""Writes text, links and tables of a document as Markdown, so that it shows what the document shows and runs nothing.

"Active" stands for everything that a Markdown viewer would run, load or open by itself: HTML tags, scripts,
pictures from the web, links to local files, and commands inside formulas.
"""
import html
import re
from bisect import bisect_right

# "<" that would open an HTML tag, comment or declaration in Markdown; "\\<" keeps it literal.
TAG_LIKE_PATTERN = re.compile(r"<(?=[A-Za-z/!?])")
ENTITY_PATTERN = r"&(?=#?\w+;)"  # Markdown would show the character it names
_ACTIVE_CHARACTER_PATTERN = re.compile(r"[\\&*`|<_\]~\r\n]")
# What would start a heading, list, quote, rule or code block at the start of a line.
_BLOCK_START_PATTERN = re.compile(r"^(?:\d{1,9}(?=[.)](?:\s|$))|(?=#{1,6}(?:\s|$)|>|[+-](?:\s|$)|[=-]+\s*$|~~~))")
_FORMULA_START_PATTERN = re.compile(r"\$|\\begin\{|\\[(\[]")
_COMMAND_DEFINITION_PATTERN = re.compile(r"\\(?:(?:future)?let|[gex]?def|(?:re)?newcommand|providecommand)(?![A-Za-z])")
# A viewer that reads the Markdown before the formula takes "\{" for "{", and MathJax takes a <br> for a space.
_SPACE_IN_FORMULA = r"(?:\s|<br>|\\)*"
# LaTeX commands that link, load a file or change the page.
_RISKY_COMMANDS = (rf"\\(?=(?:(?:href|url)(?!{_SPACE_IN_FORMULA}\{{\s*(?:https?:|mailto:))|style|class|cssId"
                   r"|html[A-Z][A-Za-z]*|mmlToken|includegraphics"
                   r"|require(?!\s*\{\w+\})|bbox(?!\s*\[[\w\s.,:;%#-]*\]))")
_RISKY_COMMAND_PATTERN = re.compile(_RISKY_COMMANDS + _SPACE_IN_FORMULA + r"[{}\[%])")
# The name alone: a command that the formula defines itself may stand for it, without a brace behind it.
_RISKY_COMMAND_NAME_PATTERN = re.compile(_RISKY_COMMANDS + "(?![A-Za-z]))")
# Line endings as CommonMark counts them; str.splitlines also splits on \u2028 and friends.
_LINE_PATTERN = re.compile(r"[^\r\n]*(?:\r\n|\r|\n)|[^\r\n]+")


def escape_pattern(pattern: str, text: str) -> str:
    """Put a backslash before every match of ``pattern``, unless it is escaped already.

    An odd number of backslashes before it is an escape; an even number is that many halves of written backslashes.
    """
    def escape(match):
        backslashes = match[1]
        is_escaped = len(backslashes) % 2 == 1
        return match[0] if is_escaped else backslashes + "\\" + match[0][len(backslashes):]

    return re.sub(r"(?<!\\)(\\*)" + pattern, escape, text)


def escape_tags(text: str) -> str:
    """Escape tag-like "<"."""
    return escape_pattern(TAG_LIKE_PATTERN.pattern, text)


_BARE_ADDRESS_PATTERN = re.compile(r"(?:://|\bwww\.)\S*", re.I)
_ADDRESS_BEFORE_CODE_PATTERN = re.compile(r"(?:://|\bwww\.)[^\s`<]*`", re.I)
# An escaped sign, a tag, a run of backticks (group 1), or a bare address right before backticks (group 2).
_ADDRESS_OR_CODE_PATTERN = re.compile(
    r"\\[!-/:-@\[-`{-~]|<[^<>\s`]*>|(`+)|(?:://|\bwww\.)(?:\\\S|[^\s`<])*+(?=(`+))", re.I)


def escape_after_bare_addresses(text: str) -> str:
    """Keep tags and code right behind a bare address apart from the address.

    Many viewers turn "https://a.example/x" into a link and read on to the next space or "<": the backslash
    of "\\<" and the first backtick of code would belong to the address, and what follows would be live.
    """
    def write_tags_as_entities(address):
        return re.sub(r"\\(\S)", lambda escaped: "&lt;" if escaped[1] == "<" else escaped[0], address[0])

    text = _BARE_ADDRESS_PATTERN.sub(write_tags_as_entities, text)
    if _ADDRESS_BEFORE_CODE_PATTERN.search(text) is None:
        return text
    starts_by_length = {}  # of every run of backticks; code ends at the next run of the same length
    for backticks in re.finditer("`+", text):
        starts_by_length.setdefault(len(backticks[0]), []).append(backticks.start())
    output, position = [], 0
    while match := _ADDRESS_OR_CODE_PATTERN.search(text, position):
        end, backticks = match.end(), match[1] or match[2]
        output.append(text[position:end])
        if backticks:
            starts = starts_by_length.get(len(backticks), [])
            closing_index = bisect_right(starts, match.start(1) if match[1] else end)
            is_code = closing_index < len(starts)
            if is_code and match[2]:  # the address ends here, the code begins behind a space
                output.append(" ")
            elif is_code:
                code_end = starts[closing_index] + len(backticks)
                output.append(text[end:code_end])
                end = code_end
        position = end
    return "".join(output) + text[position:]


_FENCE_PATTERN = re.compile(r"^[ \t>]*(?:(?:[-*+]|\d{1,9}[.)])[ \t]+)*(?:(`{3,})([^`\n]*)|(~{3,})([^\n]*))$", re.M)
_DRAWING_LOADS_FILE_PATTERN = re.compile(r"//|\burl\(|\bimg\b|\bimage\b|@import|#\w+;", re.I)


def change_outside_code_fences(text: str, change) -> str:
    """The text with ``change`` applied to everything but fenced code.

    A Mermaid drawing that loads a picture becomes plain code: viewers draw it, and load the picture from its server.
    """
    output, position = [], 0
    while opening := _FENCE_PATTERN.search(text, position):
        fence, info = opening[1] or opening[3], opening[2] if opening[1] else opening[4]
        closing = re.compile(rf"^[ \t>]*{fence[0]}{{{len(fence)},}}[ \t]*$", re.M).search(text, opening.end())
        end = closing.end() if closing else len(text)
        code = text[opening.start():end]
        if info.strip().lower().startswith("mermaid") and _DRAWING_LOADS_FILE_PATTERN.search(code):
            code = code.replace(info, "", 1)
        output += change(text[position:opening.start()]), code
        position = end
    return "".join(output) + change(text[position:])


def is_unsafe_target(address: str) -> bool:
    """Whether a link or picture address runs code or makes Windows open a file or a share."""
    invisible = r"[\x00-\x20\x7f-\xa0\u200b-\u200f\u2028\u2029\ufeff]"
    address = html.unescape(re.sub(invisible, "", address).lstrip("<"))
    address = re.sub(r"\\(?=[:/&#;])", "", address)
    address = re.sub(invisible, "", address).lower()
    if address[:2] in {"\\\\", "/\\", "\\/"}:  # a share such as \\server\file
        return True
    scheme = re.match(r"([a-z][a-z0-9+.-]*):", address)
    if scheme is None or scheme[1] in {"http", "https", "mailto"}:
        return False
    return re.match("data:image/(?:png|jpeg|gif|webp|bmp);", address) is None


def _deactivate_unsafe_links(text):
    """Break links and link definitions with an unsafe target, and turn pictures into links.

    A viewer would load the pictures, which tells their server who reads the text.
    """
    def escape_bracket(match):
        backslashes, address = match[1], match[2]
        if len(backslashes) % 2 or not is_unsafe_target(address):
            return match[0]
        return backslashes + "\\" + match[0][len(backslashes):]

    text = re.sub(r"(?<!\\)(\\*)\][(:](?=\s*(<[^<>\r\n]{0,400}|[^\s<>]{0,400}))", escape_bracket, text)
    # Pictures inside the document and beside it may stay.
    return escape_pattern(
        r"!(?=\[(?![^\[\]\r\n]*\]\((?:data:image/(?:png|jpeg|gif|webp|bmp);|(?!/)[\w./ -]+\))))", text)


def escape_active_content(text: str) -> str:
    """Text that may be Markdown already, without live HTML, unsafe links and pictures that load by themselves.

    Fenced code stays as it is, but only when every fence stands at the start of its line: viewers
    disagree about fences in lists, formulas and front matter, and a backslash shown in code is
    cheaper than live HTML outside it. Inline and indented code are escaped for the same reason.
    """
    def escape(part):
        return escape_after_bare_addresses(_deactivate_unsafe_links(escape_tags(part)))

    has_unclear_fences = re.search(r"\A---|\$\$|^(?!```|~~~).*(?:```|~~~)", text, re.M)
    if has_unclear_fences:
        return escape(text)
    output, lines_outside_code, open_fence = [], [], None
    for line in _LINE_PATTERN.findall(text):
        marker = re.match(r"^(`{3,}|~{3,})(.*)$", line.rstrip("\r\n"))
        if open_fence is not None:
            output.append(line)
            if (marker and marker[1][0] == open_fence[0] and len(marker[1]) >= len(open_fence)
                    and not marker[2].strip(" \t")):
                open_fence = None
        elif marker and not (marker[1][0] == "`" and "`" in marker[2]):
            output += [escape("".join(lines_outside_code)), line]
            lines_outside_code, open_fence = [], marker[1]
        else:
            lines_outside_code.append(line)
    return "".join(output) + escape("".join(lines_outside_code))


def escape_text(text: str, after: str = "") -> str:
    """Text without active tags, code, entities or link syntax; ``after`` is the beginning of what follows it."""
    text = re.sub(r"\\(?=[!-/:-@\[-`{-~]|$)", r"\\\\", text)  # C:\temp needs no escape
    text = re.sub(r"\](?=[(:])|`|~(?=~~)|" + ENTITY_PATTERN + "|" + TAG_LIKE_PATTERN.pattern, r"\\\g<0>", text)
    last_sign = text[-1:]
    if last_sign + after in {"](", "]:", "~~"} or last_sign == "<" and TAG_LIKE_PATTERN.match("<" + after):
        text = text[:-1] + "\\" + last_sign
    return text


def escape_inline_text(value: str) -> str:
    """One line of source text for a heading, list item or link label."""
    return escape_pattern(r"[\[\]]", escape_text(" ".join(str(value).split())))


def deactivate_formulas(text: str) -> str:
    """Make formulas harmless: they may link to the web, but load nothing and change nothing on the page.

    MathJax and KaTeX have commands for that. "\\ href" is a space and four letters in every viewer,
    also in those that read the Markdown first, where "\\\\href" would be the command again.
    """
    formula = _FORMULA_START_PATTERN.search(text)
    if formula is None:
        return text
    defines_commands = _COMMAND_DEFINITION_PATTERN.search(text, formula.start())
    command = _RISKY_COMMAND_NAME_PATTERN if defines_commands else _RISKY_COMMAND_PATTERN
    return text[:formula.start()] + command.sub(r"\\ ", text[formula.start():])


def safe_link_target(uri: str) -> str | None:
    """The address as it stands in a Markdown link; None for schemes a viewer could run."""
    from urllib.parse import quote, urlsplit
    try:
        scheme = urlsplit(uri.strip()).scheme.lower()
    except ValueError:  # "http://[broken"
        return None
    if scheme not in {"http", "https", "mailto"}:
        return None
    return re.sub(ENTITY_PATTERN, "&amp;", quote(uri.strip(), safe=":/?#[]@!$&*+,;=%~"))


def markdown_link(label: str, uri: str) -> str | None:
    """A Markdown link for http(s)/mailto targets; None for others."""
    target = safe_link_target(uri)
    return None if target is None else f"[{escape_inline_text(label or uri)}](<{target}>)"


def with_start_of_next(texts):
    """Pairs of every text and the first character of the next one: "<" and "img" may stand in two nodes of a page."""
    texts = [text for text in texts if text]
    return zip(texts, [text[:1] for text in texts[1:]] + [""])


def description_without_path(description: str) -> str:
    """The description of a picture. Word 2007 wrote the path of its file there, which names the author's folders."""
    is_path = re.match(r"\s*(?:[A-Za-z]:[\\/]|\\\\|file:)", description)
    return re.split(r"[\\/]", description)[-1] if is_path else description


def replace_tokens(markdown: str, markdown_by_token: dict[str, str]) -> str:
    """The text with every token replaced by the Markdown that it stands for, in one pass."""
    if not markdown_by_token:
        return markdown
    return re.sub(r"(?:HDMLIST|OFFICEREFERENCE|EMBEDDEDPART)[0-9A-F]{32}",
                  lambda token: markdown_by_token.get(token[0], token[0]), markdown)


def titled_bullet_lists(groups) -> str:
    """("Links", items), ("Comments", items)... as titled bullet lists, skipping empty groups."""
    return "\n\n".join(title + ":\n" + "\n".join("- " + item for item in dict.fromkeys(items))
                         for title, items in groups if items)


def code_fence(text: str, language: str = "") -> str:
    """The text as a code block, with a fence longer than any run of backticks inside."""
    longest_run = max((len(backticks[0]) for backticks in re.finditer(r"`+", text)), default=0)
    fence = "`" * max(3, longest_run + 1)
    line_end = "" if text.endswith("\n") else "\n"
    return f"{fence}{language}\n{text}{line_end}{fence}\n"


def table_cell_text(value: str) -> str:
    """The text of a table cell, as readable as Markdown allows and never active.

    "&", "\\", "_" and "]" are ordinary characters unless they would start an entity, an escape,
    emphasis or a link: R&D, C:\\temp, first_name and [1] stay as they are.
    """
    if _ACTIVE_CHARACTER_PATTERN.search(value) is None:  # most cells
        return value
    value = value.replace("\r\n", "\n").replace("\r", "\n")
    value = re.sub(ENTITY_PATTERN, "&amp;", value)
    value = re.sub(r"\\(?=[!-/:-@\[-`{-~\n]|$)", r"\\\\", value)
    value = re.sub(r"[*`|]|<(?=[A-Za-z/!?])|(?<![^\W_])_|_(?![^\W_])|\](?=[(:\[])", r"\\\g<0>", value)
    if value.count("~") > 1:  # a pair strikes text out
        value = value.replace("~", "\\~")
    return value.replace("\n", "<br>")


def single_line_text(value: str) -> str:
    """Source text on one line outside a table."""
    return table_cell_text(" ".join(value.split())).replace("\\|", "|")


def escape_line_start(text: str) -> str:
    """Keep a paragraph a paragraph when it starts like a heading, list, quote or rule."""
    return _BLOCK_START_PATTERN.sub(r"\g<0>\\", text)


def pipe_table(rows: list[list[str]], escape=table_cell_text) -> str:
    """A Markdown table of these rows, the first one as its header; ``escape=None`` when the cells are Markdown."""
    column_count = max(map(len, rows), default=0)
    if not column_count:
        return ""
    if escape is not None:
        rows = [[escape(value) for value in row] for row in rows]
    lines = ["| " + " | ".join(row + [""] * (column_count - len(row))) + " |" for row in rows]
    lines.insert(1, "| " + " | ".join(["---"] * column_count) + " |")
    return "\n".join(lines) + "\n"


def metadata_section(title: str, content: str, kind: str) -> str:
    """Details of the source for programs, folded away in the Markdown and marked with comments."""
    if not re.fullmatch(r"[a-z0-9-]+", kind):
        raise ValueError("metadata kind must use lowercase letters, digits, or hyphens")
    safe_title = html.escape(title, quote=False)
    return (
        f'<!-- hybrid-metadata:{kind}:start -->\n'
        f"<details>\n<summary>{safe_title}</summary>\n\n"
        f"{content.rstrip()}\n\n</details>\n"
        f'<!-- hybrid-metadata:{kind}:end -->\n'
    )
