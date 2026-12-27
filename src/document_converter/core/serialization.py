"""Small serializers which never normalize source values."""
import html
import re
from bisect import bisect_right

# "<" that would open an HTML tag, comment or declaration in Markdown; "\\<" keeps it literal.
TAG_LIKE = re.compile(r"<(?=[A-Za-z/!?])")
ENTITY = r"&(?=#?\w+;)"  # Markdown would show the character it names
_ACTIVE = re.compile(r"[\\&*`|<_\]~\r\n]")
# What would start a heading, list, quote, rule or code block at the start of a line.
_LINE_START = re.compile(r"^(?:\d{1,9}(?=[.)](?:\s|$))|(?=#{1,6}(?:\s|$)|>|[+-](?:\s|$)|[=-]+\s*$|~~~))")
_FORMULA = re.compile(r"\$|\\begin\{|\\[(\[]")
_NEW_COMMAND = re.compile(r"\\(?:(?:future)?let|[gex]?def|(?:re)?newcommand|providecommand)(?![A-Za-z])")
_GAP = r"(?:\s|<br>|\\)*"  # a viewer that reads the Markdown first takes "\{" for "{", and MathJax a <br> for a space
_COMMANDS = (rf"\\(?=(?:(?:href|url)(?!{_GAP}\{{\s*(?:https?:|mailto:))|style|class|cssId|html[A-Z][A-Za-z]*|mmlToken|includegraphics"
             r"|require(?!\s*\{\w+\})|bbox(?!\s*\[[\w\s.,:;%#-]*\]))")
_COMMAND = re.compile(_COMMANDS + _GAP + r"[{}\[%])")
_COMMAND_NAMED = re.compile(_COMMANDS + "(?![A-Za-z]))")  # a new command may stand for it, without a brace behind it
# Line endings as CommonMark counts them; str.splitlines also splits on \u2028 and friends.
_LINE = re.compile(r"[^\r\n]*(?:\r\n|\r|\n)|[^\r\n]+")


def escape(pattern: str, text: str) -> str:
    """Escape what follows a run of backslashes, unless an odd run already does; "\\\\<" would undo the escape."""
    return re.sub(r"(?<!\\)(\\*)" + pattern, lambda match: match[0] if len(match[1]) % 2 else (
        match[1] + "\\" + match[0][len(match[1]):]), text)


def escape_tags(text: str) -> str:
    """Escape tag-like "<"."""
    return escape(TAG_LIKE.pattern, text)


_BEHIND = re.compile(r"(?:://|\bwww\.)\S*", re.I)
_CODE_BEHIND = re.compile(r"(?:://|\bwww\.)[^\s`<]*`", re.I)
_PIECE = re.compile(r"\\[!-/:-@\[-`{-~]|<[^<>\s`]*>|(`+)|(?:://|\bwww\.)(?:\\\S|[^\s`<])*+(?=(`+))", re.I)


def escape_behind_addresses(text: str) -> str:
    """Tags and code right behind a bare address, written so that no viewer takes their escape for a part of it.

    Many viewers turn "https://a.example/x" into a link and read on to the next space or "<": the backslash
    of "\\<" and the first backtick of code would belong to the address, and what follows would be live.
    """
    text = _BEHIND.sub(lambda found: re.sub(r"\\(\S)", lambda pair: "&lt;" if pair[1] == "<" else pair[0], found[0]), text)
    if _CODE_BEHIND.search(text) is None:
        return text
    runs, output, position = {}, [], 0
    for run in re.finditer("`+", text):
        runs.setdefault(len(run[0]), []).append(run.start())
    while found := _PIECE.search(text, position):
        end, ticks = found.end(), found[1] or found[2]
        output.append(text[position:end])
        if ticks:
            same = runs.get(len(ticks), [])
            closer = bisect_right(same, found.start(1) if found[1] else end)
            if closer < len(same):  # it is code
                if found[2]:
                    output.append(" ")
                else:
                    output.append(text[end:same[closer] + len(ticks)])
                    end = same[closer] + len(ticks)
        position = end
    return "".join(output) + text[position:]


_FENCE = re.compile(r"^[ \t>]*(?:(?:[-*+]|\d{1,9}[.)])[ \t]+)*(?:(`{3,})([^`\n]*)|(~{3,})([^\n]*))$", re.M)
_LOADING_DRAWING = re.compile(r"//|\burl\(|\bimg\b|\bimage\b|@import|#\w+;", re.I)


def outside_fences(text: str, change) -> str:
    """The text with ``change`` made to everything but fenced code; a drawing that names a picture becomes plain code."""
    output, position = [], 0
    while opening := _FENCE.search(text, position):
        fence, info = opening[1] or opening[3], opening[2] if opening[1] else opening[4]
        closing = re.compile(rf"^[ \t>]*{fence[0]}{{{len(fence)},}}[ \t]*$", re.M).search(text, opening.end())
        end = closing.end() if closing else len(text)
        code = text[opening.start():end]
        if info.strip().lower().startswith("mermaid") and _LOADING_DRAWING.search(code):
            code = code.replace(info, "", 1)  # viewers draw it, and load the picture from its server
        output += change(text[position:opening.start()]), code
        position = end
    return "".join(output) + change(text[position:])


def unsafe_target(address: str) -> bool:
    """Whether a link or picture address runs code or makes Windows open a file or a share."""
    unseen = r"[\x00-\x20\x7f-\xa0\u200b-\u200f\u2028\u2029\ufeff]"
    address = re.sub(r"\\(?=[:/&#;])", "", html.unescape(re.sub(unseen, "", address).lstrip("<")))
    address = re.sub(unseen, "", address).lower()
    scheme = re.match(r"([a-z][a-z0-9+.-]*):", address)
    return address[:2] in {"\\\\", "/\\", "\\/"} or scheme is not None and (
        scheme[1] not in {"http", "https", "mailto"} and not re.match("data:image/(?:png|jpeg|gif|webp|bmp);", address))


def _escape_links(text):
    """Break links and link definitions with an unsafe target, and turn pictures into links: a viewer
    would load them, which tells their server who reads the text."""
    def close(match):
        return match[0] if len(match[1]) % 2 or not unsafe_target(match[2]) else match[1] + "\\" + match[0][len(match[1]):]

    text = re.sub(r"(?<!\\)(\\*)\][(:](?=\s*(<[^<>\r\n]{0,400}|[^\s<>]{0,400}))", close, text)
    return escape(r"!(?=\[(?![^\[\]\r\n]*\]\((?:data:image/(?:png|jpeg|gif|webp|bmp);|(?!/)[\w./ -]+\))))", text)


def escape_active(text: str) -> str:
    """Text that may be Markdown already, without live HTML, unsafe links and pictures that load by themselves.

    Fenced code stays as it is, but only when every fence stands at the start of its line: viewers
    disagree about fences in lists, formulas and front matter, and a backslash shown in code is
    cheaper than live HTML outside it. Inline and indented code are escaped for the same reason.
    """
    if re.search(r"\A---|\$\$|^(?!```|~~~).*(?:```|~~~)", text, re.M):
        return escape_behind_addresses(_escape_links(escape_tags(text)))
    output, outside, fence = [], [], None
    for line in _LINE.findall(text):
        marker = re.match(r"^(`{3,}|~{3,})(.*)$", line.rstrip("\r\n"))
        if fence is not None:
            output.append(line)
            if marker and marker[1][0] == fence[0] and len(marker[1]) >= len(fence) and not marker[2].strip(" \t"):
                fence = None
        elif marker and not (marker[1][0] == "`" and "`" in marker[2]):
            output += [escape_behind_addresses(_escape_links(escape_tags("".join(outside)))), line]
            outside, fence = [], marker[1]
        else:
            outside.append(line)
    return "".join(output) + escape_behind_addresses(_escape_links(escape_tags("".join(outside))))


def escape_text(text: str, after: str = "") -> str:
    """Text without live tags, code, entities or link syntax, ``after`` being what follows it."""
    text = re.sub(r"\\(?=[!-/:-@\[-`{-~]|$)", r"\\\\", text)  # C:\temp needs no escape
    text = re.sub(r"\](?=[(:])|`|~(?=~~)|" + ENTITY + "|" + TAG_LIKE.pattern, r"\\\g<0>", text)
    if text[-1:] + after in {"](", "]:", "~~"} or text[-1:] == "<" and TAG_LIKE.match("<" + after):
        text = text[:-1] + "\\" + text[-1]
    return text


def escape_inline(value: str) -> str:
    """One line of source text for a heading, list item or link label."""
    return escape(r"[\[\]]", escape_text(" ".join(str(value).split())))


def still_formulas(text: str) -> str:
    """The text with formulas that link to nothing but the web, load nothing and change no page.

    MathJax and KaTeX have commands for that. "\\ href" is a space and four letters in every viewer,
    also in those that read the Markdown first, where "\\\\href" would be the command again.
    """
    formula = _FORMULA.search(text)
    if formula is None:
        return text
    command = _COMMAND_NAMED if _NEW_COMMAND.search(text, formula.start()) else _COMMAND
    return text[:formula.start()] + command.sub(r"\\ ", text[formula.start():])


def link_target(uri: str) -> str | None:
    """The address as it stands in a Markdown link; None for schemes a viewer could run."""
    from urllib.parse import quote, urlsplit
    try:
        scheme = urlsplit(uri.strip()).scheme.lower()
    except ValueError:  # "http://[broken"
        return None
    if scheme not in {"http", "https", "mailto"}:
        return None
    return re.sub(ENTITY, "&amp;", quote(uri.strip(), safe=":/?#[]@!$&*+,;=%~"))


def markdown_link(label: str, uri: str) -> str | None:
    """A Markdown link for http(s)/mailto targets; None for others."""
    target = link_target(uri)
    return None if target is None else f"[{escape_inline(label or uri)}](<{target}>)"


def following(texts):
    """Every text with the beginning of the next one: "<" and "img" may stand in two nodes of a page."""
    texts = [text for text in texts if text]
    return zip(texts, [text[:1] for text in texts[1:]] + [""])


def without_path(description: str) -> str:
    """A picture's description; Word 2007 wrote the path of the file, which names the author's folders."""
    return re.split(r"[\\/]", description)[-1] if re.match(r"\s*(?:[A-Za-z]:[\\/]|\\\\|file:)", description) else description


def put_back(markdown: str, parts: dict[str, str]) -> str:
    """The text with every token replaced by what it stands for, in one pass."""
    return re.sub(r"(?:HDMLIST|OFFICEREFERENCE|EMBEDDEDPART)[0-9A-F]{32}", lambda token: parts.get(token[0], token[0]), markdown) if parts else markdown


def note_lists(groups) -> str:
    """("Links", items), ("Comments", items)... as titled bullet lists, skipping empty groups."""
    return "\n\n".join(title + ":\n" + "\n".join("- " + item for item in dict.fromkeys(items))
                         for title, items in groups if items)


def fenced(text: str, language: str = "") -> str:
    fence = "`" * max(3, 1 + max((len(m.group()) for m in re.finditer(r"`+", text)), default=0))
    return f"{fence}{language}\n{text}" + ("" if text.endswith("\n") else "\n") + f"{fence}\n"


def cell_text(value: str) -> str:
    """The text of a table cell, as readable as Markdown allows and never active.

    "&", "\\", "_" and "]" are ordinary characters unless they would start an entity, an escape,
    emphasis or a link: R&D, C:\\temp, first_name and [1] stay as they are.
    """
    if _ACTIVE.search(value) is None:  # most cells
        return value
    value = value.replace("\r\n", "\n").replace("\r", "\n")
    value = re.sub(ENTITY, "&amp;", value)
    value = re.sub(r"\\(?=[!-/:-@\[-`{-~\n]|$)", r"\\\\", value)
    value = re.sub(r"[*`|]|<(?=[A-Za-z/!?])|(?<![^\W_])_|_(?![^\W_])|\](?=[(:\[])", r"\\\g<0>", value)
    if value.count("~") > 1:  # a pair strikes text out
        value = value.replace("~", "\\~")
    return value.replace("\n", "<br>")


def inline_text(value: str) -> str:
    """Source text on one line outside a table."""
    return cell_text(" ".join(value.split())).replace("\\|", "|")


def escape_line_start(text: str) -> str:
    """Keep a paragraph a paragraph when it starts like a heading, list, quote or rule."""
    return _LINE_START.sub(r"\g<0>\\", text)


def table(rows: list[list[str]], escape=cell_text) -> str:
    """A pipe table; ``escape=None`` when the cells are Markdown already."""
    width = max(map(len, rows), default=0)
    if not width:
        return ""
    if escape is not None:
        rows = [[escape(value) for value in row] for row in rows]
    lines = ["| " + " | ".join(row + [""] * (width - len(row))) + " |" for row in rows]
    lines.insert(1, "| " + " | ".join(["---"] * width) + " |")
    return "\n".join(lines) + "\n"


def metadata_section(title: str, content: str, kind: str) -> str:
    """Keep machine-readable source evidence distinct but inside Markdown."""
    if not re.fullmatch(r"[a-z0-9-]+", kind):
        raise ValueError("metadata kind must use lowercase letters, digits, or hyphens")
    safe_title = html.escape(title, quote=False)
    return (
        f'<!-- hybrid-metadata:{kind}:start -->\n'
        f"<details>\n<summary>{safe_title}</summary>\n\n"
        f"{content.rstrip()}\n\n</details>\n"
        f'<!-- hybrid-metadata:{kind}:end -->\n'
    )
