"""Small serializers which never normalize source values."""
import html
import re

# "<" that would open an HTML tag, comment or declaration in Markdown; "\\<" keeps it literal.
TAG_LIKE = re.compile(r"<(?=[A-Za-z/!?])")
# Line endings as CommonMark counts them; str.splitlines also splits on \u2028 and friends.
_LINE = re.compile(r"[^\r\n]*(?:\r\n|\r|\n)|[^\r\n]+")


def escape_tags(text: str) -> str:
    """Escape tag-like "<". An odd run of backslashes already does; "\\\\<" would undo the escape."""
    return re.sub(r"(\\*)" + TAG_LIKE.pattern,
                  lambda match: match[0] if len(match[1]) % 2 else match[1] + r"\<", text)


def escape_tags_outside_fences(text: str) -> str:
    """Escape tag-like "<" except inside top-level fenced code, where it is already literal.

    Only column-0 fences are skipped: an indented fence may sit in a list item that
    ends early, and a backslash shown in code is cheaper than live HTML outside it.
    Inline and indented code are escaped too, for the same reason.
    """
    output, fence = [], None
    for line in _LINE.findall(text):
        marker = re.match(r"^( {0,3})(`{3,}|~{3,})(.*)$", line.rstrip("\r\n"))
        if fence is not None:
            if marker and marker[2][0] == fence[0] and len(marker[2]) >= len(fence) and not marker[3].strip():
                fence = None
        elif marker and not marker[1] and not (marker[2][0] == "`" and "`" in marker[3]):
            fence = marker[2]
        else:
            line = escape_tags(line)
        output.append(line)
    return "".join(output)


def escape_inline(value: str) -> str:
    """One line of source text for a list item or link label: no live tags or link syntax."""
    value = " ".join(str(value).split())
    return escape_tags(value).replace("[", "\\[").replace("]", "\\]")


def markdown_link(label: str, uri: str) -> str | None:
    """A Markdown link for http(s)/mailto targets; None for schemes a viewer could run."""
    from urllib.parse import quote, urlsplit
    if urlsplit(uri.strip()).scheme.lower() not in {"http", "https", "mailto"}:
        return None
    return f"[{escape_inline(label or uri)}](<{quote(uri.strip(), safe=':/?#[]@!$&*+,;=%~')}>)"


def note_lists(groups) -> str:
    """("Links", items), ("Comments", items)... as titled bullet lists, skipping empty groups."""
    return "\n\n".join(title + ":\n" + "\n".join("- " + item for item in dict.fromkeys(items))
                         for title, items in groups if items)


def fenced(text: str, language: str = "") -> str:
    fence = "`" * max(3, 1 + max((len(m.group()) for m in re.finditer(r"`+", text)), default=0))
    return f"{fence}{language}\n{text}" + ("" if text.endswith("\n") else "\n") + f"{fence}\n"


def table(rows: list[list[str]]) -> str:
    if not rows:
        return ""
    width = max(map(len, rows))
    if not width:
        return ""
    def cell(value):
        # "&", "\" and "_" are ordinary characters unless they would start an entity,
        # an escape or emphasis: R&D, C:\temp and first_name stay readable.
        value = re.sub(r"&(?=#?\w+;)", "&amp;", value).replace("<", "&lt;")
        value = re.sub(r"\\(?=[!-/:-@\[-`{-~\r\n]|$)", r"\\\\", value)
        value = re.sub(r"(?<![^\W_])_|_(?![^\W_])", "&#95;", value)
        return (value.replace("|", "\\|").replace("`", "&#96;").replace("*", "&#42;")
                .replace("[", "&#91;").replace("]", "&#93;")
                .replace("\r\n", "\n").replace("\r", "\n").replace("\n", "<br>"))
    lines = ["| " + " | ".join(cell(v) for v in row + [""] * (width - len(row))) + " |" for row in rows]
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
