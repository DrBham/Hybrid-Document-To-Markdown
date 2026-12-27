"""Read Jupyter notebooks (nbformat 3 and 4).

Markdown cells stay as written, but nothing in them may become active: ``_Cleaner`` finds the code in them the
way CommonMark does, leaves it alone, and cleans raw HTML and link targets everywhere else.
"""
from base64 import b64decode
from bisect import bisect_left
from hashlib import sha256
from html import escape, unescape
import json
from pathlib import Path
import re
from urllib.parse import quote, unquote
from uuid import uuid4

from ..core import progress
from ..core.models import UnsupportedSource
from ..core.serialization import escape_behind_addresses, fenced, outside_fences
from ..embedded_media.converter import encode_image_data_uri, plain_data_uri
from ..embedded_media.pictures import save_picture
from .embedded import part_token
from .local_html_converter import BLOCKS, SAFE_SCHEMES, LocalHtmlConverter, restore, with_pictures

NOT_A_NOTEBOOK = ("This file is damaged or is not a Jupyter notebook. "
                  "Open it in Jupyter or VS Code, save it again, and convert the new copy.")
LINKED_PICTURES = "Pictures on the web or in separate files are linked, not included."

# Block structure ------------------------------------------------------------------------------------------------------

MAX_NESTING = 40
_CONTROL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_LINE_PREFIX = re.compile(r"[ \t>*+\-\d.)]*")
_QUOTE_MARK = re.compile(r" {0,3}> ?")
_HEADING = re.compile(r" {0,3}#{1,6}(?: |$)")
_UNDERLINE = re.compile(r" {0,3}(?:=+|-+) *$")
_RULE = re.compile(r" {0,3}([-*_])(?: *\1){2,} *$")
_FENCE = re.compile(r"( {0,3})(`{3,}(?=[^`]*$)|~{3,})")
_ITEM = re.compile(r" {0,3}(?:[-+*]|(\d{1,9})[.)])(?= |$)")
_NAME, _SPACE = r"[A-Za-z][A-Za-z0-9-]*", r"[\s\ufeff]"
_TAG = (rf"</?{_NAME}(?:{_SPACE}++[A-Za-z_:][\w.:-]*+(?:{_SPACE}*+=" rf"{_SPACE}*+(?:[^\s\"'=<>`]++|'[^']*+'|\"[^\"]*+\"))?+)*+"
        rf"{_SPACE}*+/?>")
_HTML_BLOCK = (
    (re.compile(r" {0,3}<(?:script|pre|style|textarea)(?=[\s>]|$)", re.I), re.compile("</(?:script|pre|style|textarea)>", re.I)),
    (re.compile(r" {0,3}<!--"), re.compile("-->")),
    (re.compile(r" {0,3}<\?"), re.compile(r"\?>")),
    (re.compile(r" {0,3}<![A-Za-z]"), re.compile(">")),
    (re.compile(r" {0,3}<!\[CDATA\["), re.compile(r"\]\]>")),
    (re.compile(r" {0,3}</?(?:address|article|aside|base|basefont|blockquote|body|caption|center|col|colgroup|dd|details|"
                r"dialog|dir|div|dl|dt|fieldset|figcaption|figure|footer|form|frame|frameset|h[1-6]|head|header|hr|html|"
                r"iframe|legend|li|link|main|menu|menuitem|meta|nav|noframes|ol|optgroup|option|p|param|search|section|"
                r"source|summary|table|tbody|td|template|tfoot|th|thead|title|tr|track|ul)(?=[\s>]|/>|$)", re.I), None),
)
_LONE_TAG = re.compile(rf" {{0,3}}{_TAG}\s*$")


class _TooDeep(Exception):
    pass


def _leaves(text):
    """Split Markdown into leaf blocks by the rules of CommonMark: [kind, [(prefix, text) of each line]].

    "text" is a paragraph or heading, "html" raw HTML, "code" code with its fences, "" a blank line, rule or underline.
    The prefix holds the marks of the quotes and list items around the block.
    """
    leaves, holders = [], []  # a holder is 0 for a quote, or [width, still empty] for a list item
    leaf, ends = "", None  # the open leaf, and the expression that ends it
    for line in text.split("\n"):
        original, start = line, _LINE_PREFIX.match(line)[0]
        if "\t" in start:
            line = start.expandtabs(4) + line[len(start):]
        blank = not line.strip(" ")
        position = matched = 0
        for holder in holders:
            if not holder:
                mark = _QUOTE_MARK.match(line, position)
                if mark is None:
                    break
                position = mark.end()
            elif blank or not line[position:].strip(" "):
                if holder[1]:
                    break
            elif line[position:position + holder[0]].isspace() and len(line) > position + holder[0]:
                position += holder[0]
                holder[1] = False
            else:
                break
            matched += 1
        inside = matched == len(holders)
        rest = line[position:] if position or leaf != "code" else original
        if leaf in {"code", "html"} and ends and inside:
            leaves[-1][1].append((line[:position], rest))
            if ends.search(rest) if leaf == "html" else ends.fullmatch(line, position):
                leaf = ""
            continue
        if leaf == "html" and inside and rest.strip(" "):
            leaves[-1][1].append((line[:position], rest))
            continue
        paragraph, started = leaf == "text", False
        while True:
            rest = line[position:]
            indent = len(rest) - len(rest.lstrip(" "))
            goes_on, ends = paragraph and not started, None
            if not rest.strip(" "):
                kind = "blank"
            elif indent >= 4:
                kind = "text" if goes_on else "indented"
            elif mark := _QUOTE_MARK.match(rest):
                holders[matched:] = [0]
                position, matched, started = position + mark.end(), matched + 1, True
                if matched > MAX_NESTING:
                    raise _TooDeep
                continue
            elif _HEADING.match(rest):
                kind = "heading"
            elif mark := _FENCE.match(rest):
                kind, ends = "code", re.compile(rf" {{0,3}}{mark[2][0]}{{{len(mark[2])},}}[ \t]*")
            elif rest[indent] == "<" and (found := next(((True, end) for begin, end in _HTML_BLOCK if begin.match(rest)), None)
                                          or not goes_on and _LONE_TAG.match(rest) and (True, None)):
                kind, ends = "html", found[1]
            elif goes_on and inside and _UNDERLINE.match(rest):
                kind = "mark"
            elif _RULE.match(rest):
                kind = "mark"
            elif (mark := _ITEM.match(rest)) and not (goes_on and inside and (
                    not rest[mark.end():].strip(" ") or mark[1] and int(mark[1]) != 1)):
                after = rest[mark.end():]
                gap = len(after) - len(after.lstrip(" "))
                width = mark.end() + (gap if gap <= 4 and after.strip(" ") else 1)
                holders[matched:] = [[width, not after.strip(" ")]]
                position, matched, started = min(position + width, len(line)), matched + 1, True
                if matched > MAX_NESTING:
                    raise _TooDeep
                continue
            else:
                kind = "text"
            break
        if not (kind == "text" and goes_on):  # else the paragraph goes on, even with fewer marks in front
            del holders[matched:]
        row = (line[:position], rest)
        if kind == "text" and goes_on:
            leaves[-1][1].append(row)
        elif kind == "indented":
            leaves.append(["code", [row if position else ("", original)]])
        else:
            leaves.append([{"blank": "", "mark": "", "heading": "text"}.get(kind, kind), [row]])
        leaf = kind if kind in {"text", "code", "html"} else ""
        if leaf == "html" and ends and ends.search(rest):
            leaf = ""
    if leaf == "code":  # never closed: it would swallow the cells below
        prefix, first = leaves[-1][1][0]
        leaves[-1][1].append((_prefix_below(prefix), _FENCE.match(first)[2]))
    return leaves


def _prefix_below(prefix):
    return re.sub("[^> ]", " ", prefix)


# Text -----------------------------------------------------------------------------------------------------------------

_SPECIAL = re.compile(r"\\begin\{|\\[!-/:-@\[-`{-~]|`+|\$\$?|<(?=[A-Za-z/!?])|!?\[|\]")
_MATH = re.compile(r"\$\$[^$`]+\$\$|\$(?=[^\s$])[^$`]*(?<=[^\s\\])\$(?!\d)"
                   r"|\\begin\{[A-Za-z]+\*?\}(?:[^`\\]|\\(?!(?:begin|end)\{))*+\\end\{")
_LIVE = re.compile(r"(?<!\\)((?:\\\\)*)(<(?=[A-Za-z/!?])|\](?=[(:]))")
_FULL_TAG = re.compile(_TAG)
_OPENING = re.compile(r"<(?=[A-Za-z/!?])")
_LOOSE_TAG = re.compile("<[^<>]*>")
_EMPTY_TAGS = re.compile(r"<!--(?:[^-]|-(?!->))*+-->|</?(?:div|span|center|p|br|hr|font|section|details|a|b|i|strong|em)\b[^<>]*>", re.I)
_ATTRIBUTE = re.compile(rf"{_SPACE}([A-Za-z_:][\w.:-]*+)(?:{_SPACE}*+={_SPACE}*+([^\s\"'=<>`]++|'[^']*+'|\"[^\"]*+\"))?+")
_AUTOLINK = re.compile(r"<(?:([A-Za-z][A-Za-z0-9+.-]{1,31}):[^\s<>]*|[\w.!#$%&'*+/=?^`{|}~-]+@[\w.-]+)>")
_TARGET = re.compile(r"\][(:]\s*(?:<([^<>\n]*)>|((?:[^\s()<>]|\([^\s()<>]*\))*))")
_ADDRESS = re.compile(r"[(:]\s*+(?:<([^\n]{0,120})|(\S{0,120}))")
_REFERENCE = re.compile(r"\]\[([^\[\]\n]*)\]|\]")
_LINK_END = re.compile(r"""\](?:\[[^\[\]\n]*\]|\(\s*(?:<[^<>\n]*>|(?:[^\s()<>]|\([^\s()<>]*\))*)(?:\s+(?:"[^"\n]*"|'[^'\n]*'))?\s*\))""")
_LABEL = re.compile(r"\[([^\[\]\n]{1,200})\]")
_DEFINITION = re.compile(r"^[ \t>]*(?:(?:[-*+]|\d{1,9}[.)])[ \t>]+)*\[([^\[\]\n]{1,200})\]:[ \t]*(?:\n[ \t>]*)?(.+)", re.M)
_CLOSERS = (("<!--", "-->"), ("<![CDATA[", "]]>"), ("<?", "?>"), ("<!", ">"))
_WITH_CONTENT = {"script", "style", "iframe", "object", "template", "noscript", "title", "textarea", "noembed", "noframes", "xmp"}
_PLAIN_TAGS = {"b", "strong", "i", "em", "u", "s", "del", "ins", "strike", "sub", "sup", "br", "kbd", "code", "samp", "var", "mark",
               "q", "cite", "abbr", "small", "ul", "ol", "li", "p"}
_DROPPED_TAGS = {*BLOCKS, *_WITH_CONTENT, "a", "acronym", "applet", "area", "audio", "base", "bdi", "bdo", "big", "blink", "body",
                 "button", "canvas", "caption", "col", "colgroup", "data", "datalist", "dfn", "dialog", "embed", "font", "frame",
                 "frameset", "g", "head", "hgroup", "html", "img", "image", "input", "label", "legend", "link", "map", "marquee",
                 "math", "menu", "meta", "meter", "nobr", "object", "optgroup", "option", "output", "param", "path", "picture",
                 "plaintext", "progress", "rp", "rt", "ruby", "select", "slot", "source", "span", "svg", "tbody", "td", "tfoot",
                 "th", "thead", "time", "tr", "track", "tt", "video", "wbr"}


def _attributes(tag):
    return {name.lower(): unescape(value.strip("\"'")) for name, value in reversed(_ATTRIBUTE.findall(tag))}


def _scheme(address):
    """The scheme a viewer could read into a target, however it is written; None when it cannot be told."""
    named = unescape(address)
    plain = re.sub(r"[\x00-\x20]", "", re.sub(r"\\(?=[!-/:-@\[-`{-~])", "", named))
    if {named.lstrip()[:2], plain[:2]} & {"\\\\", "/\\", "\\/"}:
        return "file"  # Windows signs in to the server of such a path as soon as something opens it
    match = re.match(r"([A-Za-z][A-Za-z0-9+.-]*):", plain)
    if match:
        return plain[:40].lower() if match[1].lower() == "data" else match[1].lower()
    return None if len(address) >= 120 and re.fullmatch(r"[A-Za-z0-9+.-]*", plain) else ""


def _on_the_web(address):
    return _scheme(address) in {"http", "https"} or unescape(address).lstrip().startswith("//")


def _safe(scheme, picture=False):
    if scheme is not None and scheme.startswith("data:"):
        return re.match(r"data:image/(?:png|jpe?g|gif|webp|bmp)[;,]", scheme) is not None or (
            picture and scheme.startswith("data:image/svg+xml"))
    return scheme == "" or scheme in SAFE_SCHEMES


class _Page(Path):
    """A page in memory. A file for each fragment costs far more than reading it: virus scanners look into every one."""

    text = ""

    def read_bytes(self):
        return self.text.encode()


class _Cleaner:
    """Markdown and HTML of a notebook as Markdown that holds nothing active."""

    def __init__(self, folder, options):
        self.folder, self.options = folder, options
        self.warnings, self.labels, self.remote, self.pictures = [], {}, set(), 0
        self.mark, self.attached = "HYBRIDPICTURE" + uuid4().hex, {}  # a notebook must not know the name of its picture

    def warn(self, text):
        if text not in self.warnings:
            self.warnings.append(text)

    def picture(self, data):
        """The data URI of a picture given as Base64 or SVG source; "" when it cannot be shown."""
        try:
            data = data.encode() if "<svg" in data[:4096] else b64decode(data)
        except ValueError:
            return ""
        name = save_picture(data, self.folder, self.pictures + 1)
        if name is None:
            return ""
        self.pictures += 1
        return encode_image_data_uri(self.folder / name)

    def shared(self, data):
        """What stands for an attached picture until the end: a notebook may show it many times."""
        name = self.mark + sha256(data.encode()).hexdigest()
        self.attached[name] = data
        return name

    def html(self, page, attachments=()):
        whole = page.rfind("-->")  # a comment or tag that never ends would hide the text behind it, and takes minutes to parse
        page = _OPENING.sub(lambda match: match[0] if (
            match.start() < whole if page.startswith("<!--", match.start()) else
            _FULL_TAG.match(page, match.start()) or _LOOSE_TAG.match(page, match.start())) else "&lt;", page)
        if not _EMPTY_TAGS.sub("", page).strip():
            return ""  # most often the <div> or </div> around Markdown
        if attachments:
            page = re.sub(r"(\ssrc\s*=\s*[\"']?)(attachment:[^\"'<>]+)",
                          lambda match: match[1] + (attachments.get(_attachment(match[2])) or match[2]), page, flags=re.I)
        source = _Page(self.folder, "part.html")
        source.text = page
        try:
            result = LocalHtmlConverter(self.options).convert(source)
        except Exception:  # one broken fragment must not take the notebook down
            self.warn("Some HTML in this notebook could not be read; its source is shown as code.")
            return fenced(page, "html").strip("\n")
        for warning in result.warnings:
            self.warn(LINKED_PICTURES if "HTML image" in warning else warning)
        # The page has no definitions, but another cell may have one for "![name]".
        return outside_fences(result.markdown.strip("\n"), lambda text: re.sub(r"!(?=\[(?!(?:\\.|[^\[\]\\])*+\]\(data:))", r"!\\", text))

    def markdown(self, text, attachments=None):
        text = _CONTROL.sub("", re.sub(r"\r\n?", "\n", text)).strip("\n")
        source, self.held = text, {}
        self.attachments, self.renamed = attachments or {}, self.new_labels(text)
        try:
            for _ in range(6):  # what a removed tag leaves behind is read again, until nothing changes
                before, text = text, self.rewrite(_leaves(self.at_the_margin(text)))
                self.renamed = {}
                if text == before:
                    return restore(text, self.held).strip("\n")
        except _TooDeep:
            pass
        self.warn("Text that nests too deeply or is damaged is shown as code.")
        return fenced(source).strip("\n")

    @staticmethod
    def at_the_margin(text):
        """Behind the list of another cell, text that starts with an indent would belong to that list."""
        text = re.sub(r"^(?:[ \t]*\n)+", "", text)
        start = re.match(r"[ \t]+", text)
        code = start and re.match(r"(?:(?: {4}| {0,3}\t)[^\n]*(?:\n|$)|[ \t]*\n)+", text)
        if code:
            return fenced(re.sub(r"(?m)^(?: {4}| {0,3}\t)", "", code[0].rstrip())) + "\n" + text[code.end():]
        return text[start.end():] if start else text

    def new_labels(self, text):
        """Labels this cell shares with an earlier one; each cell has its own notes and link targets."""
        renamed = {}
        for label, target in _DEFINITION.findall(text):
            key = label.casefold()
            if self.labels.setdefault(key, target) != target and key not in renamed:
                number = 2
                while f"{key}-{number}" in self.labels:
                    number += 1
                renamed[key] = f"{label}-{number}"
                self.labels[f"{key}-{number}"] = target
            if _on_the_web(target.lstrip("<")):
                self.remote |= {key, renamed.get(key, key).casefold()}
        return renamed

    def hold(self, value, inline=False):
        token = part_token().replace("EMBEDDEDPART", "PRESERVEDSCRIPT" if inline else "PRESERVED")
        self.held[token] = value
        return token

    def rewrite(self, leaves):
        lines, position, whole = [], 0, True
        while position < len(leaves):
            kind, rows = leaves[position]
            position += 1
            if kind == "text":
                new = self.inline("\n".join(row for _, row in rows)).split("\n")
                new = [row for row in new if row.strip(" ")] or [""]
                prefixes = [prefix for prefix, _ in rows] + [rows[-1][0]] * len(new)
                named = re.match(r" {0,3}\[", new[0]) is not None
                for prefix, row in zip(prefixes, new):
                    if named and _LONE_TAG.match(row):  # some viewers end a definition here and start raw HTML
                        lines.append(_prefix_below(prefix).rstrip())
                    lines.append(prefix + row)
            elif kind == "html":
                if whole and not any(prefix for prefix, _ in rows):
                    end = self.end_of_table(leaves, position)
                    whole = end is not None  # look for the end of an endless table once
                    for _, more in leaves[position:end or position]:
                        rows = rows + more
                    position = end or position
                prefix, below = rows[0][0], _prefix_below(rows[0][0]).rstrip()
                if lines and lines[-1].strip(" >"):
                    lines.append(below)
                markdown = self.html("\n".join(row for _, row in rows), self.attachments)
                if markdown or prefix.strip(" >"):
                    lines += [(prefix + (self.hold(markdown) if markdown else "")).rstrip(), below]
                if lines[-1:] == [""] and position < len(leaves) and leaves[position][1] == [("", "")]:
                    position += 1  # one blank line is enough
            else:
                lines += [prefix + row for prefix, row in rows]
        return "\n".join(lines).strip("\n")

    @staticmethod
    def end_of_table(leaves, position):
        """Where the leaves of a table or list end whose rows stand apart; None when it never ends."""
        depth = 0
        for index in range(position - 1, len(leaves)):
            for _, row in leaves[index][1]:
                for mark in re.findall(r"<(/?)(?:table|ul|ol|dl)\b", row, re.I):
                    depth += -1 if mark else 1
            if depth <= 0:
                return index + 1
        return None

    def inline(self, text):
        output, position, brackets, runs, self.closers = [], 0, [], None, {}
        while special := _SPECIAL.search(text, position):
            start, end, mark = special.start(), special.end(), special[0]
            piece = mark
            if mark[0] == "`":
                if runs is None:
                    runs = {}
                    for run in re.finditer("`+", text):
                        runs.setdefault(len(run[0]), []).append(run.start())
                same = runs.get(len(mark), [])
                index = bisect_left(same, end)
                if index < len(same):
                    end = same[index] + len(mark)
                    piece = text[start:end]
                    # Viewers with math, tables or a bracket that stays open may see no code here.
                    piece = self.disarm(text, start, end, "\\<", "\\]")
            elif mark[0] == "$" or mark == "\\begin{":
                math = _MATH.match(text, start)
                if math:
                    end = math.end()
                    piece = self.disarm(text, start, end, "\\lt ", "] ")
            elif mark == "<":
                piece, end = self.tag(text, start)
            elif mark[-1] == "[":
                brackets.append([mark[0] == "!", len(output) + 1, end, ""])
                label = _LABEL.match(text, end - 1) if self.renamed else None
                if label and label[1].casefold() in self.renamed:
                    new, end = f"[{self.renamed[label[1].casefold()]}]", label.end()
                    brackets.pop()
                    if text[end:end + 1] == ":" or mark == "[" and text[start - 1:start] == "]" or label[1][0] == "^":
                        piece = new
                    elif text[end:end + 1] == "(":
                        piece = mark + label[1] + "]"
                    else:
                        piece = mark + label[1] + "]" + new
                        end += 2 * text.startswith("[]", end)
            elif mark == "]":
                picture, opened, inside, linked = brackets.pop() if brackets else (False, 0, 0, "")
                if text[end:end + 1] in {"(", ":"}:
                    remote = picture and _on_the_web(_address(text, start))
                    piece, end = self.target(text, start, picture)
                elif picture:
                    name = _REFERENCE.match(text, start)[1] or text[inside:start]
                    remote = name.casefold() in self.remote
                    if name.casefold() not in self.labels:
                        output[opened] = "!\\["  # another cell may define the label
                else:
                    remote = False
                whole = _LINK_END.match(text, start) if remote or linked else None
                if remote:  # as in web pages: a viewer would load the picture, and tell its server who reads this
                    self.warn(LINKED_PICTURES)
                    label = "" if text[inside:start].strip() else "Picture"
                    if whole and brackets and not brackets[-1][0]:  # a link cannot stand in a link
                        output[opened], piece, end = "", label, whole.end()
                        brackets[-1][3] += f" ([Picture{whole[0]})"
                    else:
                        output[opened] = "[" + label
                elif linked:
                    if whole and piece != "\\]":
                        piece, end = whole[0], whole.end()
                    piece += linked
            output += text[position:start], piece
            position = end
        return escape_behind_addresses("".join(output) + text[position:] + "".join(linked for *_, linked in brackets))

    @staticmethod
    def disarm(text, start, end, less, bracket):
        """Code or math that another viewer could take for text: tags and unsafe targets in it must not work there."""
        def replace(match):
            at = start + match.end(1)
            if match[2] == "]":
                scheme, opening = _scheme(_address(text, at)), text.rfind("![", start, at)
                live = not _safe(scheme) or opening >= 0 and scheme in {"http", "https"} and "]" not in text[opening:at]
            elif auto := _AUTOLINK.match(text, at):  # std::vector<std::string> is code
                live = re.match("(?:java|vb)script$|data$|file$|ms-", auto[1] or "", re.I) is not None
            else:
                tag = _FULL_TAG.match(text, at)
                live = text[at + 1] in "!?" or tag is not None and (
                    " " in tag[0].strip() or "=" in tag[0] or re.sub(r"\W", "", tag[0]).lower() in _WITH_CONTENT)
            return match[1] + ({"<": less, "]": bracket}[match[2]] if live else match[2])
        return _LIVE.sub(replace, text[start:end])

    def target(self, text, start, picture):
        """The "](target" or "]:target" at ``start``, with an attachment as data; no link when it is unsafe."""
        scheme = _scheme(_address(text, start))
        if scheme == "attachment":
            match = _TARGET.match(text, start)
            name = _attachment(match[1] or match[2])
            data = self.attachments.get(name)
            if data:
                data = self.shared(data) if picture and text[start + 1] == "(" else data
                return text[start:start + 2] + (" " if text[start + 1] == ":" else "") + self.hold(data, inline=True), match.end()
            self.warn(f"An attached picture is missing from the notebook: {name}")
            return text[start:start + 2], start + 2
        if not _safe(scheme, picture):
            self.warn("Unsupported link scheme removed.")
            return "\\]", start + 1
        if scheme.startswith("data:") and (match := _TARGET.match(text, start)):
            address = unescape(match[1] or match[2])
            clean = plain_data_uri(address) or address
            return text[start:start + 2] + (" " if text[start + 1] == ":" else "") + self.hold(clean, inline=True), match.end()
        if picture and not scheme.startswith("data:") and not text.startswith("PRESERVED", start + 2):
            self.warn(LINKED_PICTURES)
        return text[start:start + 2], start + 2

    def tag(self, text, start):
        """What stands for the raw HTML at ``start``, and where it ends."""
        if text[start + 1] in "!?":
            closer = next(closer for opener, closer in _CLOSERS if text.startswith(opener, start)) if (
                text.startswith(("<!--", "<![CDATA[", "<?"), start) or text[start + 2:start + 3].isalpha()) else None
            end = self.find(text, closer, start + 2) if closer else -1
            return ("", end + len(closer)) if end >= 0 else ("\\<", start + 1)
        match = _FULL_TAG.match(text, start)
        if match is None:
            link = _AUTOLINK.match(text, start)
            return (link[0], link.end()) if link and _safe((link[1] or "").lower()) else ("\\<", start + 1)
        closing, name = match[0][1] == "/", re.match(r"</?([A-Za-z0-9-]+)", match[0])[1].lower()
        if name in _PLAIN_TAGS:
            return f"<{'/' * closing}{name}>", match.end()
        if name not in _DROPPED_TAGS:
            return "\\<", start + 1
        if closing:
            return "</a>" if name == "a" else " " if name in BLOCKS else "", match.end()
        attributes = _attributes(match[0])
        if name == "a":
            address, anchor = attributes.get("href", ""), attributes.get("id") or attributes.get("name") or ""
            kept = f' href="{escape(address)}"' if address and _safe(_scheme(address)) else ""
            return f"<a{kept}" + (f' id="{escape(anchor)}"' if anchor else "") + ">", match.end()
        if name in {"img", "image"}:
            return self.image(attributes), match.end()
        if name in _WITH_CONTENT:
            end = self.find(text, "</" + name, match.end())
            end = match.end() if end < 0 else max(text.find(">", end) + 1, end + len(name) + 2)
            address = attributes.get("src", "") if name == "iframe" else ""
            return f"<{quote(address, safe=':/?#[]@!$&*+,;=%~')}>" if address.startswith(("http://", "https://")) else "", end
        return " " if name in BLOCKS else "", match.end()

    def find(self, text, closer, start):
        """text.find, ignoring case; remembers a closer that does not come again."""
        if self.closers.get(closer, start) < 0:
            return -1
        match = re.compile(re.escape(closer), re.I).search(text, start)
        self.closers[closer] = match.start() if match else -1
        return self.closers[closer]

    def image(self, attributes):
        address, alt = attributes.get("src", "").strip(), " ".join(attributes.get("alt", "").split())
        label = re.sub(r"[\\\[\]`<$]", r"\\\g<0>", alt)
        scheme = _scheme(address)
        if scheme == "attachment" and (data := self.attachments.get(_attachment(address))):
            return f"![{label}]({self.hold(self.shared(data), inline=True)})"
        if not address or not _safe(scheme, picture=True):
            return f"\\[Picture not included: {label or 'no description'}\\]"
        if scheme.startswith("data:"):
            address = plain_data_uri(address) or address
        else:
            self.warn(LINKED_PICTURES)
        return f"![{label}]({re.sub(r'[\s<>()\\]', lambda match: quote(match[0]), address)})"


def _attachment(address):
    return unquote(unescape(address)).strip()[len("attachment:"):]


def _address(text, start):
    """The beginning of the target behind the "]" at ``start``: enough of it to tell its scheme."""
    match = _ADDRESS.match(text, start + 1)
    return match[1] or match[2] or ""


# Notebook -------------------------------------------------------------------------------------------------------------

_ANSI = re.compile(r"\x1b(?:\[[0-?]*[ -/]*[@-~]|\][^\x07\x1b]*(?:\x07|\x1b\\)?|[@-Z\\^_])")
_LANGUAGES = {"ipython": "python", "ipython3": "python", "python3": "python", "python2": "python", "ir": "r", "c++": "cpp", "c++11": "cpp",
              "c++14": "cpp", "c++17": "cpp", "c++20": "cpp", "c#": "csharp", "f#": "fsharp", "sos": "", "text": "", "none": ""}
_MAGICS = {"bash", "sh", "cmd", "powershell", "html", "javascript", "latex", "markdown", "svg", "sql", "ruby", "perl", "python",
           "r", "julia", "cython", "yaml", "json", "css", "js", "python2", "python3", "pypy", "fortran", "bigquery"}
_OLD_KEYS = {"text": "text/plain", "html": "text/html", "png": "image/png", "jpeg": "image/jpeg", "svg": "image/svg+xml",
             "latex": "text/latex", "markdown": "text/markdown", "json": "application/json",
             "javascript": "application/javascript"}
_PLACEHOLDER = re.compile(r"<IPython\.core\.display\.\w+ object>")
_HIDING_TAGS = re.compile(r"(?:remove|hide|hidden|collapse)(?:[-_](?:cell|input|output|code|all))?$", re.I)


def _dict(value):
    return value if isinstance(value, dict) else {}


def _list(value):
    return value if isinstance(value, list) else []


def _text(value):
    """A string of the format, which may also be stored as a list of lines."""
    value = value if isinstance(value, str) else "".join(part for part in _list(value) if isinstance(part, str))
    return value if value.isascii() else value.encode("utf-16", "surrogatepass").decode("utf-16", "replace")


def _screen(text):
    """Terminal output as it looks in the end: no colours, and progress bars only in their last state."""
    text = _ANSI.sub("", text).replace("\r\n", "\n")
    if "\r" in text or "\b" in text:
        text = "\n".join(map(_overwritten, text.split("\n")))
    return _CONTROL.sub("", text)


def _overwritten(line):
    if "\b" in line:
        kept = []
        for char in line:
            if char != "\b":
                kept.append(char)
            elif kept and kept[-1] != "\r":
                kept.pop()
        line = "".join(kept)
    states = line.split("\r")
    line = states.pop()
    for state in reversed(states):
        line += state[len(line):]
    return line


def _load(source):
    """The notebook, or the cells that can still be read of a damaged one, and whether it is damaged."""
    data = source.read_bytes()
    try:
        return json.loads(data), False
    except (ValueError, RecursionError):
        text = data.decode(json.detect_encoding(data), "replace").removeprefix("\ufeff")
    decoder, cells, position, failures = json.JSONDecoder(strict=False), [], 0, 0
    cell = re.compile(r'\{\s*"(?:attachments|cell_type)"\s*:')
    while failures < 200 and (match := cell.search(text, position)):
        try:
            found, position = decoder.raw_decode(text, match.start())
            cells.append(found)
        except (ValueError, RecursionError):
            position, failures = match.end(), failures + 1
    language = re.search(r'"language"\s*:\s*"([\w+#-]{1,20})"', text)
    return {"cells": cells, "metadata": {"kernelspec": {"language": language[1] if language else ""}}}, True


class _Notebook:
    def __init__(self, notebook, folder, options):
        self.cleaner = _Cleaner(folder, options)
        self.metadata = _dict(notebook.get("metadata"))
        self.cells = _list(notebook.get("cells"))
        for sheet in _list(notebook.get("worksheets")):
            self.cells = self.cells + _list(_dict(sheet).get("cells"))
        self.language = self.language_name(_dict(self.metadata.get("language_info")).get("name")
                                           or _dict(self.metadata.get("kernelspec")).get("language")
                                           or _dict(self.metadata.get("kernelspec")).get("name"))
        self.hidden = 0

    @staticmethod
    def language_name(name):
        name = name.strip().lower() if isinstance(name, str) else ""
        name = _LANGUAGES.get(name, name)
        return name if re.fullmatch(r"[a-z][a-z0-9+#.-]{0,30}", name) else ""

    def convert(self):
        blocks = []
        for index, cell in enumerate(self.cells, 1):
            blocks += self.cell(_dict(cell))
            progress.report(index, len(self.cells))
        if self.hidden:
            self.cleaner.warn(f"{self.hidden} cell(s) are marked as hidden in the notebook; their content is included.")
        return with_pictures("\n\n".join(filter(None, blocks)), self.cleaner.mark, self.cleaner.attached, self.cleaner.options.max_output_bytes)

    def cell(self, cell):
        kind, metadata = cell.get("cell_type"), _dict(cell.get("metadata"))
        source = _text(cell.get("source", cell.get("input")))
        outputs = _list(cell.get("outputs"))
        self.hidden += self.is_hidden(metadata, source, outputs)
        if kind == "code":
            language = _dict(metadata.get("vscode")).get("languageId") or cell.get("language") or self.language
            return [self.code(source, self.language_name(language)), *self.outputs(outputs)]
        if kind == "raw":
            form = str(metadata.get("raw_mimetype") or metadata.get("format") or "").removeprefix("text/")
            if form != "markdown":
                return [self.code(source, form.removeprefix("x-") if form in {"html", "latex", "x-rst", "x-python"} else "")]
        if kind == "heading":
            level = cell.get("level")
            source = "#" * (min(max(level, 1), 6) if isinstance(level, int) else 1) + " " + " ".join(source.split())
        pictures = {}
        for name, forms in _dict(cell.get("attachments")).items():
            pictures[name] = next(filter(None, (self.cleaner.picture(_text(data)) for data in _dict(forms).values())), "")
        return [self.cleaner.markdown(source, pictures)]

    @staticmethod
    def is_hidden(metadata, source, outputs):
        jupyter = _dict(metadata.get("jupyter"))
        return bool(source.strip() and (jupyter.get("source_hidden") is True or metadata.get("hide_input") is True
                                        or metadata.get("cellView") == "form")
                    or outputs and (jupyter.get("outputs_hidden") is True or metadata.get("collapsed") is True)
                    or source.strip() and any(isinstance(tag, str) and _HIDING_TAGS.match(tag) for tag in _list(metadata.get("tags"))))

    @staticmethod
    def code(source, language):
        source = _CONTROL.sub("", re.sub(r"\r\n?", "\n", source)).strip("\n")
        if not source.strip():
            return ""
        magic = re.match(r"\s*%%(?:script\s+)?(\w+)", source)
        if magic and magic[1].lower() in _MAGICS:
            language = {"js": "javascript", "python2": "python", "python3": "python", "pypy": "python",
                        "bigquery": "sql"}.get(magic[1].lower(), magic[1].lower())
        return fenced(source, language).strip("\n")

    def outputs(self, outputs):
        blocks, stream, name = [], "", None
        for output in [*map(_dict, outputs), {}]:
            kind = output.get("output_type")
            this = output.get("name", output.get("stream", "stdout")) if kind == "stream" else None
            if stream and this != name:
                blocks.append(self.plain(stream))
                stream = ""
            name = this
            if kind == "stream":
                stream += _text(output.get("text"))
            elif kind in {"error", "pyerr"}:
                blocks.append(self.error(output))
            elif output:
                data = output.get("data") if kind in {"display_data", "execute_result"} else None
                blocks.append(self.rich(data if isinstance(data, dict) else {
                    form: output[key] for key, form in _OLD_KEYS.items() if key in output}))
        return blocks

    @staticmethod
    def plain(text):
        text = "\n".join(line.rstrip() for line in _screen(text).split("\n")).strip("\n")
        return fenced(text).strip("\n") if text.strip() else ""

    def error(self, output):
        name, value = _text(output.get("ename")), _text(output.get("evalue"))
        message = _screen(f"{name}: {value}" if value else name)
        trace = _screen("\n".join(map(_text, _list(output.get("traceback")))))
        return self.plain(trace if message.strip() in trace else f"{message}\n{trace}")

    def rich(self, data):
        """The best of the forms an output is stored in. A table or formula says more than its picture."""
        texts = {form: _text(value) for form, value in data.items()}
        if _PLACEHOLDER.fullmatch(texts.get("text/plain", "").strip()):
            texts["text/plain"] = ""
        page = self.cleaner.html(texts["text/html"]) if texts.get("text/html", "").strip() else ""
        if page and "<table" in texts["text/html"].lower():
            return page
        if texts.get("text/markdown", "").strip():
            return self.cleaner.markdown(texts["text/markdown"])
        latex = texts.get("text/latex", "").strip()
        if latex:
            return self.cleaner.markdown(latex) if latex[0] == "$" or latex[:2] in {"\\[", "\\("} else fenced(latex, "latex").strip("\n")
        for form in ("image/png", "image/jpeg", "image/svg+xml", *(form for form in data if form.startswith("image/"))):
            picture = self.cleaner.picture(texts[form]) if texts.get(form) else ""
            if picture:
                return f"![Output]({picture})"
        if page:
            return page
        for form, text in sorted(texts.items(), key=lambda item: item[0] != "text/plain"):
            if form.startswith("text/") and form != "text/html" and text.strip():
                return self.plain(text)
        if "application/json" in data:
            return fenced(_CONTROL.sub("", _text(json.dumps(data["application/json"], indent=2, ensure_ascii=False))), "json").strip("\n")
        if "application/pdf" in data:
            self.cleaner.warn("PDF output of a cell cannot be shown in Markdown and is only named.")
            return "[PDF output not included]"
        if any(value for value in data.values()):
            self.cleaner.warn("Interactive output (widgets, scripts) cannot be shown in Markdown and is only named.")
            return "[Interactive output not included]"
        return ""


def notebook_to_html(source, folder, options):
    notebook, damaged = _load(source)
    if not isinstance(notebook, dict) or not (isinstance(notebook.get("cells"), list) or isinstance(notebook.get("worksheets"), list)) \
            or damaged and not notebook["cells"]:
        raise UnsupportedSource(NOT_A_NOTEBOOK)
    reader = _Notebook(notebook, folder, options)
    markdown = reader.convert()
    if damaged:
        reader.cleaner.warn("This notebook is damaged. The cells that could still be read are included; check for missing ones.")
    token = part_token()
    path = folder / "document.html"
    path.write_text(f"<div>{token}</div>", encoding="utf-8")
    return path, reader.cleaner.warnings, {token: markdown}
