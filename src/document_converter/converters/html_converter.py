"""Semantic HTML conversion with local assets and untouched pre blocks."""
import html
from os.path import normpath
from pathlib import Path
from urllib.parse import quote, unquote, urljoin, urlparse, urlsplit
from functools import lru_cache
from itertools import groupby
import re
from collections import Counter
from contextlib import suppress
from hashlib import sha256
from unicodedata import category
from uuid import uuid4

from bs4 import BeautifulSoup, NavigableString
from bs4.element import CData, Comment, Doctype, PreformattedString, RubyParenthesisString, RubyTextString, TemplateString
from markdownify import MarkdownConverter, chomp, re_extract_newlines, re_html_heading

from . import fast_html_search  # noqa: F401 -- quicker searches for every converter that uses a soup
from ..core import progress
from ..core.encoding import XML_ENCODING_PATTERN, declared_encoding, decode_text
from ..core.models import TOO_LARGE_MESSAGE, ConversionResult, UnsupportedSource
from ..core.markdown_escaping import ENTITY_PATTERN, TAG_LIKE_PATTERN, escape_pattern, escape_inline_text, escape_text, code_fence, with_start_of_next, description_without_path
from ..embedded_media.converter import MIME_TYPES, encode_image_data_uri, clean_data_uri


META_CHARSET_PATTERN = re.compile(rb"<meta[^>]+charset\s*=\s*[\"']?\s*([A-Za-z0-9_.:-]+)", re.I)
BLOCK_STYLE = re.compile(r"display\s*:\s*(?:block|flex|grid|table|list-item)\b", re.I)
HIDDEN_STYLE_PATTERN = re.compile(r"display\s*:\s*none|visibility\s*:\s*hidden", re.I)
HEADING_TAGS = ["h1", "h2", "h3", "h4", "h5", "h6"]
BLOCK_TAGS = HEADING_TAGS + [
    "p", "div", "section", "article", "header", "footer", "main", "nav", "aside", "address", "figure", "figcaption",
    "blockquote", "ul", "ol", "li", "dl", "dt", "dd", "table", "pre", "hr", "form", "fieldset", "details", "summary",
    "center"]
# HTML lets authors omit these end tags: the new tag closes an open tag of the first
# set, unless a container of the second set was opened in between.
_ITEM, _TERM = ({"li"}, {"ul", "ol", "menu", "table"}), ({"dt", "dd"}, {"dl", "table"})
_CELL, _ROWS = ({"td", "th"}, {"table"}), ({"thead", "tbody", "tfoot"}, {"table"})
OMITTED_END = {"li": _ITEM, "dt": _TERM, "dd": _TERM, "td": _CELL, "th": _CELL, "tr": ({"tr"}, {"table"}),
               "thead": _ROWS, "tbody": _ROWS, "tfoot": _ROWS, "option": ({"option"}, {"select"}),
               **dict.fromkeys(("rb", "rt", "rp"), ({"rb", "rt", "rp"}, {"ruby"}))}

# Readers put this between the chapters, sheets or slides of a page they write: each part converts
# on its own, so a long book needs neither the time nor the memory of one giant page.
PART_SEPARATOR = f"<!--{uuid4().hex}-->"


# Pages made by an office program; newsletters have "mso-" styles too, but are ordinary pages.
OFFICE_PAGE = re.compile(r"""class=["']?(?:Mso[A-Z]|xl\d)|mso-list:|mso-element:|lst-kix|docs-internal-guid|
                         content=["']?(?:LibreOffice|OpenOffice|StarOffice|Cocoa\ HTML\ Writer|Microsoft\ (?:Word|Excel))""", re.I | re.X)

# Browsers stop at 512 levels; deeper trees make every search slow and end in a RecursionError.
MAX_DEPTH = 300


class BrowserLikeSoup(BeautifulSoup):
    """html.parser nests <li>a<li>b; end the first item as browsers do."""

    too_deep = False

    def handle_starttag(self, name, *args, **kwargs):
        if len(self.tagStack) > MAX_DEPTH:  # what is still deeper stands side by side
            self.endData()
            self.popTag()
            self.too_deep = True
        if name in BLOCK_TAGS and self.currentTag.name == "p":
            self.handle_endtag("p")
        closes, containers = OMITTED_END.get(name, ((), ()))
        for tag in reversed(self.tagStack if closes else ()):
            if tag.name in closes:
                self.handle_endtag(tag.name)
                break
            if tag.name in containers:
                break
        return super().handle_starttag(name, *args, **kwargs)

    def handle_endtag(self, name, *args):
        if name == "p" and not self.open_tag_counter.get("p"):
            self.endData()
            near = self.currentTag.contents[:-10:-1]  # not all of them: a page may consist of such tags
            before = next((node for node in near if node.name or node.strip()), None)
            if before is not None and before.name not in BLOCK_TAGS:  # an empty paragraph for browsers, which parts the text around it
                super().handle_starttag("p", None, None, {})
        super().handle_endtag(name, *args)


_ENTITIES = re.compile(r"""<!ENTITY\s+([\w.:-]{1,50})\s+(?:"((?:[^"<&%]|&\#\w{1,7};){0,200})"|'((?:[^'<&%]|&\#\w{1,7};){0,200})')\s*>""")


def replace_custom_entities(text):
    """The page with the words that its own DOCTYPE has names for: <!ENTITY firm "PT Maju">. No other kind is looked up."""
    start = text.find("<!DOCTYPE", 0, 0x4000)
    head = start >= 0 and re.match(r"""<!DOCTYPE[^\[>]*\[((?:<!--(?s:.*?)-->|[^\]"']|"[^"]*"|'[^']*')*+)\]\s*>""", text[start:start + 0x4000])
    if not head:
        return text
    words = {name: (one or other).replace('"', "&quot;").replace("'", "&#39;") for name, one, other in _ENTITIES.findall(head[1])}
    left = 0x10000  # a few letters could ask for a very long page

    def word(match):
        nonlocal left
        value = words.get(match[1])
        if value is None or len(value) > left:
            return match[0]
        left -= len(value)
        return value

    return text[:start] + "<!DOCTYPE html>" + re.sub(r"&([\w.:-]{1,50});", word, text[start + head.end():])


def normalize_obsolete_tags(text):
    """The page with tags that browsers read in a way of their own: </br> is a line break, and <xmp> shows its tags."""
    end = max((match.end() for match in re.finditer(r"</xmp\s*>", text, re.I)), default=0)
    if end:
        text = re.sub(r"<xmp\b[^<>]*>(.*?)</xmp\s*>", lambda match: f"<pre>{html.escape(match[1])}</pre>", text[:end], flags=re.I | re.S) + text[end:]
    text = re.sub(r"<(/?)listing\b", r"<\1pre", text, flags=re.I)
    return re.sub(r"(?:<br\s*/?>\s*)?</br\s*/?>", "<br>", text, flags=re.I)


def closed_markup(text):
    """The page with markup that nothing ends as text; html.parser would look for the end again at every "<"."""
    text = normalize_obsolete_tags(text)
    text = re.sub(r"<(?=!\[(?!(?:cdata|if|else|endif)(?![\w.-])))", "&lt;", text, flags=re.I)  # the parser refuses these
    text = text.replace("--!>", "-->")  # this ends a comment too
    for start, end in ((r"<(?=!--)", r"--\s*>"), (r"<(?=!\[cdata)", r"\]\s*\]\s*>"), (r"<(?=!\[)", r"\]\s*>")):
        if re.search(start, text, re.I):
            last = max((match.end() for match in re.finditer(end, text)), default=0)
            text = text[:last] + re.sub(start, "&lt;", text[last:], flags=re.I)
    if re.search("<!---?>", text):  # an empty comment for browsers, where the parser would look for its end
        text = re.sub(r"<!--(?:(-?>)|.*?--\s*>)", lambda match: "" if match[1] else match[0], text, flags=re.S)
    page, mark, rest = text.rpartition(">")
    return re.sub(r"&#(?!\d|x[0-9a-f])", "&amp;#", page + mark + rest.replace("<", "&lt;"), flags=re.I)


def plain_names(soup):
    """The names without prefix in formulas and drawings of XHTML: <m:mfrac>."""
    for root in soup.find_all(re.compile(":(?:math|svg)$")):
        prefix = root.name.partition(":")[0] + ":"
        for node in [root, *root.find_all(True)]:
            node.name = node.name.removeprefix(prefix)


def url_scheme(address):
    address = address.strip()
    if address[:2] in {"\\\\", "/\\", "\\/"}:
        return "file"  # Windows signs in to the server of such a path as soon as something opens it
    try:
        return urlsplit(address).scheme.lower()
    except ValueError:
        return "invalid"  # e.g. "http://[x"


def linked_file_name(address):
    """The name of the file on a computer that a link leads to, without its folders and server; "" for other links."""
    if url_scheme(address) != "file" and not re.match(r"\s*[A-Za-z]:[\\/]", address):
        return ""
    path = re.sub(r"(?i)^\s*file:", "", unquote(re.split("[?#]", address)[0]))
    *folders, name = re.split(r"[\\/]+", path)
    alone = path[:1] in {"\\", "/"} and not any(folders)  # the name of a server
    return " ".join(name.split()) if re.search(r"\.\w{1,5}\s*$", name) and not alone else ""


@lru_cache(maxsize=256)
def _trims(name):
    """Whether white space at the edges inside this tag means nothing."""
    return name is not None and (re_html_heading.match(name) is not None or name in {
        "p", "blockquote", "article", "div", "section", "ol", "ul", "li", "dl", "dt", "dd",
        "table", "thead", "tbody", "tfoot", "tr", "td", "th"})


def item_number(node, numbers):
    """The place of a list item among its siblings; ``numbers`` keeps the counts of each list."""
    parent = node.parent
    if id(parent) not in numbers:
        items = (child for child in parent.contents if child.name == "li")
        numbers[id(parent)] = {id(child): number for number, child in enumerate(items, 1)}
    return numbers[id(parent)][id(node)]


def item_label(node, numbers):
    """The label a list item shows: "3.", or "- c." where Markdown has no such number."""
    parent, number = node.parent, item_number(node, numbers)
    start = str(parent.get("start") or "")
    number += (int(start) if start.isdecimal() and len(start) < 10 else 1) - 1
    label = _kind_label(parent, number)
    return label if label[0].isdigit() else f"- {label}"


def _kind_label(parent, number):
    kind = str(parent.get("type") or "")
    if kind in {"a", "A", "i", "I"} and 0 < number < 4000:
        from .docx_structure import format_list_number
        return f"{format_list_number(number, ('lower' if kind.islower() else 'upper') + ('Letter' if kind in 'aA' else 'Roman'))}."
    return f"{number}."


class BaseMarkdownWriter(MarkdownConverter):
    """Link, picture and checkbox rules adapted from Microsoft MarkItDown 0.1.9 (MIT, (c) Microsoft Corporation)."""

    class Options:
        heading_style = "atx"
        keep_data_uris = False

    joins_gaps = False  # whether empty lines alone become one with those around them

    def __init__(self, **options):
        super().__init__(**options)
        self._numbers, self._tags = {}, 0

    def process_tag(self, node, parent_tags=None):
        """The rules of markdownify in one pass per tag, without its searches through parents and siblings."""
        self._tags += 1
        if self._tags % 5000 == 0:
            progress.still_working()
        name, parent_tags = node.name, parent_tags or set()
        inner = parent_tags | {name}
        if name in {"td", "th"} or re_html_heading.match(name):
            inner.add("_inline")
        if name in {"pre", "code", "kbd", "samp"}:
            inner.add("_noformat")
        trims, keep = _trims(name), "pre" in inner
        parts = [""]  # so the first look back works
        for child in node.contents:
            if isinstance(child, NavigableString):
                if isinstance(child, (Comment, Doctype)):
                    continue
                before, after = child.previous_sibling, child.next_sibling
                left = trims and not before or before is not None and (_trims(before.name) or before.name == "pre")
                right = trims and not after or after is not None and (_trims(after.name) or after.name == "pre")
                if (left or right) and not child.strip():
                    continue
                text = self.process_text(child, inner, left, right)
            else:
                text = self.process_tag(child, inner)
            if not text:
                continue
            if keep:
                parts.append(text)
                continue
            leading, content, trailing = re_extract_newlines.match(text).groups()
            if not content and self.joins_gaps:
                parts[-1] = "\n" * min(2, max(len(parts[-1]), len(leading)))
                continue
            if parts[-1] and leading:
                leading = "\n" * min(2, max(len(parts.pop()), len(leading)))
            parts += leading, content, trailing
        text = "".join(parts)
        convert = self.get_conv_fn_cached(name)
        return text if convert is None else convert(node, text, parent_tags=parent_tags)

    def process_text(self, el, parent_tags, left, right):
        text = str(el)
        if "pre" not in parent_tags:
            text = re.sub(r"[\t ]+", " ", re.sub(r"(?<![\t \r\n])[\t ]*+[\r\n][\t \r\n]*", "\n", text))
        if "_noformat" not in parent_tags:
            text = self.escape(text, parent_tags)
        if left:
            text = text.lstrip(" \t\r\n")
        return text.rstrip() if right else text

    def convert_li(self, el, text, parent_tags):
        text = (text or "").strip()
        if not text:
            return "\n"
        mark = "- "
        if el.parent is not None and el.parent.name == "ol":
            mark = item_label(el, self._numbers) + " "
        return mark + re.sub(r"\n(?=[^\n])", "\n" + " " * (2 if mark[0] == "-" else len(mark)), text) + "\n"

    def convert_tr(self, el, text, parent_tags):
        before = el.previous_sibling
        while before is not None and before.name is None:
            before = before.previous_sibling
        return super().convert_tr(el, text, parent_tags) if before is None else "|" + text + "\n"

    def convert_a(self, el, text, parent_tags):
        prefix, suffix, text = chomp(text)
        if not text or el.find_parent("pre") is not None:
            return text
        href, title = el.get("href"), el.get("title")
        if href:
            scheme = url_scheme(href)
            if scheme and scheme not in {"http", "https", "file", "mailto"}:
                return f"{prefix}{text}{suffix}"
            address = urlparse(href)
            # Escape what Markdown would trip over; existing %HH stays as it is.
            parts = re.split(r"(%[0-9A-Fa-f]{2})", address.path)
            href = address._replace(path="".join(
                part if index % 2 else quote(part, safe="/@" if scheme == "mailto" else "/") for index, part in enumerate(parts))).geturl()
        if self.options["autolinks"] and text.replace(r"\_", "_") == href and not title:
            return f"<{href}>"
        href = re.sub(ENTITY_PATTERN, "&amp;", href or "")
        title = ' "%s"' % title.replace('"', r"\"") if title else ""
        return f"{prefix}[{text}]({href}{title}){suffix}" if href else text

    def convert_img(self, el, text, parent_tags):
        source, title = el.get("src") or "", el.get("title")
        if source[:5].lower() == "data:" and not self.options["keep_data_uris"]:
            source = source.split(",")[0] + "..."
        title = ' "%s"' % title.replace('"', r"\"") if title else ""
        return "![%s](%s%s)" % ((el.get("alt") or "").replace("\n", " "), source, title)

    def convert_input(self, el, text, parent_tags):
        if el.get("type") != "checkbox":
            return ""
        return "[x] " if el.has_attr("checked") else "[ ] "

    def convert_u(self, el, text, parent_tags):
        prefix, suffix, inner = chomp(text)
        return f"{prefix}<u>{inner}</u>{suffix}" if inner else text if not text.strip() else ""

    def convert_strike(self, el, text, parent_tags):
        return self.convert_s(el, text, parent_tags)


class MarkdownWriter(BaseMarkdownWriter):
    joins_gaps = True

    def convert_a(self, el, text, parent_tags):
        # <a href="script">script</a> must not become the autolink "<script>".
        self.options["autolinks"] = url_scheme(el.get("href", "")) != ""
        return super().convert_a(el, text, parent_tags)

    def convert_li(self, el, text, parent_tags):
        """Number the items while they come; markdownify counts all items before each one again."""
        counted = el.parent.__dict__
        place = counted["items"] = counted.get("items", -1) + 1
        el.find_previous_siblings = lambda *_: range(place)
        return super().convert_li(el, text, parent_tags)

    def convert_list(self, el, text, parent_tags):
        after = el.next_sibling
        while after is not None and after.name is None and not after.strip():
            after = after.next_sibling
        # What follows a list in the same item would continue the last item of that list.
        apart = "\n\n" if "li" in parent_tags and after is not None and after.name not in {"ul", "ol"} else ""
        return super().convert_list(el, text, parent_tags) + apart

    convert_ul = convert_ol = convert_list

    def convert_p(self, el, text, parent_tags):
        return super().convert_p(el, text, parent_tags) or "\n\n"  # an empty one still parts what stands around it

    def convert_div(self, el, text, parent_tags):
        return super().convert_div(el, text, parent_tags) or "\n\n"

    def convert_br(self, el, text, parent_tags):
        return "<br>" if parent_tags & {"td", "th"} else super().convert_br(el, text, parent_tags)

    def convert_td(self, el, text, parent_tags):
        # "\<br>" is text of the page, not a line break.
        text = re.sub(r"(?<!\s)\s*(?<!\\)<br>(?:\s|<br>)*", "<br>", text.replace("\n", " ")).strip()
        text = re.sub(r"^<br>|(?<!\\)<br>$", "", text)
        # An odd number of backslashes keeps the pipe inside the cell, in code spans too.
        return " " + re.sub(r"(?<!\\)(\\*)\|", lambda match: match[1] + "\\" * (1 + len(match[1]) % 2) + "|", text) + " |"

    convert_th = convert_td


TOKEN = re.compile(r"PRESERVED(?:SCRIPT)?[0-9A-F]{32}")


def replace_with_token(node, value, preserved, inline=False):
    """Hold finished Markdown or HTML behind a token which the writer leaves alone."""
    token = "PRESERVED" + ("SCRIPT" if inline else "") + uuid4().hex.upper()
    preserved[token] = value
    if inline:
        node.replace_with(token)
    else:
        node.name = "div"  # the writer puts a <div> on its own line
        node.string = token


def restore(markdown, preserved):
    def nested(match):
        value = preserved.get(match[0])
        return match[0] if value is None else TOKEN.sub(nested, value)

    def own_line(match):
        # Each line repeats the list or quote prefix; otherwise the block would end the list.
        rest = re.sub(r"[^> ]", " ", match[1])
        lines = TOKEN.sub(nested, match[2]).rstrip("\n").split("\n")
        return match[1] + "\n".join(lines[:1] + [rest + line if line else rest.rstrip() for line in lines[1:]])

    # Only marks of lists and quotes: behind the "**" of bold text a fence would not hide the code.
    markdown = re.sub(r"^((?:[ >]|[*+-] |\d+\. )*)(PRESERVED[0-9A-F]{32}) *$", own_line, markdown, flags=re.M)
    # A block in a heading: a fence after other text on its line would not hide the code.
    markdown = re.sub(r"(?<! ) *(PRESERVED[0-9A-F]{32}) *", r"\n\n\1\n\n", markdown)
    return TOKEN.sub(nested, markdown)


def _script_html(node):
    """The text of a node, with the raised and lowered text inside it: e^x² has two levels."""
    if isinstance(node, NavigableString):
        return html.escape(node, quote=False)
    text = "".join(map(_script_html, node.contents))
    return f"<{node.name}>{text}</{node.name}>" if node.name in {"sup", "sub"} and text.strip() else text


def protect_superscripts(soup, preserved):
    """Keep superscript/subscript; the Markdown writer would flatten x² to x2."""
    for node in soup.find_all(["sup", "sub"]):
        code = node.find_parent("pre")
        if code is not None:
            if code.find_parent("table") is None and node.get_text(strip=True):  # one in a table stays HTML
                node.insert(0, "^" if node.name == "sup" else "_")  # 10⁵ must not become 105
            continue
        if node.find_parent(["sup", "sub"]) is not None or node.find(["a", "img", "br"] + BLOCK_TAGS):
            continue
        # Viewers read Markdown inside <sup>, so link, code and table characters must stay text there.
        text = re.sub(r"\](?=[(:])|[`|]", lambda match: f"&#{ord(match[0])};", _script_html(node))
        replace_with_token(node, text, preserved, inline=True)


MATH_SIGNS = {"mfrac": "/", "msup": "^", "msub": "_", "msubsup": "_^", "munder": "_", "mover": "^", "munderover": "_^"}


def _operand(text):
    return text if text.isalnum() else f"({text})"


def math_text(node):
    """MathML without TeX source as one readable line: 1/2 must not become 12."""
    if isinstance(node, NavigableString):
        return " ".join(node.split())
    if node.name == "mmultiscripts":  # the base, pairs of scripts behind it, and pairs in front of it
        items = [child for child in node.children if child.name]
        cut = next((place for place, item in enumerate(items) if item.name == "mprescripts"), len(items))
        behind, before = ("".join("_^"[place % 2] + _operand(text) for place, item in enumerate(scripts) if (text := math_text(item)))
                          for scripts in (items[1:cut], items[cut + 1:]))
        return before + "".join(map(math_text, items[:1])) + behind
    parts = [math_text(child) for child in node.children if child.name not in {"annotation", "annotation-xml"}]
    parts = [part for part in parts if part]
    signs = MATH_SIGNS.get(node.name, "")
    if signs and len(parts) == len(signs) + 1:
        if node.name == "mfrac" and re.fullmatch(r"0(?:\.0*)?[a-z]*", str(node.get("linethickness", "")).strip()):
            return f"({parts[0]} over {parts[1]})"  # n over k, no fraction
        if node.name in {"munder", "mover"} and len(parts[1]) == 1 and not parts[1].isalnum():
            return "".join(parts)  # an accent
        return "".join(sign + _operand(part) for sign, part in zip(["", *signs], parts))
    if node.name == "mroot" and len(parts) == 2:
        return f"({parts[0]})^(1/{_operand(parts[1])})"
    if node.name == "mfenced":
        signs = "".join(str(node.get("separators", ",")).split())
        inside = "".join((signs[min(place, len(signs)) - 1] if place and signs else "") + part for place, part in enumerate(parts))
        return f"{node.get('open', '(')}{inside}{node.get('close', ')')}"
    text = {"mtable": "; ", "mtr": ", ", "mlabeledtr": ", "}.get(node.name, "").join(parts)
    return f"√({text})" if node.name == "msqrt" else f" {text} " if node.name == "mtext" else text


def protect_math(soup, preserved):
    """Write each formula once, as $TeX$; pages repeat it as MathML, styled HTML or a picture."""
    def protect_tex(node, tex, display=False):
        tex = re.sub(r"^\{\\displaystyle\s(.*)\}$", r"\1", " ".join(tex.split())).strip()
        # The same formula without the characters that would open a tag, a link or a table cell.
        tex = tex.replace("](", "] (").replace(r"\|", r"\Vert ").replace("|", r"\vert ")
        tex = TAG_LIKE_PATTERN.sub(r"\\lt ", tex)
        replace_with_token(node, f"$${tex}$$" if display else f"${tex}$", preserved, inline=True)

    sources = set()
    for node in soup("math"):
        source = node.find("annotation", encoding="application/x-tex")
        if source is None or not source.get_text().strip():
            node.replace_with(math_text(node) or str(node.get("alttext", "")))
            continue
        sources.add(" ".join(source.get_text().split()))
        protect_tex(node, source.get_text(), node.get("display") == "block")
    for node in soup("script", type=re.compile("^math/tex")):
        protect_tex(node, node.get_text(), "display" in node["type"])
    for node in soup("img", alt=True) if sources else ():
        if " ".join(node["alt"].split()) in sources:
            protect_tex(node, node["alt"])
    for node in soup.select(".katex-mathml + .katex-html"):
        node.decompose()


ACTIVE_TAGS = ["script", "style", "iframe", "object", "embed", "frame", "frameset",
               "base", "meta", "link", "template"]
INERT_WRAPPERS = ["svg", "math", "button", "select", "option", "textarea"]
URL_ATTRIBUTES = {"href", "src", "xlink:href", "poster", "background", "cite"}
SAFE_SCHEMES = {"http", "https", "mailto"}
# No links in Markdown, but a reader needs the address.
TOLD_SCHEMES = {"ftp", "ftps", "sftp", "gopher", "telnet", "news", "nntp", "irc", "ircs", "sms", "sip", "callto", "skype", "geo", "webcal", "magnet"}
CONTROL = re.compile(r"[\x00-\x1f\x7f]")


def open_frames(soup):
    """Pages that stand whole in an attribute of their frame, and the contents of web components, as parts of the page."""
    for node in soup("iframe"):
        if node.get("srcdoc"):
            inner = BrowserLikeSoup(closed_markup(str(node.attrs.pop("srcdoc"))), "html.parser")
            for title in inner("title"):
                title.decompose()
            node.name = "div"
            node.clear()
            node.extend(list(inner.contents))
    for node in soup("template"):
        if node.get("shadowrootmode") or node.get("shadowmode"):  # the second in web archives of Chrome
            node.name = "div"
            for text in node.find_all(string=lambda text: type(text) is TemplateString):
                text.replace_with(NavigableString(text))


_STYLE_TEXT = re.compile(r"""(?:^|;)\s*content\s*:\s*(?:"([^"\\]{1,200})"|'([^'\\]{1,200})')\s*(?:!\s*important\s*)?(?:;|$)""", re.I)


def write_style_texts(soup):
    """Words that the style sheet in the page puts before or behind its elements: .note::before {content: "Note:"}."""
    found = []
    for style in soup("style"):
        css, depth, start, name = re.sub(r"/\*(?:.*?\*/|.*)", "", style.string or "", flags=re.S), 0, 0, ""
        for brace in re.finditer("[{}]", css) if re.search(r":(?:before|after)\b", css) else ():
            piece, start = css[start:brace.start()], brace.end()
            depth = depth + 1 if brace[0] == "{" else max(depth - 1, 0)
            if brace[0] == "{":
                name = piece if depth == 1 else ""  # rules inside @media are for other screens or paper
            elif depth == 0 and (text := _STYLE_TEXT.search(piece)) and re.search(r"[^\W\d_]{2}", text[1] or text[2]):
                # shortcut: selectors with parents or states are not followed; add them when a real page needs it.
                found += [(match[1], match[2].lower(), text[1] or text[2]) for selector in name.split(",")
                          if (match := re.fullmatch(r"\s*([\w.#-]+)::?(before|after)\s*", selector, re.I))]
    for selector, place, text in found[:50]:
        with suppress(Exception):  # no selector after all
            for node in soup.select(selector, limit=1000):
                node.insert(0 if place == "before" else len(node.contents), text)


def convert_object_pictures(soup):
    """Pictures shown by <object>, <embed> and the <image> of a drawing as <img>."""
    for node in soup(["object", "embed", "image"]):
        address = str(node.get("data") or node.get("src") or node.get("href") or node.get("xlink:href") or "")
        if node.name != "image" and Path(address.partition("?")[0]).suffix.lower() not in MIME_TYPES:
            continue
        if node.name == "object" and node.find("img") is not None:  # the same picture for older browsers
            node.unwrap()
            continue
        if node.name == "object":  # its text stands in for the picture
            node["alt"] = " ".join(node.get_text().split()) or node.get("title", "")
            node.clear()
        for child in reversed(list(node.contents)):  # nothing ended the tag
            node.insert_after(child.extract())
        node.name, node["src"] = "img", address


def _empty(node):
    return not any(text.strip() for text in node.strings) and node.find(["img", "input"]) is None


def write_labels(soup):
    """What browsers show without a text in the page: hints in empty fields, names of groups and icons, areas of a picture."""
    areas = set()
    for node in soup("area"):
        address = str(node.get("href") or "")
        label = " ".join(description_without_path(str(node.get("alt") or node.get("title") or "")).split())
        if not label:
            web = url_scheme(address) in {"", "http", "https"} and not re.search("[?#]", address)
            label = address if web else linked_file_name(address)
        if address and label and (address, label) not in areas:
            areas.add((address, label))
            node.name, node.attrs, node.string = "a", {"href": address}, label
            node.insert_after(" ")
    for node in soup(["option", "optgroup"]):
        label = str(node.get("label") or "").strip()
        if node.name == "optgroup":
            node.insert(0, f"{label}: " if label else "")
        elif _empty(node) and (label or node.find_parent("datalist") is not None):
            node.string = label or str(node.get("value") or "")
    for node in soup("textarea"):
        if _empty(node):
            node.string = f"[{node['placeholder']}]" if node.get("placeholder") else ""
        for text in node.find_all(string=re.compile("\n")):
            lines = text.strip("\r\n").split("\n")
            text.replace_with(*[part for line in lines for part in (soup.new_tag("br"), line)][1:])
    for node in soup(["progress", "meter"]):
        if _empty(node) and node.get("value"):
            node.string = str(node["value"]) + (f"/{node['max']}" if node.get("max") else "")
    drawings = soup(["text", "tspan", "title", "desc", "metadata"]) if soup.find("svg") is not None else ()
    for node in drawings:
        if node.name == "metadata":
            node.decompose()
        elif node.find_parent("svg") is not None and (node.name != "tspan" or {"x", "y", "dy"} & node.attrs.keys()):
            node.insert_before(" ")  # each has a place of its own in the drawing
            node.insert_after(" ")
    beside = {}
    for node in soup(["svg", "button", "a", "span", "i", "div"]):
        if node.name == "a" and str(node.get("href", "")).startswith("#"):
            continue  # an icon that only marks the place of a heading
        # A link with neither text nor icon shows nothing, whatever its title says.
        icon = node.name == "a" and node.get("title") and (node.get("class") or node.find(True) is not None)
        label = str(node.get("aria-label") or icon and node["title"] or "").strip()
        if node.name == "a" and not node.get("href") and node.get("xlink:href"):
            node["href"] = node["xlink:href"]
        if label and (node.name != "div" or node.get("role") == "img") and node.get("role") != "doc-pagebreak" and _empty(node):
            owner = node.find_parent(["a", "button"])
            if owner is not None and label.lower() in beside.setdefault(id(owner), owner.get_text().lower()):
                continue  # the words stand beside the icon
            node.append(label)
            if label == str(node.get("title", "")).strip():
                del node["title"]
    told, page = set(), None
    for node in soup(["abbr", "acronym"]):
        meaning = " ".join(str(node.get("title") or "").split())
        if meaning and meaning.lower() not in told and not re.match(r"\d{4}-\d\d", meaning):  # old pages keep the time of a post there
            told.add(meaning.lower())
            page = soup.get_text().lower() if page is None else page
            if len(told) > 500 or meaning.lower() not in page:
                node.insert_after(f" ({meaning})")


def sanitize_html(soup):
    """Drop markup that would run script when preserved HTML reaches a Markdown viewer."""
    base = soup.find("base", href=True)
    if base is not None and url_scheme(base["href"]) in {"http", "https"}:
        for node in soup.find_all("a", href=re.compile(r"^(?!#|\s*[A-Za-z][A-Za-z0-9+.-]*:)")):
            with suppress(ValueError):
                node["href"] = urljoin(base["href"], node["href"])
    left_out = any(len(node(["path", "rect", "circle", "line", "polyline", "polygon"])) > 3 and node.find("text") for node in soup("svg"))
    for node in soup(["iframe", "object", "embed"]):  # what stands in for it, and where it is
        address = str(node.get("src") or node.get("data") or "")
        left_out = left_out or bool(address or node.get("srcdoc"))
        if url_scheme(address) in {"http", "https"}:
            link = soup.new_tag("a", href=address)
            link.string = str(node.get("title") or address)
            node.insert_before(link, " ")
        if node.name == "object":
            node.name = "div"
    for node in soup(ACTIVE_TAGS):
        node.decompose()
    for node in soup(["menu", "dir"]):
        node.name = "ul"
    for node in soup("form"):
        node.name = "div"
    for node in soup("input"):
        kind = str(node.get("type", "text")).lower()
        value = str(node.get("value", "")).strip()
        hint = str(node.get("placeholder", "")).strip()
        if kind == "image":
            value = str(node.get("alt", "")).strip() or value
        if kind in {"checkbox", "radio"}:
            node.replace_with(" ☑ " if node.has_attr("checked") else " ☐ ")
        elif not value and hint and kind != "hidden":
            node.replace_with(f" [{hint}] ")
        elif value and kind not in {"hidden", "password"}:  # never copy secrets out of a form
            node.replace_with(f" {value} ")
        else:
            node.decompose()
    for node in soup("option", selected=True):
        if node.get_text(strip=True):  # alone, the mark would stand before the next choice
            node.insert(0, "☑ ")
    for node in soup(INERT_WRAPPERS):
        node.insert_after(" ")  # form controls render as separate boxes, not glued text
        node.unwrap()
    for node in soup.find_all(True):
        for name in list(node.attrs):
            value = str(node.attrs[name]).strip()
            if name == "style" and node.name in {"span", "label", "a", "b", "strong"} and BLOCK_STYLE.search(value):
                node.insert_before(" ")  # it has a line of its own
                node.insert_after(" ")
            if name == "href" and value.lower().startswith("tel:") and (
                    number := re.sub(r"\D", "", value)) not in re.sub(r"\D", "", node.get_text()):
                node.append(f" ({'+' if '+' in value else ''}{number})")
            scheme = ""
            if name.lower() in URL_ATTRIBUTES:
                value = node.attrs[name] = CONTROL.sub("", value)  # "java\x01script:" would become a scheme later
                scheme = url_scheme(value)
                if name == "href" and scheme in TOLD_SCHEMES and value.partition(":")[2].strip("/").lower() not in node.get_text().lower():
                    node.append(f" ({value})")
                elif name == "href" and "#_" not in value and (file := linked_file_name(value)) and file.lower() not in node.get_text().lower():
                    node.append(f" ({file})")
            if (name.lower().startswith("on") or name.lower() in {"action", "formaction", "srcdoc"}
                    or (scheme and scheme not in SAFE_SCHEMES
                        and not (scheme == "data" and value.lower().startswith("data:image/")))):
                del node.attrs[name]
            elif name in {"start", "colspan", "rowspan"} and not re.fullmatch("-?[0-9]{1,9}" if name == "start" else "[0-9]{1,9}", value):
                del node.attrs[name]  # "\u00b2" is a digit for Python, but not a number
            elif name in {"href", "src"} and value.startswith("//"):
                node.attrs[name] = "https:" + value  # "//host/a.png" means nothing outside a web page
    return left_out


# Paragraph text that Markdown would read as a heading, quote or rule.
LINE_START = re.compile(r"^(\s*)(#{1,6}(?=\s|$)|>|(?:=+|-+)(?=\s*$))")


def escape_line_starts(soup):
    for text in soup.find_all(string=LINE_START):
        before = text.previous_sibling
        if text.parent.name in {"p", "li", "div", "blockquote"} and (before is None or before.name == "br") \
                and text.find_parent("table") is None:
            text.replace_with(LINE_START.sub(r"\1\\\2", text))


def escape_markdown_syntax(soup):
    """Keep text such as "[x](javascript:...)", "<img onerror=...>", "&lt;" or a lone backtick literal."""
    special = re.compile(r"\][(:]|[`\\&]|~~|" + TAG_LIKE_PATTERN.pattern)
    for text, after in with_start_of_next(soup.find_all(string=True)):
        if special.search(text + after) and not isinstance(text, PreformattedString) \
                and text.find_parent(["pre", "code", "kbd", "samp"]) is None:
            text.replace_with(escape_text(text, after))


def escape_targets(soup):
    """Keep link and picture addresses, titles and descriptions on one line and in their place."""
    for node in soup.find_all(["a", "img"]):
        for name in {"href", "src"} & node.attrs.keys():
            address = re.sub(r"[\s<>\\`]", lambda match: quote(match[0]), node[name].strip())
            if not re.fullmatch(r"[^()]*(?:\([^()]*\)[^()]*)*", address):
                address = address.replace("(", "%28").replace(")", "%29")
            node[name] = address
        if node.get("title"):
            node["title"] = escape_inline_text(node["title"])
        if node.name == "img":
            node["alt"] = escape_inline_text(node.get("alt", ""))
            # An address with "![x](https:...)" in it would load that picture in simple viewers.
            node["src"] = re.sub(ENTITY_PATTERN, "&amp;", node.get("src", "")).replace("[", "%5B").replace("]", "%5D")
        elif not re.fullmatch(r"(?:[^\[\]!]|!(?!\[)|\[[^\[\]]*\])*", node.get_text()):
            # "[" and "![" of the text would pair with the end of the link.
            for text in node.find_all(string=re.compile(r"[\[\]]")):
                if text.find_parent(["code", "kbd", "samp"]) is None:
                    text.replace_with(escape_pattern(r"[\[\]]", text))


def tidy_text(soup):
    """Collapse source line breaks to spaces, as browsers do.

    The writer drops other whitespace at the edge of <b> or <a>, which glues words,
    and a wrapped source line starting with "1." or "#" would become a list or heading.
    """
    for text in soup.find_all(string=re.compile(r"[\t\n\f\r\xa0]|  ")):
        if text.find_parent("pre") is not None:
            continue
        tidy = re.sub(r"^[ \xa0]+|(?<![ \xa0])[ \xa0]+$", " ", re.sub(r"[ \t\n\f\r]+", " ", text))
        text.replace_with(tidy.lstrip(" ") if getattr(text.previous_sibling, "name", None) == "br" else tidy)
    for node in soup(["a", "b", "strong", "i", "em", "u", "s", "del", "code"]):
        # any() stops at the first word; nested tags would collect the same long text again and again.
        if not any(text.strip() for text in node.strings) and node.get_text() and node.find("img") is None:
            node.unwrap()  # the writer drops emphasis around a lone space, space included
    for names in (("b", "strong"), ("i", "em")):
        for node in soup(names):
            if node.parent is None:
                continue
            while getattr(node.next_sibling, "name", None) in names:  # **Na****ma** would show its stars
                other = node.next_sibling.extract()
                node.extend(list(other.contents))
            for place, put in ((-1, node.insert_after), (0, node.insert_before)):  # the writer drops a line break at the edge
                while len(node.contents) > 1 and (not node.contents[place] or node.contents[place].name == "br"
                                                  or node.contents[place].name == "p" and _empty(node.contents[place])):
                    put(node.contents[place].extract())
            _free_marks(node)
    bracketed = {id(node.parent) for node in soup("rp")}
    for node in soup("rt"):
        if id(node.parent) not in bracketed:  # browsers put the reading above the word
            node.insert(0, "(")
            node.append(")")


def _edge(node, place):
    """The text at the edge of a tag; None where a picture, a line break or a block stands there."""
    while node is not None and not isinstance(node, NavigableString):
        inside = [] if node.name in BLOCK_TAGS else reversed(node.contents) if place else node.contents
        node = next((child for child in inside if child.name in {"br", "img", *BLOCK_TAGS} or any(getattr(child, "strings", [child]))), None)
    return node


def _signs(text):
    """How many signs a text starts with, before its first word. Accents and vowel signs belong to their letter."""
    count = next((place for place, char in enumerate(text) if category(char)[0] not in "PS"), 0)
    return 0 if text[count:count + 1].isspace() else count


def _free_marks(node):
    """Move signs at the edge of bold text outside when a letter follows: "**Name:**Ann" is no bold text in Markdown."""
    if node.find_parent(["pre", "code"]) is not None:
        return
    after, before = node.next_sibling, node.previous_sibling
    if type(after) is NavigableString and after[:1].isalnum() and (text := _edge(node, -1)) and (count := _signs(text[::-1])):
        node.insert_after(NavigableString(text[-count:]))
        text.replace_with(text[:-count])
    if type(before) is NavigableString and before[-1:].isalnum() and (text := _edge(node, 0)) and (count := _signs(text)):
        node.insert_before(NavigableString(text[:count]))
        text.replace_with(text[count:])


def move_title_to_alt_text(node):
    """With a title behind its address a picture can be neither written once nor saved as a file."""
    if node.get("title"):
        node["alt"] = " - ".join(dict.fromkeys(filter(None, (node.get("alt"), description_without_path(node.attrs.pop("title"))))))


LIST_STYLE = re.compile(r"list-style(?:-type)?\s*:[^;]*\b(lower|upper)-(alpha|latin|roman)\b", re.I)


def number_lists(soup):
    """Lists that count down or jump keep the numbers of the page as text; Markdown would count them anew."""
    for parent in soup("ol"):
        items = parent.find_all("li", recursive=False)
        down = parent.has_attr("reversed")
        style = LIST_STYLE.search(f"{items[0].get('style')};{parent.get('style')}") if items else None
        if style:
            kind = "i" if style[2].lower() == "roman" else "a"
            parent["type"] = kind.upper() if style[1].lower() == "upper" else kind
        start = str(parent.get("start") or "")
        if not items or not down and start[:1] != "-" and not any(item.has_attr("value") for item in items):
            continue
        number, numbers = int(start) if re.fullmatch("-?[0-9]{1,9}", start) else len(items) if down else 1, []
        for item in items:
            value = str(item.get("value", ""))
            number = int(value) if re.fullmatch("-?[0-9]{1,9}", value) else number
            numbers.append(number)
            number += -1 if down else 1
        if numbers == list(range(numbers[0], numbers[0] + len(items))) and numbers[0] >= 0:
            parent["start"] = str(numbers[0])
            continue
        for item, number in zip(items, numbers):
            parent["start"] = str(number)
            item.insert(0, f"{_kind_label(parent, number)} ")
        parent.name = "ul"


def tidy_lists(soup):
    """Repair lists nested directly in lists, and write definition lists as bold terms with bullets."""
    number_lists(soup)
    for node in soup.select("ul > ul, ul > ol, ol > ul, ol > ol"):
        item = node.find_previous_sibling("li")
        if item is None:
            node.wrap(soup.new_tag("li"))
        else:
            item.append(node.extract())
    for node in soup(["ul", "ol"]):  # text between the items would join the item after it
        for inline, group in groupby(list(node.children), key=lambda child: child.name not in BLOCK_TAGS and (
                child.name is None or child.find(BLOCK_TAGS) is None)):
            group = list(group)
            if inline and any(child.strip() if child.name is None else child.get_text(strip=True) or child.find("img") for child in group):
                stray = soup.new_tag("div")
                group[0].insert_before(stray)
                stray.extend(group)
    for node in soup("dt"):
        node.name = "p"
        if node.get_text(strip=True) and node.find(BLOCK_TAGS + ["b", "strong"]) is None:
            strong = soup.new_tag("strong")
            strong.extend(list(node.contents))
            node.append(strong)
    made = set()
    for node in soup("dd"):
        node.name = "li"
        before = node.previous_sibling
        while isinstance(before, NavigableString) and not before.strip():
            before = before.previous_sibling
        if id(before) in made:
            before.append(node.extract())
        else:
            made.add(id(node.wrap(soup.new_tag("ul"))))
    for node in soup("dl"):
        node.name = "div"


def tidy_links(soup):
    """A Markdown link cannot hold headings or paragraphs: move it onto the heading or flatten it."""
    for link in soup("a", href=True):
        if link.find(BLOCK_TAGS) is None:
            continue
        holder = next((node for node in link(HEADING_TAGS) if node.get_text(strip=True)), None)
        if holder is None and link.find(["ul", "ol", "table", "pre", "blockquote"]) is None:
            for node in link(BLOCK_TAGS):
                node.insert_before(" ")
                node.insert_after(" ")
                node.unwrap()
            continue
        inner = soup.new_tag("a", href=link["href"])
        if holder is not None:
            inner.extend(list(holder.contents))
            holder.append(inner)
        else:
            text = next((text for text in link.find_all(string=True) if text.strip()), None)
            if text is not None and text.find_parent("pre") is None:
                text.wrap(inner)
        link.unwrap()


REMOTE_PICTURE_WARNING = "Pictures and media on the web were not loaded; their addresses are links."


def remote_picture_link(alt, address):
    """HTML for a picture that is not in the document: its address on the web, never a path on somebody's computer."""
    alt = " ".join(description_without_path(alt or "").split())
    if url_scheme(address) not in {"http", "https"}:
        return html.escape(f"[Picture not included: {alt or 'no description'}]")
    return f'<a href="{html.escape(address.strip())}">{html.escape(f"Picture: {alt}" if alt else "Picture")}</a>'


def name_remote_media(soup):
    """Write pictures and media on the web as links: a viewer would load a picture by itself, which tells its server
    that, when and where the document is read."""
    found = False
    for node in soup(["video", "audio"]):
        source = node if node.get("src") else node.find("source", src=True) or node
        link = soup.new_tag("a", href=source.get("src", ""))
        name = description_without_path(str(node.get("title") or node.get("aria-label") or "")).strip()
        link.string = f"{node.name.title()}: {name}" if name else node.name.title()
        node.insert_after(" ", link)
        node.unwrap()
        found = True
    for node in soup("img"):
        address = str(node.get("src", ""))
        if url_scheme(address) not in {"http", "https"}:
            continue
        found = True
        if {str(node.get(side, "")).strip() for side in ("width", "height")} <= {"0", "1"}:
            node.decompose()  # invisible: it only counts readers
            continue
        move_title_to_alt_text(node)
        alt = " ".join(node.get("alt", "").split())
        link = soup.new_tag("a", href=address)
        link.string = f"Picture: {alt}" if alt else "Picture"
        outer = node.find_parent("a", href=True)
        if outer is None:
            node.replace_with(link)
        else:  # a link cannot stand in a link
            if not outer.get_text(strip=True):
                node.insert_before(alt or "Picture")
            link.string = "Picture"
            outer.insert_after(" (", link, ")")
            node.decompose()
    return found


CODE_LANGUAGE = re.compile(r"^(?:language|lang|highlight-source|highlight|brush:?)[-: ]?([a-z][a-z0-9+#]*)$", re.I)


def code_language(node):
    """The language named by a highlighter's class on the block, its <code> or its wrappers."""
    for tag in [node, *node.find_all("code", limit=1), *list(node.parents)[:2]]:
        names = tag.get("class") or []
        for name in [*names, *map("".join, zip(names, names[1:])), "lang-" + str(tag.get("data-lang", ""))]:
            match = CODE_LANGUAGE.match(name)
            if match and match[1].lower() not in {"default", "none", "text", "plaintext", "source"}:
                return match[1].lower()
    return ""


def join_code(soup):
    """Code right behind code would share its backticks, and the tags it shows would become live HTML."""
    code = ["code", "kbd", "samp"]
    if len(soup(code)) < 2:
        return
    marked = {"a", "b", "strong", "i", "em", "u", "s", "del", "strike", "sub", "sup", "td", "th", *BLOCK_TAGS}

    def marks(node):
        return [id(parent) for parent in node.parents if parent.name in marked and (parent.name != "a" or parent.get("href"))]

    before = None  # the text just passed
    for node in list(soup.descendants):
        if isinstance(node, NavigableString):
            before = node if node else before
        elif node.name in {"br", "img", "input"}:
            before = None
        elif node.name in code and before is not None and node.find_parent(code) is None:
            other = before.find_parent(code)
            if other is not None and marks(other) == marks(node):
                other.extend(list(node.contents))
                node.extract()


def protect_code(soup, preserved):
    """Hold code as it is, with its links and pictures behind it; whether pictures were left out."""
    left_out, listed = False, set()
    for node in soup(["code", "kbd", "samp"]):
        if node.find_parent("pre") is not None:
            continue
        if (node.name == "code" and node.find(["br"] + BLOCK_TAGS) or node.find("pre")) and node.find_parent(HEADING_TAGS + ["a", "table"]) is None:
            node.name = "pre"  # several lines of code; an inline code span would break
            continue
        for block in node(["br", "caption", "tr", "td", "th"] + BLOCK_TAGS):
            block.insert_after(" ")
            block.unwrap()
        for text in node.find_all(string=re.compile(r"[^\S ]|  ")):  # a line that starts with "# " would end the code
            text.replace_with(re.sub(r"\s+", " ", text))
    # A <pre> in a table stays in its protected HTML; one in another <pre> is part of its text.
    for node in [node for node in soup("pre") if node.find_parent(["table", "pre"]) is None]:
        for line in node("br"):
            line.replace_with("\n")
        for cell in node(["td", "th"]):
            cell.insert_after("\t")
        for block in node(BLOCK_TAGS + ["tr"]):
            if not block.get_text().endswith("\n"):
                block.append("\n")
        text = node.get_text()
        links = {}
        for link in node("a"):  # code cannot hold them
            address = str(link.get("href", ""))
            if url_scheme(address) in SAFE_SCHEMES and address not in listed and address.partition(":")[2].strip("/") not in text:
                links.setdefault(address, " ".join(link.get_text().split()) or address)
        if links:
            listed.update(links)
            shown = soup.new_tag("ul")
            for address, label in links.items():
                link = soup.new_tag("a", href=address)
                link.string = label
                shown.append(soup.new_tag("li"))
                shown.contents[-1].append(link)
            node.insert_after(shown)
        pictures = node("img")
        named = [picture for picture in pictures if picture.get("alt") or picture.get("title")]
        if len({picture.get("src") for picture in pictures}) < len(pictures):  # the icons of a list of files
            left_out, pictures = True, []
        elif len(pictures) > len(named) + 3:  # rulers and bars between the letters
            left_out, pictures = True, named
        for picture in reversed(pictures):
            node.insert_after(picture.extract())
        # HTML ignores a line break directly after <pre>.
        replace_with_token(node, code_fence(re.sub(r"^\r?\n", "", text), code_language(node)), preserved)
    return left_out


def cell_spans(cell):
    return any(str(cell.get(name, "")).strip().isdigit() and int(cell[name]) > 1 for name in ("colspan", "rowspan"))


def unwrap_layout_tables(soup):
    """Old pages and e-mails place text with tables; keep that text in order without the grid."""
    layouts = set()
    for table in soup("table"):
        outer = table.find_parent("table")
        if outer is not None:
            continue  # part of a data table
        own = [node for node in table.find_all(True) if node.find_parent("table") is table]
        cells = [node for node in own if node.name in {"td", "th"}]
        rows = [node for node in own if node.name == "tr"]
        data = table.get("role") == "table" or any(node.name in {"th", "caption", "thead"} for node in own)
        nested = any(id(parent) in layouts for parent in table.parents)
        plain = not any(map(cell_spans, cells))
        if not (str(table.get("role", "")).lower() in {"presentation", "none"} or not data and (
                table.find("table") is not None or plain and len(cells) == 1 or nested and (len(rows) == 1 or not plain)
                or plain and cells and all(cell.find("pre") for cell in cells))):
            continue
        layouts.add(id(table))
        for node in own:
            if node.name in {"td", "th"}:
                if not node.get_text(strip=True) and node.find("img") is None:
                    node.clear()
                node.name = "div" if node.find(BLOCK_TAGS) else "span"
                node.insert_after(" ")
            elif node.name in {"tr", "thead", "tbody", "tfoot", "caption", "colgroup"}:
                node.name = "div"
        table.name = "div"
    return bool(layouts)


def tidy_table(soup, table):
    """Shape a table without merged cells for the writer: one header row, equal rows, one line per cell."""
    head = {id(row) for group in table("thead") for row in group("tr")}
    for node in table("tfoot"):
        table.append(node.extract())
    for node in table(["thead", "tbody", "tfoot", "colgroup", "col"]):
        node.unwrap()
    for cell in table(["td", "th"]):
        if cell.parent.name != "tr":
            cell.wrap(soup.new_tag("tr"))
    for row in table("tr"):
        if row.find(["td", "th"]) is None:
            row.unwrap()
    rows, numbers = table("tr"), {}
    for node in reversed(list(table.children)):
        if node.name is None and not node.strip():
            node.extract()  # the line breaks between rows; from the end, or each one would move all that follow
    for node in list(table.children):
        if node.name != "tr":  # caption and stray text
            if node.name == "caption":
                node.name = "p"
            table.insert_before(node.extract())
    width = max((len(row(["td", "th"])) for row in rows), default=0)
    for row in rows:
        progress.still_working()
        cells = row(["td", "th"])
        if row is rows[0] and id(row) in head:
            for cell in cells:
                cell.name = "th"
        for _ in range(width - len(cells)):
            row.append(soup.new_tag(cells[-1].name))
        for node in [node for cell in cells for node in cell(BLOCK_TAGS)]:
            if node.name == "li":
                node.insert(0, item_label(node, numbers).removeprefix("- ") + " " if node.parent.name == "ol" else "- ")
            node.insert_before(soup.new_tag("br"))
            node.insert_after(soup.new_tag("br"))
        for node in row(BLOCK_TAGS):
            node.unwrap()


def with_pictures(markdown, mark, addresses, most):
    """Put the data of the pictures in: ``addresses`` has it by ``mark`` and digest. One that stands in several places is written once, at the end."""
    first, *parts = markdown.split(mark)
    output, size, names = [first], len(markdown), {}
    uses = Counter(part[:64] for before, part in zip([first, *parts], parts) if before.endswith("](") and part[64:65] == ")")
    taken = markdown.upper() if "HYBRID-MEDIA-" in markdown.upper() else ""  # by the text of the page; viewers ignore case and spaces
    for part in parts:
        digest, rest = part[:64], part[64:]
        again = digest in names
        if uses[digest] > 1 and output[-1].endswith("](") and rest[:1] == ")":
            if not again:
                names[digest] = "hybrid-media-" + digest
                while names[digest].upper() in taken:
                    names[digest] += "-image"
            output[-1] = output[-1][:-1]
            output += "[", names[digest], "]", rest[1:]
        else:
            again = False
            output += addresses[mark + digest], rest
        size += 0 if again else len(addresses[mark + digest])
        if size > most:
            raise UnsupportedSource(TOO_LARGE_MESSAGE)
    return "\n\n".join(["".join(output), *(f"[{name}]: {addresses[mark + digest]}" for digest, name in names.items())])


class HtmlConverter:
    def __init__(self, options):
        self.options = options

    def convert(self, source: Path):
        data = source.read_bytes()
        text, decode_warning = decode_text(data, self.options.encoding, declared_encoding(data, META_CHARSET_PATTERN) or declared_encoding(data, XML_ENCODING_PATTERN))
        warnings, sections, self._media, title, heading = [decode_warning] if decode_warning else [], [], 0, "", None
        self._pictures, self._mark = {}, "HYBRIDPICTURE" + uuid4().hex  # a page must not know the name of its picture
        parts = replace_custom_entities(text).split(PART_SEPARATOR)
        del data, text
        for number, part in enumerate(parts):
            parts[number] = ""  # the memory of a long book
            with progress.inside_embedded_file():
                office = OFFICE_PAGE.search(part) is not None
                soup = BrowserLikeSoup(closed_markup(part), "html.parser")
                if soup.too_deep:
                    warnings.append("The page nests too deeply; its innermost parts were written side by side.")
                if ":math" in part or ":svg" in part:
                    plain_names(soup)
                name = next((node for node in soup("title") if node.find_parent("svg") is None), None) if number == 0 else None
                if name is not None:
                    title = " ".join(name.get_text().split())
                    name.decompose()  # outside <head> the writer would print it as body text
                markdown, first = self._part(soup, source, warnings, office)
            heading = first if heading is None else heading
            if markdown:
                sections.append(markdown)
            if len(parts) > 1:  # the reader that wrote the parts counted them once already
                progress.report(len(parts) + number + 1, 2 * len(parts))
        if title and (not heading or heading not in title):
            sections.insert(0, f"# {escape_inline_text(title)}")
        markdown = with_pictures("\n\n".join(sections), self._mark, dict(self._pictures.values()), self.options.max_output_bytes)
        return ConversionResult(source, source.suffix[1:], markdown, tuple(dict.fromkeys(warnings)))

    def _part(self, soup, source, warnings, office):
        """The Markdown of a page, or of one part of it, and its first <h1> (None without one)."""
        preserved = {}
        open_frames(soup)
        special = (PreformattedString, RubyTextString, RubyParenthesisString)
        around = {}
        for text in soup.find_all(string=lambda text: isinstance(text, special)):
            # Comments and Word's "<![if ...]>" are not text; get_text() would skip the other kinds.
            if isinstance(text, PreformattedString) and not isinstance(text, CData):
                around[id(text.parent)] = text.parent
                text.extract()
            else:
                text.replace_with(NavigableString(text))
        for node in around.values():  # one text again: the writer trims what stands beside a second one
            for plain, texts in groupby(list(node.contents), key=lambda child: type(child) is NavigableString):
                texts = list(texts)
                if plain and len(texts) > 1:
                    texts[0].replace_with("".join(texts))
                    for text in texts[1:]:
                        text.extract()
        if office:
            from .office_html_cleanup import tidy_office_page
            warnings += tidy_office_page(soup, preserved, self.options)
        write_style_texts(soup)
        convert_object_pictures(soup)
        write_labels(soup)
        for node in soup.find_all("img"):
            if node.get("alt"):
                node["alt"] = description_without_path(node["alt"])
            # Taken out of the tag: the writer would use a data-src that sanitize_html never checked.
            lazy = [node.attrs.pop(name, "") for name in ("data-src", "data-lazy-src", "data-original")]
            lazy = next(filter(None, lazy), "") or not node.get("src") and str(node.get("srcset") or "").strip().split(" ")[0]
            if lazy and str(node.get("src", "data:")).startswith("data:"):
                node["src"] = lazy  # src only holds a placeholder until script loads the picture
        protect_math(soup, preserved)
        if soup("frameset"):
            warnings.append("This page shows other pages in frames, and they are not part of this file. "
                            "Convert those pages, or save it again as a web archive in one file (.mht).")
        if sanitize_html(soup):
            warnings.append("Embedded content of this page (frames, drawings, plug-ins) was left out. Compare with the original page.")
        if not self.options.include_hidden:
            hidden = [node for node in soup.find_all(True)
                      if node.has_attr("hidden") or HIDDEN_STYLE_PATTERN.search(str(node.get("style", "")))]
            for node in hidden:
                if not node.decomposed:
                    node.decompose()
            if hidden:
                warnings.append("Hidden parts of the page were left out.")
        heading = next((" ".join(TOKEN.sub("", node.get_text()).split()) for node in soup("h1") if node.find_parent("pre") is None), None)
        progress.still_working()
        tidy_text(soup)
        progress.still_working()
        marks = [node for node in soup.find_all("a", href=re.compile("^#"))
                 if node.get_text(strip=True) in {"¶", "#", "§", "\u200b"} and node.find_parent(HEADING_TAGS + ["dt", "caption", "figcaption"])]
        for node in marks:
            node.decompose()
        if marks:
            warnings.append("Permalink marks (¶, #) after headings were left out.")
        for node in soup(["td", "th", "tr"]):
            if node.find_parent("table") is None:
                node.name = "div"  # browsers ignore a cell without a table
        tidy_lists(soup)
        tidy_links(soup)
        if unwrap_layout_tables(soup):
            warnings.append("Tables used for page layout were written as ordinary text.")
        protect_superscripts(soup, preserved)
        if protect_code(soup, preserved):
            warnings.append("Small pictures inside preformatted text were left out.")
        if name_remote_media(soup):
            warnings.append(REMOTE_PICTURE_WARNING)
        progress.still_working()
        root = source.resolve().parent
        for node in soup.find_all("img"):
            address = str(node.get("src", ""))
            if not address:
                move_title_to_alt_text(node)
                node.replace_with(f"[Picture not included: {node['alt']}]" if node.get("alt") else "")
                continue
            parsed = urlsplit(address)
            if parsed.scheme:
                warnings.append("External or inline HTML image was not fetched or repackaged.")
                address = clean_data_uri(address) if parsed.scheme == "data" else ""
                if address:
                    node["src"] = address
                    move_title_to_alt_text(node)
                else:
                    move_title_to_alt_text(node)
                    node.replace_with(f"[Picture not included: {node.get('alt') or 'no description'}]")
                continue
            # Compared as text first: only asking for a path such as \\server\share signs in to that server.
            candidate = Path(normpath(root / unquote(parsed.path)))
            if not candidate.is_relative_to(root) or candidate.suffix.lower() not in MIME_TYPES \
                    or not (candidate := candidate.resolve()).is_relative_to(root) or not candidate.is_file():
                warnings.append("A picture of this page was not found beside it, or its kind is not supported.")
                continue
            if candidate not in self._pictures:
                self._media += candidate.stat().st_size
                if self._media > self.options.max_uncompressed_bytes or (self._media * 4 + 2) // 3 > self.options.max_output_bytes:
                    raise UnsupportedSource(TOO_LARGE_MESSAGE)
                address = encode_image_data_uri(candidate)
                self._pictures[candidate] = self._mark + sha256(address.encode()).hexdigest(), address
            node["src"] = self._pictures[candidate][0]
            move_title_to_alt_text(node)
        for node in soup.find_all("a", href=True):
            address = str(node["href"])
            scheme = url_scheme(address)
            if scheme and scheme not in {"https", "http", "mailto"}:
                del node["href"]
                warnings.append("Unsupported link scheme removed.")
            elif not scheme and not address.startswith("#"):
                warnings.append("Some links lead to files beside the original page. They work only where those files are.")
        for node in soup(["center", "address", "fieldset", "main", "header", "footer", "nav", "aside", "figure", "figcaption", "details",
                          "summary", "legend", "dialog", "hgroup", "optgroup", "marquee"]):
            node.name = "div"  # the writer starts a new line only for names it knows
        for node in [table for table in soup("table") if table.find_parent("table") is None]:
            cells, rows = node(["td", "th"]), node("tr")
            # One long row would make every other row as wide.
            jagged = len(rows) * max((len(row(["td", "th"])) for row in rows), default=0) > max(self.options.max_cells, 2 * len(cells))
            if jagged or node.find("table") or node.find("pre") or any(map(cell_spans, cells)):
                for inner in [node, *node.find_all(True)]:
                    inner.attrs = {name: value for name, value in inner.attrs.items()
                                   if name in {"colspan", "rowspan", "href", "src", "alt", "start"}
                                   or name == "type" and inner.name == "ol"}
                for inner in node(["span", "font"]):
                    inner.unwrap()
                for row in node("tr"):
                    row.insert_after("\n")
                # An empty line would end the HTML block, and what follows would be read as Markdown.
                page = re.sub(r"<p></p>(?=\s*</)", "", re.sub(r"\r\n?", "\n", str(node)))
                replace_with_token(node, re.sub(r"\n(?=[ \t]*\n)", "&#10;", page), preserved)
                warnings.append("A table with merged cells or a table inside was written as an HTML table.")
            else:
                tidy_table(soup, node)
        progress.still_working()
        join_code(soup)
        escape_markdown_syntax(soup)
        escape_targets(soup)
        progress.still_working()
        escape_line_starts(soup)
        try:
            markdown = MarkdownWriter(keep_data_uris=True, bullets="-").convert_soup(soup)
        except RecursionError:
            markdown = soup.get_text("\n", strip=True)
            warnings.append("The page nests too deeply; its text was kept without headings, lists or tables.")
        # Finished code and tables are still behind tokens here.
        markdown = re.sub(r"\n(?:[ \t]*\n){2,}", "\n\n", re.sub(r"(?<=[^\s|]) {2,}(?=\S)", " ", markdown)).strip()
        return restore(markdown, preserved), heading
