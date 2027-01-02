"""Reads HTML pages and writes them as Markdown.

HtmlConverter repairs the markup, takes out whatever could run or load something, gives lists, links and tables a shape
that Markdown can hold, and lets markdownify write the rest. Code, formulas and complex tables are finished before that
and wait behind tokens. Pictures beside the page are embedded; pictures on the web become links.

The readers of e-books, mail and Office files use single steps of this module.
"""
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
from bs4.element import (
    CData, Comment, Doctype, PreformattedString, RubyParenthesisString, RubyTextString, TemplateString)
from markdownify import MarkdownConverter, chomp, re_extract_newlines, re_html_heading

from . import fast_html_search  # noqa: F401 -- quicker searches for every converter that uses a soup
from ..core import progress
from ..core.encoding import XML_ENCODING_PATTERN, declared_encoding, decode_text
from ..core.models import TOO_LARGE_MESSAGE, ConversionResult, UnsupportedSource
from ..core.markdown_escaping import (
    ENTITY_PATTERN, TAG_LIKE_PATTERN, escape_pattern, escape_inline_text, escape_text, code_fence, with_start_of_next,
    description_without_path)
from ..embedded_media.converter import MIME_TYPES, encode_image_data_uri, clean_data_uri


META_CHARSET_PATTERN = re.compile(rb"<meta[^>]+charset\s*=\s*[\"']?\s*([A-Za-z0-9_.:-]+)", re.I)
BLOCK_STYLE_PATTERN = re.compile(r"display\s*:\s*(?:block|flex|grid|table|list-item)\b", re.I)
HIDDEN_STYLE_PATTERN = re.compile(r"display\s*:\s*none|visibility\s*:\s*hidden", re.I)
HEADING_TAGS = ["h1", "h2", "h3", "h4", "h5", "h6"]
BLOCK_TAGS = HEADING_TAGS + [
    "p", "div", "section", "article", "header", "footer", "main", "nav", "aside", "address", "figure", "figcaption",
    "blockquote", "ul", "ol", "li", "dl", "dt", "dd", "table", "pre", "hr", "form", "fieldset", "details", "summary",
    "center"]

# HTML lets authors omit these end tags: the new tag closes an open tag of the first
# set, unless a container of the second set was opened in between.
_LIST_ITEM_END = ({"li"}, {"ul", "ol", "menu", "table"})
_TERM_END = ({"dt", "dd"}, {"dl", "table"})
_CELL_END = ({"td", "th"}, {"table"})
_ROW_GROUP_END = ({"thead", "tbody", "tfoot"}, {"table"})
OMITTED_END_TAGS = {
    "li": _LIST_ITEM_END, "dt": _TERM_END, "dd": _TERM_END, "td": _CELL_END, "th": _CELL_END, "tr": ({"tr"}, {"table"}),
    "thead": _ROW_GROUP_END, "tbody": _ROW_GROUP_END, "tfoot": _ROW_GROUP_END, "option": ({"option"}, {"select"}),
    **dict.fromkeys(("rb", "rt", "rp"), ({"rb", "rt", "rp"}, {"ruby"}))}

# Readers put this between the chapters, sheets or slides of a page they write: each part converts
# on its own, so a long book needs neither the time nor the memory of one giant page.
PART_SEPARATOR = f"<!--{uuid4().hex}-->"


# Pages made by an office program; newsletters have "mso-" styles too, but are ordinary pages.
OFFICE_PAGE_PATTERN = re.compile(r"""
    class=["']?(?:Mso[A-Z]|xl\d)|mso-list:|mso-element:|lst-kix|docs-internal-guid|
    content=["']?(?:LibreOffice|OpenOffice|StarOffice|Cocoa\ HTML\ Writer|Microsoft\ (?:Word|Excel))""", re.I | re.X)

# Browsers stop at 512 levels; deeper trees make every search slow and end in a RecursionError.
MAX_TAG_DEPTH = 300


class BrowserLikeSoup(BeautifulSoup):
    """A soup that ends tags where browsers end them; html.parser alone would nest <li>a<li>b."""

    is_too_deep = False

    def handle_starttag(self, name, *args, **kwargs):
        if len(self.tagStack) > MAX_TAG_DEPTH:  # deeper tags stand side by side
            self.endData()
            self.popTag()
            self.is_too_deep = True
        if name in BLOCK_TAGS and self.currentTag.name == "p":
            self.handle_endtag("p")
        closed_tags, containers = OMITTED_END_TAGS.get(name, ((), ()))
        for tag in reversed(self.tagStack if closed_tags else ()):
            if tag.name in closed_tags:
                self.handle_endtag(tag.name)
                break
            if tag.name in containers:
                break
        return super().handle_starttag(name, *args, **kwargs)

    def handle_endtag(self, name, *args):
        if name == "p" and not self.open_tag_counter.get("p"):
            self.endData()
            last_nodes = self.currentTag.contents[:-10:-1]  # not all of them: a page may consist of such tags
            previous = next((node for node in last_nodes if node.name or node.strip()), None)
            if previous is not None and previous.name not in BLOCK_TAGS:
                # A lone </p> is an empty paragraph for browsers, which separates the text around it.
                super().handle_starttag("p", None, None, {})
        super().handle_endtag(name, *args)


# Repairs of the source text, before it is parsed -----------------------------------------------------------------------

MAX_DOCTYPE_LENGTH = 0x4000
MAX_ENTITY_TEXT_LENGTH = 0x10000  # for all entities of a page; a few letters could ask for a very long page
_ENTITY_DECLARATION_PATTERN = re.compile(
    r"""<!ENTITY\s+([\w.:-]{1,50})\s+(?:"((?:[^"<&%]|&\#\w{1,7};){0,200})"|'((?:[^'<&%]|&\#\w{1,7};){0,200})')\s*>""")
_DOCTYPE_WITH_DECLARATIONS_PATTERN = re.compile(
    r"""<!DOCTYPE[^\[>]*\[((?:<!--(?s:.*?)-->|[^\]"']|"[^"]*"|'[^']*')*+)\]\s*>""")


def replace_custom_entities(text):
    """The page with the texts of the entities that its own DOCTYPE declares: <!ENTITY firm "Acme Ltd">.

    Entities of any other kind, such as those that stand for a file, are not looked up.
    """
    start = text.find("<!DOCTYPE", 0, MAX_DOCTYPE_LENGTH)
    doctype = start >= 0 and _DOCTYPE_WITH_DECLARATIONS_PATTERN.match(text[start:start + MAX_DOCTYPE_LENGTH])
    if not doctype:
        return text
    text_by_entity = {name: (double_quoted or single_quoted).replace('"', "&quot;").replace("'", "&#39;")
                      for name, double_quoted, single_quoted in _ENTITY_DECLARATION_PATTERN.findall(doctype[1])}
    remaining_length = MAX_ENTITY_TEXT_LENGTH

    def replace_entity(match):
        nonlocal remaining_length
        entity_text = text_by_entity.get(match[1])
        if entity_text is None or len(entity_text) > remaining_length:
            return match[0]
        remaining_length -= len(entity_text)
        return entity_text

    page = re.sub(r"&([\w.:-]{1,50});", replace_entity, text[start + doctype.end():])
    return text[:start] + "<!DOCTYPE html>" + page


def normalize_obsolete_tags(text):
    """The page with ordinary tags in place of those that browsers treat in a special way.

    </br> is a line break, and <xmp> and <listing> are preformatted text; <xmp> also shows the tags inside it.
    """
    last_end = max((match.end() for match in re.finditer(r"</xmp\s*>", text, re.I)), default=0)
    if last_end:
        text = re.sub(r"<xmp\b[^<>]*>(.*?)</xmp\s*>", lambda match: f"<pre>{html.escape(match[1])}</pre>",
                      text[:last_end], flags=re.I | re.S) + text[last_end:]
    text = re.sub(r"<(/?)listing\b", r"<\1pre", text, flags=re.I)
    return re.sub(r"(?:<br\s*/?>\s*)?</br\s*/?>", "<br>", text, flags=re.I)


def escape_unclosed_markup(text):
    """The page with markup that never ends as text; html.parser would look for the end again at every "<"."""
    text = normalize_obsolete_tags(text)
    # The parser refuses "<![" with any other word behind it.
    text = re.sub(r"<(?=!\[(?!(?:cdata|if|else|endif)(?![\w.-])))", "&lt;", text, flags=re.I)
    text = text.replace("--!>", "-->")  # this ends a comment too
    for start_pattern, end_pattern in (
            (r"<(?=!--)", r"--\s*>"), (r"<(?=!\[cdata)", r"\]\s*\]\s*>"), (r"<(?=!\[)", r"\]\s*>")):
        if re.search(start_pattern, text, re.I):
            last_end = max((match.end() for match in re.finditer(end_pattern, text)), default=0)
            text = text[:last_end] + re.sub(start_pattern, "&lt;", text[last_end:], flags=re.I)
    if re.search("<!---?>", text):  # an empty comment for browsers, where the parser would look for its end
        text = re.sub(r"<!--(?:(-?>)|.*?--\s*>)", lambda match: "" if match[1] else match[0], text, flags=re.S)
    before_last_tag_end, tag_end, rest = text.rpartition(">")
    text = before_last_tag_end + tag_end + rest.replace("<", "&lt;")
    return re.sub(r"&#(?!\d|x[0-9a-f])", "&amp;#", text, flags=re.I)


def remove_tag_prefixes(soup):
    """Takes the prefix from the names of formulas and drawings in XHTML: <m:mfrac> becomes <mfrac>."""
    for root in soup.find_all(re.compile(":(?:math|svg)$")):
        prefix = root.name.partition(":")[0] + ":"
        for node in [root, *root.find_all(True)]:
            node.name = node.name.removeprefix(prefix)


# Addresses -------------------------------------------------------------------------------------------------------------

def url_scheme(address):
    r"""The scheme of an address in lower case; "" without one, "file" for \\server\share, "invalid" for a broken one."""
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
    is_server_name = path[:1] in {"\\", "/"} and not any(folders)
    has_extension = re.search(r"\.\w{1,5}\s*$", name)
    return " ".join(name.split()) if has_extension and not is_server_name else ""


# The writer ------------------------------------------------------------------------------------------------------------

@lru_cache(maxsize=256)
def _ignores_edge_space(name):
    """Whether white space at the edges inside this tag means nothing."""
    return name is not None and (re_html_heading.match(name) is not None or name in {
        "p", "blockquote", "article", "div", "section", "ol", "ul", "li", "dl", "dt", "dd",
        "table", "thead", "tbody", "tfoot", "tr", "td", "th"})


def item_position(item, positions_by_list):
    """The place of a list item among the items of its list, counted from 1.

    ``positions_by_list`` keeps the places of all items of each list, so that they are counted only once.
    """
    parent = item.parent
    if id(parent) not in positions_by_list:
        items = (child for child in parent.contents if child.name == "li")
        positions_by_list[id(parent)] = {id(child): position for position, child in enumerate(items, 1)}
    return positions_by_list[id(parent)][id(item)]


def item_label(item, positions_by_list):
    """The label a list item shows: "3.", or "- c." where Markdown has no such number."""
    parent, position = item.parent, item_position(item, positions_by_list)
    start = str(parent.get("start") or "")
    first_number = int(start) if start.isdecimal() and len(start) < 10 else 1
    label = _format_item_number(parent, first_number + position - 1)
    return label if label[0].isdigit() else f"- {label}"


def _format_item_number(ordered_list, number):
    """The number in the style that the "type" of the list names: "3.", "c." or "III."."""
    list_type = str(ordered_list.get("type") or "")
    if list_type in {"a", "A", "i", "I"} and 0 < number < 4000:
        from .docx_numbering import format_list_number
        letter_case = "lower" if list_type.islower() else "upper"
        numeral = "Letter" if list_type in "aA" else "Roman"
        return f"{format_list_number(number, letter_case + numeral)}."
    return f"{number}."


class BaseMarkdownWriter(MarkdownConverter):
    """Writes a soup as Markdown; the Word and Office converters use it as it is.

    Link, picture and checkbox rules adapted from Microsoft MarkItDown 0.1.9 (MIT, (c) Microsoft Corporation).
    """

    class Options:
        heading_style = "atx"
        keep_data_uris = False

    joins_empty_lines = False  # whether empty lines alone become one with those around them

    def __init__(self, **options):
        super().__init__(**options)
        self._positions_by_list, self._tag_count = {}, 0

    def process_tag(self, node, parent_tags=None):
        """The rules of markdownify in one pass per tag, without its searches through parents and siblings."""
        self._tag_count += 1
        if self._tag_count % 5000 == 0:
            progress.still_working()
        name, parent_tags = node.name, parent_tags or set()
        child_parent_tags = parent_tags | {name}
        if name in {"td", "th"} or re_html_heading.match(name):
            child_parent_tags.add("_inline")
        if name in {"pre", "code", "kbd", "samp"}:
            child_parent_tags.add("_noformat")
        ignores_edge_space, is_preformatted = _ignores_edge_space(name), "pre" in child_parent_tags
        parts = [""]  # so the first look back works
        for child in node.contents:
            if isinstance(child, NavigableString):
                if isinstance(child, (Comment, Doctype)):
                    continue
                before, after = child.previous_sibling, child.next_sibling
                trims_left = ignores_edge_space and not before or before is not None and (
                    _ignores_edge_space(before.name) or before.name == "pre")
                trims_right = ignores_edge_space and not after or after is not None and (
                    _ignores_edge_space(after.name) or after.name == "pre")
                if (trims_left or trims_right) and not child.strip():
                    continue
                text = self.process_text(child, child_parent_tags, trims_left, trims_right)
            else:
                text = self.process_tag(child, child_parent_tags)
            if not text:
                continue
            if is_preformatted:
                parts.append(text)
                continue
            leading_newlines, content, trailing_newlines = re_extract_newlines.match(text).groups()
            if not content and self.joins_empty_lines:
                parts[-1] = "\n" * min(2, max(len(parts[-1]), len(leading_newlines)))
                continue
            if parts[-1] and leading_newlines:
                leading_newlines = "\n" * min(2, max(len(parts.pop()), len(leading_newlines)))
            parts += leading_newlines, content, trailing_newlines
        text = "".join(parts)
        convert = self.get_conv_fn_cached(name)
        return text if convert is None else convert(node, text, parent_tags=parent_tags)

    def process_text(self, node, parent_tags, trims_left, trims_right):
        text = str(node)
        if "pre" not in parent_tags:
            text = re.sub(r"[\t ]+", " ", re.sub(r"(?<![\t \r\n])[\t ]*+[\r\n][\t \r\n]*", "\n", text))
        if "_noformat" not in parent_tags:
            text = self.escape(text, parent_tags)
        if trims_left:
            text = text.lstrip(" \t\r\n")
        return text.rstrip() if trims_right else text

    def convert_li(self, el, text, parent_tags):
        text = (text or "").strip()
        if not text:
            return "\n"
        marker = "- "
        if el.parent is not None and el.parent.name == "ol":
            marker = item_label(el, self._positions_by_list) + " "
        indent = " " * (2 if marker[0] == "-" else len(marker))
        return marker + re.sub(r"\n(?=[^\n])", "\n" + indent, text) + "\n"

    def convert_tr(self, el, text, parent_tags):
        # Only the first row needs the rules of markdownify, which search the whole row and its neighbours.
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
            # Escape what Markdown would trip over; existing %HH (every second part) stays as it is.
            safe_characters = "/@" if scheme == "mailto" else "/"
            path = "".join(part if index % 2 else quote(part, safe=safe_characters)
                           for index, part in enumerate(re.split(r"(%[0-9A-Fa-f]{2})", address.path)))
            href = address._replace(path=path).geturl()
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
        prefix, suffix, content = chomp(text)
        if content:
            return f"{prefix}<u>{content}</u>{suffix}"
        return text if not text.strip() else ""

    def convert_strike(self, el, text, parent_tags):
        return self.convert_s(el, text, parent_tags)


class MarkdownWriter(BaseMarkdownWriter):
    """The writer for pages that HtmlConverter has prepared."""

    joins_empty_lines = True

    def convert_a(self, el, text, parent_tags):
        # <a href="script">script</a> must not become the autolink "<script>".
        self.options["autolinks"] = url_scheme(el.get("href", "")) != ""
        return super().convert_a(el, text, parent_tags)

    def convert_list(self, el, text, parent_tags):
        after = el.next_sibling
        while after is not None and after.name is None and not after.strip():
            after = after.next_sibling
        # What follows a list in the same item would continue the last item of that list.
        needs_empty_line = "li" in parent_tags and after is not None and after.name not in {"ul", "ol"}
        return super().convert_list(el, text, parent_tags) + ("\n\n" if needs_empty_line else "")

    convert_ul = convert_ol = convert_list

    def convert_p(self, el, text, parent_tags):
        return super().convert_p(el, text, parent_tags) or "\n\n"  # an empty one still separates the text around it

    def convert_div(self, el, text, parent_tags):
        return super().convert_div(el, text, parent_tags) or "\n\n"

    def convert_br(self, el, text, parent_tags):
        return "<br>" if parent_tags & {"td", "th"} else super().convert_br(el, text, parent_tags)

    def convert_td(self, el, text, parent_tags):
        # "\<br>" is text of the page, not a line break.
        text = re.sub(r"(?<!\s)\s*(?<!\\)<br>(?:\s|<br>)*", "<br>", text.replace("\n", " ")).strip()
        text = re.sub(r"^<br>|(?<!\\)<br>$", "", text)
        # An odd number of backslashes keeps the pipe inside the cell, in code spans too.
        text = re.sub(r"(?<!\\)(\\*)\|", lambda match: match[1] + "\\" * (1 + len(match[1]) % 2) + "|", text)
        return " " + text + " |"

    convert_th = convert_td


# Finished contents behind tokens ---------------------------------------------------------------------------------------

# A token stands for finished Markdown or HTML, which the writer would change. The dict ``preserved``, which most steps
# below receive, holds the contents by token. "SCRIPT" marks the token of a content inside a line.
TOKEN_PATTERN = re.compile(r"PRESERVED(?:SCRIPT)?[0-9A-F]{32}")


def replace_with_token(node, content, preserved, inline=False):
    """Hold finished Markdown or HTML behind a token which the writer leaves alone."""
    token = "PRESERVED" + ("SCRIPT" if inline else "") + uuid4().hex.upper()
    preserved[token] = content
    if inline:
        node.replace_with(token)
    else:
        node.name = "div"  # the writer puts a <div> on its own line
        node.string = token


def restore_preserved(markdown, preserved):
    """The Markdown with the finished contents in place of their tokens."""
    def fill_token(match):
        content = preserved.get(match[0])
        return match[0] if content is None else TOKEN_PATTERN.sub(fill_token, content)  # one may hold others

    def fill_line(match):
        # Each line repeats the list or quote prefix; otherwise the block would end the list.
        prefix, token = match[1], match[2]
        next_prefix = re.sub(r"[^> ]", " ", prefix)
        first_line, *other_lines = TOKEN_PATTERN.sub(fill_token, token).rstrip("\n").split("\n")
        other_lines = [next_prefix + line if line else next_prefix.rstrip() for line in other_lines]
        return prefix + "\n".join([first_line, *other_lines])

    # Only marks of lists and quotes: behind the "**" of bold text a fence would not hide the code.
    markdown = re.sub(r"^((?:[ >]|[*+-] |\d+\. )*)(PRESERVED[0-9A-F]{32}) *$", fill_line, markdown, flags=re.M)
    # A block in a heading: a fence after other text on its line would not hide the code.
    markdown = re.sub(r"(?<! ) *(PRESERVED[0-9A-F]{32}) *", r"\n\n\1\n\n", markdown)
    return TOKEN_PATTERN.sub(fill_token, markdown)


def _superscript_html(node):
    """The text of a node, with the raised and lowered text inside it: e^x² has two levels."""
    if isinstance(node, NavigableString):
        return html.escape(node, quote=False)
    text = "".join(map(_superscript_html, node.contents))
    return f"<{node.name}>{text}</{node.name}>" if node.name in {"sup", "sub"} and text.strip() else text


def protect_superscripts(soup, preserved):
    """Keep superscript/subscript; the Markdown writer would flatten x² to x2."""
    for node in soup.find_all(["sup", "sub"]):
        code_block = node.find_parent("pre")
        if code_block is not None:
            if code_block.find_parent("table") is None and node.get_text(strip=True):  # one in a table stays HTML
                node.insert(0, "^" if node.name == "sup" else "_")  # 10⁵ must not become 105
            continue
        if node.find_parent(["sup", "sub"]) is not None or node.find(["a", "img", "br"] + BLOCK_TAGS):
            continue
        # Viewers read Markdown inside <sup>, so link, code and table characters must stay text there.
        text = re.sub(r"\](?=[(:])|[`|]", lambda match: f"&#{ord(match[0])};", _superscript_html(node))
        replace_with_token(node, text, preserved, inline=True)


# Formulas --------------------------------------------------------------------------------------------------------------

# The signs between the parts of these MathML elements.
MATH_OPERATORS = {
    "mfrac": "/", "msup": "^", "msub": "_", "msubsup": "_^", "munder": "_", "mover": "^", "munderover": "_^"}


def _parenthesize_operand(text):
    return text if text.isalnum() else f"({text})"


def math_text(node):
    """MathML without TeX source as one readable line: 1/2 must not become 12."""
    if isinstance(node, NavigableString):
        return " ".join(node.split())
    if node.name == "mmultiscripts":
        return _multiscripts_text(node)
    parts = [math_text(child) for child in node.children if child.name not in {"annotation", "annotation-xml"}]
    parts = [part for part in parts if part]
    operators = MATH_OPERATORS.get(node.name, "")
    if operators and len(parts) == len(operators) + 1:
        if node.name == "mfrac" and re.fullmatch(r"0(?:\.0*)?[a-z]*", str(node.get("linethickness", "")).strip()):
            return f"({parts[0]} over {parts[1]})"  # without a line it is no fraction: n over k
        is_accent = node.name in {"munder", "mover"} and len(parts[1]) == 1 and not parts[1].isalnum()
        if is_accent:
            return "".join(parts)
        return "".join(operator + _parenthesize_operand(part) for operator, part in zip(["", *operators], parts))
    if node.name == "mroot" and len(parts) == 2:
        return f"({parts[0]})^(1/{_parenthesize_operand(parts[1])})"
    if node.name == "mfenced":
        return _fenced_text(node, parts)
    text = {"mtable": "; ", "mtr": ", ", "mlabeledtr": ", "}.get(node.name, "").join(parts)
    if node.name == "msqrt":
        return f"√({text})"
    return f" {text} " if node.name == "mtext" else text


def _multiscripts_text(node):
    """A <mmultiscripts>: the base, pairs of scripts behind it, and after <mprescripts> pairs that stand before it."""
    children = [child for child in node.children if child.name]
    texts = [math_text(child) for child in children]
    behind_end = next((index for index, child in enumerate(children) if child.name == "mprescripts"), len(children))
    return _join_scripts(texts[behind_end + 1:]) + "".join(texts[:1]) + _join_scripts(texts[1:behind_end])


def _join_scripts(texts):
    """Lowered and raised texts by turns, each with its sign; an empty one only keeps its place."""
    return "".join("_^"[index % 2] + _parenthesize_operand(text) for index, text in enumerate(texts) if text)


def _fenced_text(node, parts):
    """A <mfenced>: its parts between brackets. The last separator also serves all parts that have none of their own."""
    separators = "".join(str(node.get("separators", ",")).split())
    content = ""
    for index, part in enumerate(parts):
        separator = separators[min(index, len(separators)) - 1] if index and separators else ""
        content += separator + part
    return f"{node.get('open', '(')}{content}{node.get('close', ')')}"


def protect_math(soup, preserved):
    """Write each formula once, as $TeX$; pages repeat it as MathML, styled HTML or a picture."""
    sources = set()
    for node in soup("math"):
        annotation = node.find("annotation", encoding="application/x-tex")
        if annotation is None or not annotation.get_text().strip():
            node.replace_with(math_text(node) or str(node.get("alttext", "")))
            continue
        sources.add(" ".join(annotation.get_text().split()))
        _protect_tex(node, annotation.get_text(), preserved, is_display=node.get("display") == "block")
    for node in soup("script", type=re.compile("^math/tex")):
        _protect_tex(node, node.get_text(), preserved, is_display="display" in node["type"])
    for node in soup("img", alt=True) if sources else ():
        if " ".join(node["alt"].split()) in sources:
            _protect_tex(node, node["alt"], preserved)
    for node in soup.select(".katex-mathml + .katex-html"):
        node.decompose()


def _protect_tex(node, tex, preserved, is_display=False):
    """Put the TeX source of a formula in place of a node; a display formula has a line of its own."""
    tex = re.sub(r"^\{\\displaystyle\s(.*)\}$", r"\1", " ".join(tex.split())).strip()
    # The same formula without the characters that would open a tag, a link or a table cell.
    tex = tex.replace("](", "] (").replace(r"\|", r"\Vert ").replace("|", r"\vert ")
    tex = TAG_LIKE_PATTERN.sub(r"\\lt ", tex)
    replace_with_token(node, f"$${tex}$$" if is_display else f"${tex}$", preserved, inline=True)


# Removal of everything active, and texts that stand only in attributes -------------------------------------------------

ACTIVE_TAGS = ["script", "style", "iframe", "object", "embed", "frame", "frameset",
               "base", "meta", "link", "template"]
INERT_WRAPPERS = ["svg", "math", "button", "select", "option", "textarea"]
URL_ATTRIBUTES = {"href", "src", "xlink:href", "poster", "background", "cite"}
SAFE_SCHEMES = {"http", "https", "mailto"}
# No links in Markdown, but a reader needs the address.
SCHEMES_SHOWN_AS_TEXT = {
    "ftp", "ftps", "sftp", "gopher", "telnet", "news", "nntp", "irc", "ircs", "sms", "sip", "callto", "skype", "geo",
    "webcal", "magnet"}
CONTROL_CHARACTER_PATTERN = re.compile(r"[\x00-\x1f\x7f]")


def expand_embedded_pages(soup):
    """Make pages that stand whole in an attribute of their frame, and the contents of web components, visible."""
    for frame in soup("iframe"):
        if frame.get("srcdoc"):
            inner_page = BrowserLikeSoup(escape_unclosed_markup(str(frame.attrs.pop("srcdoc"))), "html.parser")
            for title in inner_page("title"):
                title.decompose()
            frame.name = "div"
            frame.clear()
            frame.extend(list(inner_page.contents))
    for template in soup("template"):
        if template.get("shadowrootmode") or template.get("shadowmode"):  # the second in web archives of Chrome
            template.name = "div"
            for text in template.find_all(string=lambda text: type(text) is TemplateString):
                text.replace_with(NavigableString(text))


_CONTENT_RULE_PATTERN = re.compile(
    r"""(?:^|;)\s*content\s*:\s*(?:"([^"\\]{1,200})"|'([^'\\]{1,200})')\s*(?:!\s*important\s*)?(?:;|$)""", re.I)


def insert_style_sheet_texts(soup):
    """Insert words that a style sheet puts before or behind its elements: .note::before {content: "Note:"}."""
    found = []
    for style in soup("style"):
        found += _find_style_sheet_texts(style.string or "")
    for selector, position, text in found[:50]:
        with suppress(Exception):  # no selector after all
            for node in soup.select(selector, limit=1000):
                node.insert(0 if position == "before" else len(node.contents), text)


def _find_style_sheet_texts(style_sheet):
    """(selector, "before" or "after", text) for every rule that adds words.

    Selectors with parents or states are left out.
    """
    css = re.sub(r"/\*(?:.*?\*/|.*)", "", style_sheet, flags=re.S)
    if not re.search(r":(?:before|after)\b", css):
        return []
    found = []
    depth, start, selectors = 0, 0, ""
    for brace in re.finditer("[{}]", css):
        piece, start = css[start:brace.start()], brace.end()
        if brace[0] == "{":
            depth += 1
            selectors = piece if depth == 1 else ""  # rules inside @media are for other screens or paper
            continue
        depth = max(depth - 1, 0)
        content = _CONTENT_RULE_PATTERN.search(piece) if depth == 0 else None
        text = content and (content[1] or content[2])
        if not text or not re.search(r"[^\W\d_]{2}", text):  # no word
            continue
        for selector in selectors.split(","):
            match = re.fullmatch(r"\s*([\w.#-]+)::?(before|after)\s*", selector, re.I)
            if match:
                found.append((match[1], match[2].lower(), text))
    return found


def convert_object_pictures(soup):
    """Write pictures shown by <object>, <embed> and the <image> of a drawing as <img>."""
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
        for child in reversed(list(node.contents)):  # nothing ended the tag, so it holds what follows it
            node.insert_after(child.extract())
        node.name, node["src"] = "img", address


def _is_empty(node):
    """Whether a node has neither text nor pictures nor input fields."""
    return not any(text.strip() for text in node.strings) and node.find(["img", "input"]) is None


def _put_spaces_around(node):
    node.insert_before(" ")
    node.insert_after(" ")


def write_labels(soup):
    """Write what browsers show without a text in the page.

    These are the hints in empty fields, the names of groups and icons, and the links in the areas of a picture.
    """
    _link_map_areas(soup)
    _write_choice_labels(soup)
    _write_text_areas(soup)
    for node in soup(["progress", "meter"]):
        if _is_empty(node) and node.get("value"):
            node.string = str(node["value"]) + (f"/{node['max']}" if node.get("max") else "")
    _separate_drawing_texts(soup)
    _write_icon_names(soup)
    _write_abbreviations(soup)


def _link_map_areas(soup):
    """Make the areas of a picture, each of which leads somewhere else, ordinary links."""
    seen = set()
    for area in soup("area"):
        address = str(area.get("href") or "")
        label = " ".join(description_without_path(str(area.get("alt") or area.get("title") or "")).split())
        if not label:
            is_plain_web_address = url_scheme(address) in {"", "http", "https"} and not re.search("[?#]", address)
            label = address if is_plain_web_address else linked_file_name(address)
        if address and label and (address, label) not in seen:
            seen.add((address, label))
            area.name, area.attrs, area.string = "a", {"href": address}, label
            area.insert_after(" ")


def _write_choice_labels(soup):
    """Write the names of groups of choices, and of choices that have no text."""
    for node in soup(["option", "optgroup"]):
        label = str(node.get("label") or "").strip()
        if node.name == "optgroup":
            node.insert(0, f"{label}: " if label else "")
        elif _is_empty(node) and (label or node.find_parent("datalist") is not None):
            node.string = label or str(node.get("value") or "")


def _write_text_areas(soup):
    """Keep the lines of a text field, and write the hint of an empty one."""
    for field in soup("textarea"):
        if _is_empty(field):
            field.string = f"[{field['placeholder']}]" if field.get("placeholder") else ""
        for text in field.find_all(string=re.compile("\n")):
            lines = text.strip("\r\n").split("\n")
            text.replace_with(*[part for line in lines for part in (soup.new_tag("br"), line)][1:])


def _separate_drawing_texts(soup):
    """Put spaces around the texts of drawings: each has a place of its own in the picture."""
    if soup.find("svg") is None:
        return
    for node in soup(["text", "tspan", "title", "desc", "metadata"]):
        if node.name == "metadata":
            node.decompose()
        elif node.find_parent("svg") is not None and (node.name != "tspan" or {"x", "y", "dy"} & node.attrs.keys()):
            _put_spaces_around(node)


def _write_icon_names(soup):
    """Write the name of each icon, and of each link or button that shows only an icon."""
    text_by_owner = {}  # the text of the link or button around an icon, by id
    for node in soup(["svg", "button", "a", "span", "i", "div"]):
        if node.name == "a" and str(node.get("href", "")).startswith("#"):
            continue  # an icon that only marks the place of a heading
        # A link with neither text nor icon shows nothing, whatever its title says.
        is_icon_link = node.name == "a" and node.get("title") and (node.get("class") or node.find(True) is not None)
        label = str(node.get("aria-label") or is_icon_link and node["title"] or "").strip()
        if node.name == "a" and not node.get("href") and node.get("xlink:href"):
            node["href"] = node["xlink:href"]
        if not label:
            continue
        can_be_icon = (node.name != "div" or node.get("role") == "img") and node.get("role") != "doc-pagebreak"
        if not can_be_icon or not _is_empty(node):
            continue
        owner = node.find_parent(["a", "button"])
        if owner is not None:
            if id(owner) not in text_by_owner:
                text_by_owner[id(owner)] = owner.get_text().lower()
            if label.lower() in text_by_owner[id(owner)]:
                continue  # the words stand beside the icon
        node.append(label)
        if label == str(node.get("title", "")).strip():
            del node["title"]


def _write_abbreviations(soup):
    """Write the meaning of each abbreviation once, unless the page explains it somewhere itself."""
    seen, page_text = set(), None
    for node in soup(["abbr", "acronym"]):
        meaning = " ".join(str(node.get("title") or "").split())
        is_date = re.match(r"\d{4}-\d\d", meaning)  # old pages keep the time of a post there
        if not meaning or meaning.lower() in seen or is_date:
            continue
        seen.add(meaning.lower())
        if page_text is None:
            page_text = soup.get_text().lower()
        if len(seen) > 500 or meaning.lower() not in page_text:
            node.insert_after(f" ({meaning})")


def sanitize_html(soup):
    """Drop markup that would run script when preserved HTML reaches a Markdown viewer.

    Returns whether frames, drawings or plug-ins were left out.
    """
    _resolve_relative_links(soup)
    shape_tags = ["path", "rect", "circle", "line", "polyline", "polygon"]
    # Many shapes and a text: a diagram, no icon.
    has_drawings = any(len(drawing(shape_tags)) > 3 and drawing.find("text") for drawing in soup("svg"))
    has_embedded_content = _link_embedded_content(soup)
    for node in soup(ACTIVE_TAGS):
        node.decompose()
    for node in soup(["menu", "dir"]):
        node.name = "ul"
    for node in soup("form"):
        node.name = "div"
    _write_input_fields(soup)
    for option in soup("option", selected=True):
        if option.get_text(strip=True):  # alone, the mark would stand before the next choice
            option.insert(0, "☑ ")
    for node in soup(INERT_WRAPPERS):
        node.insert_after(" ")  # form controls render as separate boxes, not glued text
        node.unwrap()
    _clean_attributes(soup)
    return has_drawings or has_embedded_content


def _resolve_relative_links(soup):
    """Complete the links of a page that names its own address in <base>."""
    base = soup.find("base", href=True)
    if base is None or url_scheme(base["href"]) not in {"http", "https"}:
        return
    for link in soup.find_all("a", href=re.compile(r"^(?!#|\s*[A-Za-z][A-Za-z0-9+.-]*:)")):
        with suppress(ValueError):
            link["href"] = urljoin(base["href"], link["href"])


def _link_embedded_content(soup):
    """Put a link before each frame and plug-in that shows something from the web; whether there was any content."""
    has_content = False
    for node in soup(["iframe", "object", "embed"]):
        address = str(node.get("src") or node.get("data") or "")
        has_content = has_content or bool(address or node.get("srcdoc"))
        if url_scheme(address) in {"http", "https"}:
            link = soup.new_tag("a", href=address)
            link.string = str(node.get("title") or address)
            node.insert_before(link, " ")
        if node.name == "object":
            node.name = "div"  # its content stands in for what it would show
    return has_content


def _write_input_fields(soup):
    """Write the value, hint or state of each input field as text."""
    for field in soup("input"):
        kind = str(field.get("type", "text")).lower()
        value = str(field.get("value", "")).strip()
        hint = str(field.get("placeholder", "")).strip()
        if kind == "image":
            value = str(field.get("alt", "")).strip() or value
        if kind in {"checkbox", "radio"}:
            field.replace_with(" ☑ " if field.has_attr("checked") else " ☐ ")
        elif not value and hint and kind != "hidden":
            field.replace_with(f" [{hint}] ")
        elif value and kind not in {"hidden", "password"}:  # never copy secrets out of a form
            field.replace_with(f" {value} ")
        else:
            field.decompose()


def _clean_attributes(soup):
    """Delete attributes with script or an unsafe address, and write addresses that cannot be links behind their text."""
    for node in soup.find_all(True):
        for name in list(node.attrs):
            value = str(node.attrs[name]).strip()
            if name == "style" and node.name in {"span", "label", "a", "b", "strong"} \
                    and BLOCK_STYLE_PATTERN.search(value):
                _put_spaces_around(node)  # it has a line of its own
            if name == "href" and value.lower().startswith("tel:"):
                _write_phone_number(node, value)
            scheme = ""
            if name.lower() in URL_ATTRIBUTES:
                # "java\x01script:" would become a scheme later
                value = node.attrs[name] = CONTROL_CHARACTER_PATTERN.sub("", value)
                scheme = url_scheme(value)
                if name == "href":
                    _write_address_without_link(node, value, scheme)
            is_active = name.lower().startswith("on") or name.lower() in {"action", "formaction", "srcdoc"}
            is_inline_picture = scheme == "data" and value.lower().startswith("data:image/")
            is_unsafe_address = scheme and scheme not in SAFE_SCHEMES and not is_inline_picture
            if is_active or is_unsafe_address:
                del node.attrs[name]
            elif name in {"start", "colspan", "rowspan"} \
                    and not re.fullmatch("-?[0-9]{1,9}" if name == "start" else "[0-9]{1,9}", value):
                del node.attrs[name]  # "\u00b2" is a digit for Python, but not a number
            elif name in {"href", "src"} and value.startswith("//"):
                node.attrs[name] = "https:" + value  # "//host/a.png" means nothing outside a web page


def _write_phone_number(link, address):
    """Write the number of a "tel:" link behind its text, unless it stands there."""
    number = re.sub(r"\D", "", address)
    if number not in re.sub(r"\D", "", link.get_text()):
        link.append(f" ({'+' if '+' in address else ''}{number})")


def _write_address_without_link(link, address, scheme):
    """Write an address that Markdown cannot link, or the name of a linked file, behind the text of the link."""
    if scheme in SCHEMES_SHOWN_AS_TEXT and address.partition(":")[2].strip("/").lower() not in link.get_text().lower():
        link.append(f" ({address})")
    elif "#_" not in address:
        file_name = linked_file_name(address)
        if file_name and file_name.lower() not in link.get_text().lower():
            link.append(f" ({file_name})")


# Escaping --------------------------------------------------------------------------------------------------------------

# Paragraph text that Markdown would read as a heading, quote or rule.
LINE_START_PATTERN = re.compile(r"^(\s*)(#{1,6}(?=\s|$)|>|(?:=+|-+)(?=\s*$))")


def escape_line_starts(soup):
    for text in soup.find_all(string=LINE_START_PATTERN):
        before = text.previous_sibling
        starts_line = text.parent.name in {"p", "li", "div", "blockquote"} and (before is None or before.name == "br")
        if starts_line and text.find_parent("table") is None:
            text.replace_with(LINE_START_PATTERN.sub(r"\1\\\2", text))


def escape_markdown_syntax(soup):
    """Keep text such as "[x](javascript:...)", "<img onerror=...>", "&lt;" or a lone backtick literal."""
    special_pattern = re.compile(r"\][(:]|[`\\&]|~~|" + TAG_LIKE_PATTERN.pattern)
    for text, next_start in with_start_of_next(soup.find_all(string=True)):
        if special_pattern.search(text + next_start) and not isinstance(text, PreformattedString) \
                and text.find_parent(["pre", "code", "kbd", "samp"]) is None:
            text.replace_with(escape_text(text, next_start))


_BALANCED_PARENTHESES_PATTERN = re.compile(r"[^()]*(?:\([^()]*\)[^()]*)*")
_BALANCED_BRACKETS_PATTERN = re.compile(r"(?:[^\[\]!]|!(?!\[)|\[[^\[\]]*\])*")


def escape_targets(soup):
    """Keep link and picture addresses, titles and descriptions on one line and in their place."""
    for node in soup.find_all(["a", "img"]):
        for name in {"href", "src"} & node.attrs.keys():
            address = re.sub(r"[\s<>\\`]", lambda match: quote(match[0]), node[name].strip())
            if not _BALANCED_PARENTHESES_PATTERN.fullmatch(address):
                address = address.replace("(", "%28").replace(")", "%29")
            node[name] = address
        if node.get("title"):
            node["title"] = escape_inline_text(node["title"])
        if node.name == "img":
            node["alt"] = escape_inline_text(node.get("alt", ""))
            # An address with "![x](https:...)" in it would load that picture in simple viewers.
            node["src"] = re.sub(ENTITY_PATTERN, "&amp;", node.get("src", "")).replace("[", "%5B").replace("]", "%5D")
        elif not _BALANCED_BRACKETS_PATTERN.fullmatch(node.get_text()):
            # "[" and "![" of the text would pair with the end of the link.
            for text in node.find_all(string=re.compile(r"[\[\]]")):
                if text.find_parent(["code", "kbd", "samp"]) is None:
                    text.replace_with(escape_pattern(r"[\[\]]", text))


# White space, emphasis and ruby ----------------------------------------------------------------------------------------

def tidy_text(soup):
    """Collapse white space as browsers do, and give emphasis and ruby a form that Markdown can hold."""
    _collapse_white_space(soup)
    for node in soup(["a", "b", "strong", "i", "em", "u", "s", "del", "code"]):
        # any() stops at the first word; nested tags would collect the same long text again and again.
        if not any(text.strip() for text in node.strings) and node.get_text() and node.find("img") is None:
            node.unwrap()  # the writer drops emphasis around a lone space, space included
    _tidy_emphasis(soup)
    bracketed_ruby_ids = {id(node.parent) for node in soup("rp")}
    for reading in soup("rt"):
        if id(reading.parent) not in bracketed_ruby_ids:  # browsers put the reading above the word
            reading.insert(0, "(")
            reading.append(")")


def _collapse_white_space(soup):
    """Collapse source line breaks to spaces, as browsers do.

    The writer drops other whitespace at the edge of <b> or <a>, which glues words,
    and a wrapped source line starting with "1." or "#" would become a list or heading.
    """
    for text in soup.find_all(string=re.compile(r"[\t\n\f\r\xa0]|  ")):
        if text.find_parent("pre") is not None:
            continue
        collapsed = re.sub(r"[ \t\n\f\r]+", " ", text)
        collapsed = re.sub(r"^[ \xa0]+|(?<![ \xa0])[ \xa0]+$", " ", collapsed)
        follows_line_break = getattr(text.previous_sibling, "name", None) == "br"
        text.replace_with(collapsed.lstrip(" ") if follows_line_break else collapsed)


def _tidy_emphasis(soup):
    """Join bold or italic neighbours, and move line breaks and signs at the edges out of them."""
    for names in (("b", "strong"), ("i", "em")):
        for node in soup(names):
            if node.parent is None:  # joined with the one before it
                continue
            while getattr(node.next_sibling, "name", None) in names:  # **Na****ma** would show its stars
                neighbour = node.next_sibling.extract()
                node.extend(list(neighbour.contents))
            # The writer drops a line break at the edge.
            for edge_index, insert_outside in ((-1, node.insert_after), (0, node.insert_before)):
                while len(node.contents) > 1 and _is_line_break(node.contents[edge_index]):
                    insert_outside(node.contents[edge_index].extract())
            _move_signs_out(node)


def _is_line_break(node):
    """Whether a node is a <br>, an empty paragraph or an empty text."""
    return not node or node.name == "br" or node.name == "p" and _is_empty(node)


def _text_at_edge(node, at_end):
    """The first or last text of a tag; None where a picture, a line break or a block stands there."""
    while node is not None and not isinstance(node, NavigableString):
        if node.name in BLOCK_TAGS:
            return None
        node = next((child for child in (reversed(node.contents) if at_end else node.contents)
                     if child.name in {"br", "img", *BLOCK_TAGS} or any(getattr(child, "strings", [child]))), None)
    return node


def _count_leading_signs(text):
    """How many signs a text starts with, before its first word. Accents and vowel signs belong to their letter."""
    count = next((index for index, char in enumerate(text) if category(char)[0] not in "PS"), 0)
    return 0 if text[count:count + 1].isspace() else count


def _move_signs_out(node):
    """Move signs at the edge of bold text outside when a letter follows: "**Name:**Ann" is no bold text in Markdown."""
    if node.find_parent(["pre", "code"]) is not None:
        return
    after, before = node.next_sibling, node.previous_sibling
    if type(after) is NavigableString and after[:1].isalnum():
        text = _text_at_edge(node, at_end=True)
        sign_count = _count_leading_signs(text[::-1]) if text else 0
        if sign_count:
            node.insert_after(NavigableString(text[-sign_count:]))
            text.replace_with(text[:-sign_count])
    if type(before) is NavigableString and before[-1:].isalnum():
        text = _text_at_edge(node, at_end=False)
        sign_count = _count_leading_signs(text) if text else 0
        if sign_count:
            node.insert_before(NavigableString(text[:sign_count]))
            text.replace_with(text[sign_count:])


def move_title_to_alt_text(picture):
    """With a title behind its address a picture can be neither written once nor saved as a file."""
    if picture.get("title"):
        texts = (picture.get("alt"), description_without_path(picture.attrs.pop("title")))
        picture["alt"] = " - ".join(dict.fromkeys(filter(None, texts)))


# Lists and links -------------------------------------------------------------------------------------------------------

LIST_STYLE_PATTERN = re.compile(r"list-style(?:-type)?\s*:[^;]*\b(lower|upper)-(alpha|latin|roman)\b", re.I)


def number_lists(soup):
    """Lists that count down or jump keep the numbers of the page as text; Markdown would count them anew."""
    for ordered_list in soup("ol"):
        items = ordered_list.find_all("li", recursive=False)
        counts_down = ordered_list.has_attr("reversed")
        style = LIST_STYLE_PATTERN.search(f"{items[0].get('style')};{ordered_list.get('style')}") if items else None
        if style:
            letter_case, numeral = style[1].lower(), style[2].lower()
            list_type = "i" if numeral == "roman" else "a"
            ordered_list["type"] = list_type.upper() if letter_case == "upper" else list_type
        start = str(ordered_list.get("start") or "")
        has_special_numbers = counts_down or start[:1] == "-" or any(item.has_attr("value") for item in items)
        if not items or not has_special_numbers:
            continue
        numbers = _read_item_numbers(items, start, counts_down)
        if numbers == list(range(numbers[0], numbers[0] + len(items))) and numbers[0] >= 0:
            ordered_list["start"] = str(numbers[0])
            continue
        for item, number in zip(items, numbers):
            ordered_list["start"] = str(number)
            item.insert(0, f"{_format_item_number(ordered_list, number)} ")
        ordered_list.name = "ul"


def _read_item_numbers(items, start, counts_down):
    """The number of each item as browsers count them, with the "start" of the list and the "value" of items."""
    if re.fullmatch("-?[0-9]{1,9}", start):
        number = int(start)
    else:
        number = len(items) if counts_down else 1
    numbers = []
    for item in items:
        value = str(item.get("value", ""))
        if re.fullmatch("-?[0-9]{1,9}", value):
            number = int(value)
        numbers.append(number)
        number += -1 if counts_down else 1
    return numbers


def tidy_lists(soup):
    """Repair lists nested directly in lists, and write definition lists as bold terms with bullets."""
    number_lists(soup)
    for inner_list in soup.select("ul > ul, ul > ol, ol > ul, ol > ol"):
        item = inner_list.find_previous_sibling("li")
        if item is None:
            inner_list.wrap(soup.new_tag("li"))
        else:
            item.append(inner_list.extract())
    _wrap_text_between_items(soup)
    _convert_definition_lists(soup)


def _wrap_text_between_items(soup):
    """Put text between the items of a list in a block of its own; it would join the item after it."""
    def is_inline(node):
        return node.name not in BLOCK_TAGS and (node.name is None or node.find(BLOCK_TAGS) is None)

    def has_content(node):
        if node.name is None:
            return node.strip()
        return node.get_text(strip=True) or node.find("img")

    for list_node in soup(["ul", "ol"]):
        for are_inline, nodes in groupby(list(list_node.children), key=is_inline):
            nodes = list(nodes)
            if are_inline and any(map(has_content, nodes)):
                block = soup.new_tag("div")
                nodes[0].insert_before(block)
                block.extend(nodes)


def _convert_definition_lists(soup):
    """Make each term a bold paragraph, and the descriptions that follow it a bullet list."""
    for term in soup("dt"):
        term.name = "p"
        if term.get_text(strip=True) and term.find(BLOCK_TAGS + ["b", "strong"]) is None:
            strong = soup.new_tag("strong")
            strong.extend(list(term.contents))
            term.append(strong)
    new_list_ids = set()
    for description in soup("dd"):
        description.name = "li"
        before = description.previous_sibling
        while isinstance(before, NavigableString) and not before.strip():
            before = before.previous_sibling
        if id(before) in new_list_ids:
            before.append(description.extract())
        else:
            new_list_ids.add(id(description.wrap(soup.new_tag("ul"))))
    for node in soup("dl"):
        node.name = "div"


def tidy_links(soup):
    """A Markdown link cannot hold headings or paragraphs: move it onto the heading or flatten it."""
    for link in soup("a", href=True):
        if link.find(BLOCK_TAGS) is None:
            continue
        heading = next((node for node in link(HEADING_TAGS) if node.get_text(strip=True)), None)
        if heading is None and link.find(["ul", "ol", "table", "pre", "blockquote"]) is None:
            for block in link(BLOCK_TAGS):
                _put_spaces_around(block)
                block.unwrap()
            continue
        inner_link = soup.new_tag("a", href=link["href"])
        if heading is not None:
            inner_link.extend(list(heading.contents))
            heading.append(inner_link)
        else:
            first_text = next((text for text in link.find_all(string=True) if text.strip()), None)
            if first_text is not None and first_text.find_parent("pre") is None:
                first_text.wrap(inner_link)
        link.unwrap()


# Pictures and media on the web -----------------------------------------------------------------------------------------

REMOTE_PICTURE_WARNING = "Pictures and media on the web were not loaded; their addresses are links."


def remote_picture_link(alt, address):
    """HTML for a picture that is not in the document: its address on the web, never a path on somebody's computer."""
    alt = " ".join(description_without_path(alt or "").split())
    if url_scheme(address) not in {"http", "https"}:
        return html.escape(f"[Picture not included: {alt or 'no description'}]")
    return f'<a href="{html.escape(address.strip())}">{html.escape(f"Picture: {alt}" if alt else "Picture")}</a>'


def link_remote_media(soup):
    """Write pictures and media on the web as links: a viewer would load a picture by itself, which tells its server
    that, when and where the document is read. Returns whether there were any."""
    found = False
    for player in soup(["video", "audio"]):
        source = player if player.get("src") else player.find("source", src=True) or player
        link = soup.new_tag("a", href=source.get("src", ""))
        name = description_without_path(str(player.get("title") or player.get("aria-label") or "")).strip()
        link.string = f"{player.name.title()}: {name}" if name else player.name.title()
        player.insert_after(" ", link)
        player.unwrap()
        found = True
    for picture in soup("img"):
        if url_scheme(str(picture.get("src", ""))) in {"http", "https"}:
            _link_remote_picture(soup, picture)
            found = True
    return found


def _link_remote_picture(soup, picture):
    """Put a link in place of a picture on the web."""
    if {str(picture.get(side, "")).strip() for side in ("width", "height")} <= {"0", "1"}:
        picture.decompose()  # invisible: it only counts readers
        return
    address = str(picture.get("src", ""))
    move_title_to_alt_text(picture)
    alt = " ".join(picture.get("alt", "").split())
    link = soup.new_tag("a", href=address)
    link.string = f"Picture: {alt}" if alt else "Picture"
    outer_link = picture.find_parent("a", href=True)
    if outer_link is None:
        picture.replace_with(link)
        return
    # A link cannot stand in a link.
    if not outer_link.get_text(strip=True):
        picture.insert_before(alt or "Picture")
    link.string = "Picture"
    outer_link.insert_after(" (", link, ")")
    picture.decompose()


# Code ------------------------------------------------------------------------------------------------------------------

CODE_LANGUAGE_PATTERN = re.compile(
    r"^(?:language|lang|highlight-source|highlight|brush:?)[-: ]?([a-z][a-z0-9+#]*)$", re.I)


def code_language(node):
    """The language named by a highlighter's class on the block, its <code> or its wrappers."""
    for tag in [node, *node.find_all("code", limit=1), *list(node.parents)[:2]]:
        class_names = tag.get("class") or []
        joined_pairs = map("".join, zip(class_names, class_names[1:]))  # "brush: js" is one name in two words
        for name in [*class_names, *joined_pairs, "lang-" + str(tag.get("data-lang", ""))]:
            match = CODE_LANGUAGE_PATTERN.match(name)
            if match and match[1].lower() not in {"default", "none", "text", "plaintext", "source"}:
                return match[1].lower()
    return ""


def join_adjacent_code(soup):
    """Code right behind code would share its backticks, and the tags it shows would become live HTML."""
    code_tags = ["code", "kbd", "samp"]
    if len(soup(code_tags)) < 2:
        return
    marked_tags = {
        "a", "b", "strong", "i", "em", "u", "s", "del", "strike", "sub", "sup", "td", "th", *BLOCK_TAGS}

    def marked_parents(node):
        """The ids of the parents that leave a mark in the Markdown."""
        return [id(parent) for parent in node.parents
                if parent.name in marked_tags and (parent.name != "a" or parent.get("href"))]

    previous_text = None
    for node in list(soup.descendants):
        if isinstance(node, NavigableString):
            previous_text = node if node else previous_text
        elif node.name in {"br", "img", "input"}:
            previous_text = None
        elif node.name in code_tags and previous_text is not None and node.find_parent(code_tags) is None:
            previous_code = previous_text.find_parent(code_tags)
            if previous_code is not None and marked_parents(previous_code) == marked_parents(node):
                previous_code.extend(list(node.contents))
                node.extract()


def protect_code(soup, preserved):
    """Hold code as it is, with its links and pictures behind it; whether pictures were left out."""
    _prepare_inline_code(soup)
    left_pictures_out, listed_addresses = False, set()
    # A <pre> in a table stays in its protected HTML; one in another <pre> is part of its text.
    for node in [node for node in soup("pre") if node.find_parent(["table", "pre"]) is None]:
        _write_layout_as_text(node)
        text = node.get_text()
        label_by_address = _find_code_links(node, text, listed_addresses)
        if label_by_address:
            listed_addresses.update(label_by_address)
            node.insert_after(_build_link_list(soup, label_by_address))
        pictures = node("img")
        kept_pictures = _choose_code_pictures(pictures)
        if len(kept_pictures) < len(pictures):
            left_pictures_out = True
        for picture in reversed(kept_pictures):
            node.insert_after(picture.extract())
        # HTML ignores a line break directly after <pre>.
        replace_with_token(node, code_fence(re.sub(r"^\r?\n", "", text), code_language(node)), preserved)
    return left_pictures_out


def _prepare_inline_code(soup):
    """Make code with several lines a block, and leave only text on one line in all other code."""
    for node in soup(["code", "kbd", "samp"]):
        if node.find_parent("pre") is not None:
            continue
        has_lines = node.name == "code" and node.find(["br"] + BLOCK_TAGS) or node.find("pre")
        if has_lines and node.find_parent(HEADING_TAGS + ["a", "table"]) is None:
            node.name = "pre"  # an inline code span would break
            continue
        for block in node(["br", "caption", "tr", "td", "th"] + BLOCK_TAGS):
            block.insert_after(" ")
            block.unwrap()
        for text in node.find_all(string=re.compile(r"[^\S ]|  ")):  # a line that starts with "# " would end the code
            text.replace_with(re.sub(r"\s+", " ", text))


def _write_layout_as_text(code_block):
    """Write the line breaks, cells and blocks inside a <pre> as newlines and tabs."""
    for line_break in code_block("br"):
        line_break.replace_with("\n")
    for cell in code_block(["td", "th"]):
        cell.insert_after("\t")
    for block in code_block(BLOCK_TAGS + ["tr"]):
        if not block.get_text().endswith("\n"):
            block.append("\n")


def _find_code_links(code_block, text, listed_addresses):
    """The text of each link in code by its address, without those that the code shows or an earlier list has."""
    label_by_address = {}
    for link in code_block("a"):  # code cannot hold them
        address = str(link.get("href", ""))
        if url_scheme(address) in SAFE_SCHEMES and address not in listed_addresses \
                and address.partition(":")[2].strip("/") not in text:
            label_by_address.setdefault(address, " ".join(link.get_text().split()) or address)
    return label_by_address


def _build_link_list(soup, label_by_address):
    """A bullet list of links."""
    link_list = soup.new_tag("ul")
    for address, label in label_by_address.items():
        link = soup.new_tag("a", href=address)
        link.string = label
        link_list.append(soup.new_tag("li"))
        link_list.contents[-1].append(link)
    return link_list


def _choose_code_pictures(pictures):
    """The pictures of a code block that say something."""
    if len({picture.get("src") for picture in pictures}) < len(pictures):  # the icons of a list of files
        return []
    named_pictures = [picture for picture in pictures if picture.get("alt") or picture.get("title")]
    if len(pictures) > len(named_pictures) + 3:  # rulers and bars between the letters
        return named_pictures
    return pictures


# Tables ----------------------------------------------------------------------------------------------------------------

def is_merged_cell(cell):
    """Whether a cell covers more than one column or row."""
    return any(str(cell.get(name, "")).strip().isdigit() and int(cell[name]) > 1 for name in ("colspan", "rowspan"))


def unwrap_layout_tables(soup):
    """Old pages and e-mails place text with tables; keep that text in order without the grid.

    Returns whether there were such tables.
    """
    layout_table_ids = set()
    for table in soup("table"):
        if table.find_parent("table") is not None:
            continue  # part of a data table
        nodes = [node for node in table.find_all(True) if node.find_parent("table") is table]
        is_in_layout = any(id(parent) in layout_table_ids for parent in table.parents)
        if not _is_layout_table(table, nodes, is_in_layout):
            continue
        layout_table_ids.add(id(table))
        for node in nodes:
            if node.name in {"td", "th"}:
                if not node.get_text(strip=True) and node.find("img") is None:
                    node.clear()
                node.name = "div" if node.find(BLOCK_TAGS) else "span"
                node.insert_after(" ")
            elif node.name in {"tr", "thead", "tbody", "tfoot", "caption", "colgroup"}:
                node.name = "div"
        table.name = "div"
    return bool(layout_table_ids)


def _is_layout_table(table, nodes, is_in_layout):
    """Whether a table only places its content on the page.

    ``nodes`` are the elements of the table without those of tables inside it; ``is_in_layout`` tells whether another
    layout table holds it.
    """
    if str(table.get("role", "")).lower() in {"presentation", "none"}:
        return True
    is_data = table.get("role") == "table" or any(node.name in {"th", "caption", "thead"} for node in nodes)
    if is_data:
        return False
    cells = [node for node in nodes if node.name in {"td", "th"}]
    row_count = sum(node.name == "tr" for node in nodes)
    has_merged_cells = any(map(is_merged_cell, cells))
    if table.find("table") is not None or is_in_layout and (row_count == 1 or has_merged_cells):
        return True
    has_only_code = bool(cells) and all(cell.find("pre") for cell in cells)
    return not has_merged_cells and (len(cells) == 1 or has_only_code)


def tidy_table(soup, table):
    """Shape a table without merged cells for the writer: one header row, equal rows, one line per cell."""
    header_row_ids = {id(row) for group in table("thead") for row in group("tr")}
    for footer in table("tfoot"):
        table.append(footer.extract())
    for node in table(["thead", "tbody", "tfoot", "colgroup", "col"]):
        node.unwrap()
    for cell in table(["td", "th"]):
        if cell.parent.name != "tr":
            cell.wrap(soup.new_tag("tr"))
    for row in table("tr"):
        if row.find(["td", "th"]) is None:
            row.unwrap()
    rows = table("tr")
    _move_texts_out_of_table(table)
    column_count = max((len(row(["td", "th"])) for row in rows), default=0)
    positions_by_list = {}
    for row in rows:
        progress.still_working()
        cells = row(["td", "th"])
        if row is rows[0] and id(row) in header_row_ids:
            for cell in cells:
                cell.name = "th"
        for _ in range(column_count - len(cells)):
            row.append(soup.new_tag(cells[-1].name))
        for block in [block for cell in cells for block in cell(BLOCK_TAGS)]:
            if block.name == "li":
                is_numbered = block.parent.name == "ol"
                label = item_label(block, positions_by_list).removeprefix("- ") + " " if is_numbered else "- "
                block.insert(0, label)
            block.insert_before(soup.new_tag("br"))
            block.insert_after(soup.new_tag("br"))
        for block in row(BLOCK_TAGS):
            block.unwrap()


def _move_texts_out_of_table(table):
    """Put the caption and stray text before the table, and drop the line breaks between rows."""
    for node in reversed(list(table.children)):  # from the end, or each one would move all that follow
        if node.name is None and not node.strip():
            node.extract()
    for node in list(table.children):
        if node.name != "tr":
            if node.name == "caption":
                node.name = "p"
            table.insert_before(node.extract())


# Attributes that an HTML table in the Markdown keeps; an ordered list in it also keeps its "type".
_TABLE_ATTRIBUTES = {"colspan", "rowspan", "href", "src", "alt", "start"}


def _table_as_html(table):
    """The HTML of a table that Markdown cannot hold, without layout and without empty lines."""
    for node in [table, *table.find_all(True)]:
        node.attrs = {name: value for name, value in node.attrs.items()
                      if name in _TABLE_ATTRIBUTES or name == "type" and node.name == "ol"}
    for node in table(["span", "font"]):
        node.unwrap()
    for row in table("tr"):
        row.insert_after("\n")
    table_html = re.sub(r"<p></p>(?=\s*</)", "", re.sub(r"\r\n?", "\n", str(table)))
    # An empty line would end the HTML block, and what follows would be read as Markdown.
    return re.sub(r"\n(?=[ \t]*\n)", "&#10;", table_html)


# Steps of HtmlConverter ------------------------------------------------------------------------------------------------

_DIGEST_LENGTH = 64  # of SHA-256, in hexadecimal digits


def insert_pictures(markdown, marker, address_by_token, max_size):
    """Put the data of the pictures in place of their tokens, each of which is the marker and the digest of a picture.

    A picture that stands in several places is written once, as a reference definition at the end.
    """
    first, *parts = markdown.split(marker)  # every part starts with a digest
    use_counts = Counter(part[:_DIGEST_LENGTH] for before, part in zip([first, *parts], parts)
                         if before.endswith("](") and part[_DIGEST_LENGTH:_DIGEST_LENGTH + 1] == ")")
    # Names that the text of the page may hold already; viewers ignore case and spaces.
    used_names = markdown.upper()
    if "HYBRID-MEDIA-" not in used_names:
        used_names = ""
    output, size, name_by_digest = [first], len(markdown), {}
    for part in parts:
        digest, rest = part[:_DIGEST_LENGTH], part[_DIGEST_LENGTH:]
        address = address_by_token[marker + digest]
        is_reference = use_counts[digest] > 1 and output[-1].endswith("](") and rest[:1] == ")"
        is_written_already = is_reference and digest in name_by_digest
        if is_reference:
            if not is_written_already:
                name = "hybrid-media-" + digest
                while name.upper() in used_names:
                    name += "-image"
                name_by_digest[digest] = name
            output[-1] = output[-1][:-1]  # "![alt](address)" becomes "![alt][name]"
            output += "[", name_by_digest[digest], "]", rest[1:]
        else:
            output += address, rest
        if not is_written_already:
            size += len(address)
        if size > max_size:
            raise UnsupportedSource(TOO_LARGE_MESSAGE)
    definitions = [f"[{name}]: {address_by_token[marker + digest]}" for digest, name in name_by_digest.items()]
    return "\n\n".join(["".join(output), *definitions])


def _take_title(soup):
    """The title of the page, which is taken out: outside <head> the writer would print it as body text."""
    title = next((node for node in soup("title") if node.find_parent("svg") is None), None)
    if title is None:
        return ""
    text = " ".join(title.get_text().split())
    title.decompose()
    return text


def _simplify_texts(soup):
    """Remove comments, and make the texts of ruby and CDATA ordinary ones; get_text() would skip them."""
    special_types = (PreformattedString, RubyTextString, RubyParenthesisString)
    parent_by_id = {}  # of the removed comments
    for text in soup.find_all(string=lambda text: isinstance(text, special_types)):
        is_comment = isinstance(text, PreformattedString) and not isinstance(text, CData)  # or Word's "<![if ...]>"
        if is_comment:
            parent_by_id[id(text.parent)] = text.parent
            text.extract()
        else:
            text.replace_with(NavigableString(text))
    for parent in parent_by_id.values():  # one text again: the writer trims what stands beside a second one
        for is_plain_text, nodes in groupby(list(parent.contents), key=lambda child: type(child) is NavigableString):
            nodes = list(nodes)
            if is_plain_text and len(nodes) > 1:
                nodes[0].replace_with("".join(nodes))
                for text in nodes[1:]:
                    text.extract()


def _find_picture_addresses(soup):
    """Give pictures that a script would load later their address, and clean the descriptions of all pictures."""
    for picture in soup.find_all("img"):
        if picture.get("alt"):
            picture["alt"] = description_without_path(picture["alt"])
        # Taken out of the tag: the writer would use a data-src that sanitize_html never checked.
        later_addresses = [picture.attrs.pop(name, "") for name in ("data-src", "data-lazy-src", "data-original")]
        address = next(filter(None, later_addresses), "")
        if not address and not picture.get("src"):
            address = str(picture.get("srcset") or "").strip().split(" ")[0]
        if address and str(picture.get("src", "data:")).startswith("data:"):
            picture["src"] = address  # src only holds a placeholder until script loads the picture


def _remove_hidden(soup):
    """Remove elements that the page hides; whether there were any."""
    hidden_nodes = [node for node in soup.find_all(True)
                    if node.has_attr("hidden") or HIDDEN_STYLE_PATTERN.search(str(node.get("style", "")))]
    for node in hidden_nodes:
        if not node.decomposed:
            node.decompose()
    return bool(hidden_nodes)


def _first_heading(soup):
    """The text of the first <h1>, or None without one."""
    heading = next((node for node in soup("h1") if node.find_parent("pre") is None), None)
    return None if heading is None else " ".join(TOKEN_PATTERN.sub("", heading.get_text()).split())


def _remove_permalinks(soup):
    """Remove the signs behind headings that only link to the heading itself; whether there were any."""
    permalinks = [link for link in soup.find_all("a", href=re.compile("^#"))
                  if link.get_text(strip=True) in {"¶", "#", "§", "\u200b"}
                  and link.find_parent(HEADING_TAGS + ["dt", "caption", "figcaption"])]
    for link in permalinks:
        link.decompose()
    return bool(permalinks)


def _check_links(soup, warnings):
    """Turn links with an unsafe address into text, and warn of those that lead to files beside the page."""
    for link in soup.find_all("a", href=True):
        address = str(link["href"])
        scheme = url_scheme(address)
        if scheme and scheme not in {"https", "http", "mailto"}:
            del link["href"]
            warnings.append("Unsupported link scheme removed.")
        elif not scheme and not address.startswith("#"):
            warnings.append("Some links lead to files beside the original page. They work only where those files are.")


def _find_picture_file(folder, path_in_page):
    """The file of a picture, or None when it is missing, outside the folder of the page or of an unsupported kind."""
    # Compared as text first: only asking for a path such as \\server\share signs in to that server.
    path = Path(normpath(folder / unquote(path_in_page)))
    if not path.is_relative_to(folder) or path.suffix.lower() not in MIME_TYPES:
        return None
    path = path.resolve()
    return path if path.is_relative_to(folder) and path.is_file() else None


def _write_markdown(soup, warnings):
    """The Markdown of a soup that holds only what the writer knows; finished code and tables are still tokens in it."""
    try:
        markdown = MarkdownWriter(keep_data_uris=True, bullets="-").convert_soup(soup)
    except RecursionError:
        markdown = soup.get_text("\n", strip=True)
        warnings.append("The page nests too deeply; its text was kept without headings, lists or tables.")
    markdown = re.sub(r"(?<=[^\s|]) {2,}(?=\S)", " ", markdown)
    return re.sub(r"\n(?:[ \t]*\n){2,}", "\n\n", markdown).strip()


# Blocks that the writer does not know; it starts a new line only for names it knows.
_UNKNOWN_BLOCK_TAGS = [
    "center", "address", "fieldset", "main", "header", "footer", "nav", "aside", "figure", "figcaption", "details",
    "summary", "legend", "dialog", "hgroup", "optgroup", "marquee"]


class HtmlConverter:
    """Converts one HTML page, or a page that another reader wrote in parts with PART_SEPARATOR between them."""

    def __init__(self, options):
        self.options = options

    def convert(self, source: Path):
        data = source.read_bytes()
        declared = declared_encoding(data, META_CHARSET_PATTERN) or declared_encoding(data, XML_ENCODING_PATTERN)
        text, decode_warning = decode_text(data, self.options.encoding, declared)
        warnings = [decode_warning] if decode_warning else []
        self._picture_bytes = 0
        self._picture_by_path = {}  # (token, data URI)
        self._picture_marker = "HYBRIDPICTURE" + uuid4().hex  # a page must not know the name of its picture
        parts = replace_custom_entities(text).split(PART_SEPARATOR)
        del data, text
        sections, title, heading = [], "", None
        for index, part in enumerate(parts):
            parts[index] = ""  # the memory of a long book
            with progress.inside_embedded_file():
                is_office_page = OFFICE_PAGE_PATTERN.search(part) is not None
                soup = BrowserLikeSoup(escape_unclosed_markup(part), "html.parser")
                if soup.is_too_deep:
                    warnings.append("The page nests too deeply; its innermost parts were written side by side.")
                if ":math" in part or ":svg" in part:
                    remove_tag_prefixes(soup)
                if index == 0:
                    title = _take_title(soup)
                markdown, first_heading = self._convert_part(soup, source, warnings, is_office_page)
            heading = first_heading if heading is None else heading
            if markdown:
                sections.append(markdown)
            if len(parts) > 1:  # the reader that wrote the parts counted them once already
                progress.report(len(parts) + index + 1, 2 * len(parts))
        if title and (not heading or heading not in title):
            sections.insert(0, f"# {escape_inline_text(title)}")
        markdown = insert_pictures("\n\n".join(sections), self._picture_marker, dict(self._picture_by_path.values()),
                                   self.options.max_output_bytes)
        return ConversionResult(source, source.suffix[1:], markdown, tuple(dict.fromkeys(warnings)))

    def _convert_part(self, soup, source, warnings, is_office_page):
        """The Markdown of a page, or of one part of it, and its first <h1> (None without one)."""
        preserved = {}
        expand_embedded_pages(soup)
        _simplify_texts(soup)
        if is_office_page:
            from .office_html_cleanup import tidy_office_page
            warnings.extend(tidy_office_page(soup, preserved, self.options))
        insert_style_sheet_texts(soup)
        convert_object_pictures(soup)
        write_labels(soup)
        _find_picture_addresses(soup)
        protect_math(soup, preserved)
        self._remove_unsafe_and_hidden(soup, warnings)
        heading = _first_heading(soup)
        progress.still_working()
        tidy_text(soup)
        progress.still_working()
        if _remove_permalinks(soup):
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
        if link_remote_media(soup):
            warnings.append(REMOTE_PICTURE_WARNING)
        progress.still_working()
        self._embed_pictures(soup, source.resolve().parent, warnings)
        _check_links(soup, warnings)
        for node in soup(_UNKNOWN_BLOCK_TAGS):
            node.name = "div"
        self._prepare_tables(soup, preserved, warnings)
        progress.still_working()
        join_adjacent_code(soup)
        escape_markdown_syntax(soup)
        escape_targets(soup)
        progress.still_working()
        escape_line_starts(soup)
        return restore_preserved(_write_markdown(soup, warnings), preserved), heading

    def _remove_unsafe_and_hidden(self, soup, warnings):
        """Leave out scripts, embedded content and hidden parts, and warn of what a reader would miss."""
        if soup("frameset"):
            warnings.append("This page shows other pages in frames, and they are not part of this file. "
                            "Convert those pages, or save it again as a web archive in one file (.mht).")
        if sanitize_html(soup):
            warnings.append("Embedded content of this page (frames, drawings, plug-ins) was left out. "
                            "Compare with the original page.")
        if not self.options.include_hidden and _remove_hidden(soup):
            warnings.append("Hidden parts of the page were left out.")

    def _embed_pictures(self, soup, folder, warnings):
        """Put tokens in place of the addresses of pictures beside the page, and keep pictures that stand in the page."""
        for picture in soup.find_all("img"):
            address = str(picture.get("src", ""))
            if not address:
                move_title_to_alt_text(picture)
                picture.replace_with(f"[Picture not included: {picture['alt']}]" if picture.get("alt") else "")
                continue
            address_parts = urlsplit(address)
            if address_parts.scheme:
                warnings.append("External or inline HTML image was not fetched or repackaged.")
                data_uri = clean_data_uri(address) if address_parts.scheme == "data" else ""
                move_title_to_alt_text(picture)
                if data_uri:
                    picture["src"] = data_uri
                else:
                    picture.replace_with(f"[Picture not included: {picture.get('alt') or 'no description'}]")
                continue
            path = _find_picture_file(folder, address_parts.path)
            if path is None:
                warnings.append("A picture of this page was not found beside it, or its kind is not supported.")
                continue
            picture["src"] = self._picture_token(path)
            move_title_to_alt_text(picture)

    def _picture_token(self, path):
        """The token for a picture file, which is read only once; refuses pictures that are too large together."""
        if path not in self._picture_by_path:
            self._picture_bytes += path.stat().st_size
            base64_size = (self._picture_bytes * 4 + 2) // 3
            if self._picture_bytes > self.options.max_uncompressed_bytes or base64_size > self.options.max_output_bytes:
                raise UnsupportedSource(TOO_LARGE_MESSAGE)
            data_uri = encode_image_data_uri(path)
            token = self._picture_marker + sha256(data_uri.encode()).hexdigest()
            self._picture_by_path[path] = token, data_uri
        return self._picture_by_path[path][0]

    def _prepare_tables(self, soup, preserved, warnings):
        """Shape tables for the writer; those that Markdown cannot hold become finished HTML."""
        for table in [table for table in soup("table") if table.find_parent("table") is None]:
            cells, rows = table(["td", "th"]), table("tr")
            column_count = max((len(row(["td", "th"])) for row in rows), default=0)
            # One long row would make every other row as wide.
            is_uneven = len(rows) * column_count > max(self.options.max_cells, 2 * len(cells))
            if is_uneven or table.find("table") or table.find("pre") or any(map(is_merged_cell, cells)):
                replace_with_token(table, _table_as_html(table), preserved)
                warnings.append("A table with merged cells or a table inside was written as an HTML table.")
            else:
                tidy_table(soup, table)
