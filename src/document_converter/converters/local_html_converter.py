"""Semantic HTML conversion with local assets and untouched pre blocks."""
import html
from pathlib import Path
from urllib.parse import quote, unquote, urlparse, urlsplit
import re
from uuid import uuid4

from bs4 import BeautifulSoup, NavigableString
from bs4.element import CData, PreformattedString, RubyParenthesisString, RubyTextString
from markdownify import MarkdownConverter, chomp

from . import soup_speed  # noqa: F401 -- quicker searches for every converter that uses a soup
from ..core.encoding import declared_encoding, decode_text
from ..core.models import ConversionResult
from ..core.serialization import TAG_LIKE, escape_inline, escape_tags, fenced
from ..embedded_media.converter import MIME_TYPES, encode_image_data_uri


META_CHARSET = re.compile(rb"<meta[^>]+charset\s*=\s*[\"']?\s*([A-Za-z0-9_.:-]+)", re.I)
HIDDEN_STYLE = re.compile(r"display\s*:\s*none|visibility\s*:\s*hidden", re.I)
HEADINGS = ["h1", "h2", "h3", "h4", "h5", "h6"]
BLOCKS = HEADINGS + [
    "p", "div", "section", "article", "header", "footer", "main", "nav", "aside", "address", "figure", "figcaption",
    "blockquote", "ul", "ol", "li", "dl", "dt", "dd", "table", "pre", "hr", "form", "fieldset", "details", "summary",
    "center"]
# HTML lets authors omit these end tags: the new tag closes an open tag of the first
# set, unless a container of the second set was opened in between.
_ITEM, _TERM = ({"li"}, {"ul", "ol", "menu", "table"}), ({"dt", "dd"}, {"dl", "table"})
_CELL, _ROWS = ({"td", "th"}, {"table"}), ({"thead", "tbody", "tfoot"}, {"table"})
OMITTED_END = {"li": _ITEM, "dt": _TERM, "dd": _TERM, "td": _CELL, "th": _CELL, "tr": ({"tr"}, {"table"}),
               "thead": _ROWS, "tbody": _ROWS, "tfoot": _ROWS, "option": ({"option"}, {"select"})}


class HtmlSoup(BeautifulSoup):
    """html.parser nests <li>a<li>b; end the first item as browsers do."""

    def handle_starttag(self, name, *args, **kwargs):
        if name in BLOCKS and self.currentTag.name == "p":
            self.handle_endtag("p")
        closes, containers = OMITTED_END.get(name, ((), ()))
        for tag in reversed(self.tagStack if closes else ()):
            if tag.name in closes:
                self.handle_endtag(tag.name)
                break
            if tag.name in containers:
                break
        return super().handle_starttag(name, *args, **kwargs)


def url_scheme(address):
    try:
        return urlsplit(address.strip()).scheme.lower()
    except ValueError:
        return "invalid"  # e.g. "http://[x"


class OfficeWriter(MarkdownConverter):
    """Link, picture and checkbox rules adapted from Microsoft MarkItDown 0.1.9 (MIT, (c) Microsoft Corporation)."""

    class Options:
        heading_style = "atx"
        keep_data_uris = False

    def convert_a(self, el, text, parent_tags):
        prefix, suffix, text = chomp(text)
        if not text or el.find_parent("pre") is not None:
            return text
        href, title = el.get("href"), el.get("title")
        if href:
            scheme = url_scheme(href)
            if scheme and scheme not in {"http", "https", "file"}:
                return f"{prefix}{text}{suffix}"
            address = urlparse(href)
            # Escape what Markdown would trip over; existing %HH stays as it is.
            parts = re.split(r"(%[0-9A-Fa-f]{2})", address.path)
            href = address._replace(path="".join(
                part if index % 2 else quote(part) for index, part in enumerate(parts))).geturl()
        if self.options["autolinks"] and text.replace(r"\_", "_") == href and not title:
            return f"<{href}>"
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


class MarkdownWriter(OfficeWriter):
    def convert_a(self, el, text, parent_tags):
        # <a href="script">script</a> must not become the autolink "<script>".
        self.options["autolinks"] = url_scheme(el.get("href", "")) != ""
        return super().convert_a(el, text, parent_tags)

    def convert_br(self, el, text, parent_tags):
        return "<br>" if parent_tags & {"td", "th"} else super().convert_br(el, text, parent_tags)

    def convert_td(self, el, text, parent_tags):
        # "\<br>" is text of the page, not a line break.
        text = re.sub(r"\s*(?<!\\)<br>(?:\s|<br>)*", "<br>", text.replace("\n", " ")).strip()
        text = re.sub(r"^<br>|(?<!\\)<br>$", "", text)
        # An odd number of backslashes keeps the pipe inside the cell, in code spans too.
        return " " + re.sub(r"(\\*)\|", lambda match: match[1] + "\\" * (1 + len(match[1]) % 2) + "|", text) + " |"

    convert_th = convert_td


TOKEN = re.compile(r"PRESERVED(?:SCRIPT)?[0-9A-F]{32}")


def protect(node, value, preserved, inline=False):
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
    markdown = re.sub(r" *(PRESERVED[0-9A-F]{32}) *", r"\n\n\1\n\n", markdown)
    return TOKEN.sub(nested, markdown)


def protect_scripts(soup, preserved):
    """Keep superscript/subscript; the Markdown writer would flatten x² to x2."""
    for node in soup.find_all(["sup", "sub"]):
        if node.find_parent(["pre", "sup", "sub"]) is not None or node.find(["a", "img", "br", "sup", "sub"] + BLOCKS):
            continue
        # Viewers read Markdown inside <sup>, so link, code and table characters must stay text there.
        text = re.sub(r"\](?=[(:])|[`|]", lambda match: f"&#{ord(match[0])};", html.escape(node.get_text(), quote=False))
        protect(node, f"<{node.name}>{text}</{node.name}>" if text.strip() else text, preserved, inline=True)


MATH_SIGNS = {"mfrac": "/", "msup": "^", "msub": "_", "msubsup": "_^"}


def math_text(node):
    """MathML without TeX source as one readable line: 1/2 must not become 12."""
    if isinstance(node, NavigableString):
        return " ".join(node.split())
    parts = [math_text(child) for child in node.children if child.name not in {"annotation", "annotation-xml"}]
    parts = [part for part in parts if part]
    signs = MATH_SIGNS.get(node.name, "")
    if signs and len(parts) == len(signs) + 1:
        return "".join(sign + (part if part.isalnum() else f"({part})") for sign, part in zip(["", *signs], parts))
    text = {"mtable": "; ", "mtr": ", "}.get(node.name, "").join(parts)
    return f"√({text})" if node.name == "msqrt" else f" {text} " if node.name == "mtext" else text


def protect_math(soup, preserved):
    """Write each formula once, as $TeX$; pages repeat it as MathML, styled HTML or a picture."""
    def protect_tex(node, tex, display=False):
        tex = re.sub(r"^\{\\displaystyle\s(.*)\}$", r"\1", " ".join(tex.split())).strip()
        # The same formula without the characters that would open a tag, a link or a table cell.
        tex = tex.replace("](", "] (").replace(r"\|", r"\Vert ").replace("|", r"\vert ")
        tex = TAG_LIKE.sub(r"\\lt ", tex)
        protect(node, f"$${tex}$$" if display else f"${tex}$", preserved, inline=True)

    sources = set()
    for node in soup("math"):
        source = node.find("annotation", encoding="application/x-tex")
        if source is None or not source.get_text().strip():
            node.replace_with(math_text(node))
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
INERT_WRAPPERS = ["svg", "math", "form", "button", "select", "option", "textarea"]
URL_ATTRIBUTES = {"href", "src", "xlink:href", "poster", "background", "cite"}
SAFE_SCHEMES = {"http", "https", "mailto"}


def sanitize_html(soup):
    """Drop markup that would run script when preserved HTML reaches a Markdown viewer."""
    for node in soup(ACTIVE_TAGS):
        node.decompose()
    for node in soup("input"):
        kind = str(node.get("type", "text")).lower()
        value = str(node.get("value", "")).strip()
        if kind in {"checkbox", "radio"}:
            node.replace_with(" ☑ " if node.has_attr("checked") else " ☐ ")
        elif value and kind not in {"hidden", "password"}:  # never copy secrets out of a form
            node.replace_with(f" {value} ")
        else:
            node.decompose()
    for node in soup(INERT_WRAPPERS):
        node.insert_after(" ")  # form controls render as separate boxes, not glued text
        node.unwrap()
    for node in soup.find_all(True):
        for name in list(node.attrs):
            value = str(node.attrs[name]).strip()
            scheme = url_scheme(value) if name.lower() in URL_ATTRIBUTES else ""
            if (name.lower().startswith("on") or name.lower() in {"action", "formaction", "srcdoc"}
                    or (scheme and scheme not in SAFE_SCHEMES
                        and not (scheme == "data" and value.lower().startswith("data:image/")))):
                del node.attrs[name]
            elif name in {"href", "src"} and value.startswith("//"):
                node.attrs[name] = "https:" + value  # "//host/a.png" means nothing outside a web page


def escape_tag_text(soup):
    """Keep document text such as "<img onerror=...>" literal instead of raw Markdown HTML."""
    for text in soup.find_all(string=TAG_LIKE):
        if not isinstance(text, PreformattedString) and text.find_parent(["pre", "code", "kbd", "samp"]) is None:
            text.replace_with(escape_tags(text))
    for node in soup.find_all("img", alt=TAG_LIKE):
        node["alt"] = escape_tags(node["alt"])  # alt becomes Markdown image text


# Paragraph text that Markdown would read as a heading, quote or rule.
LINE_START = re.compile(r"^(\s*)(#{1,6}(?=\s|$)|>|(?:=+|-+)(?=\s*$))")


def escape_line_starts(soup):
    for text in soup.find_all(string=LINE_START):
        before = text.previous_sibling
        if text.parent.name in {"p", "li", "div", "blockquote"} and (before is None or before.name == "br") \
                and text.find_parent("table") is None:
            text.replace_with(LINE_START.sub(r"\1\\\2", text))


def escape_markdown_text(soup):
    """Keep text such as "[x](javascript:...)" or a lone backtick literal, and targets and titles on one line."""
    for text in soup.find_all(string=re.compile(r"\][(:]|[`\\]|~~~")):
        if text.find_parent(["pre", "code", "kbd", "samp"]) is None:
            literal = re.sub(r"\\(?=[!-/:-@\[-`{-~]|$)", r"\\\\", text)  # C:\temp needs no escape
            text.replace_with(re.sub(r"\](?=[(:])|`|~~~", r"\\\g<0>", literal))
    for node in soup.find_all(["a", "img"]):
        for name in {"href", "src"} & node.attrs.keys():
            address = re.sub(r"[\s<>]", lambda match: quote(match[0]), node[name].strip())
            if address.count("(") != address.count(")"):
                address = address.replace("(", "%28").replace(")", "%29")
            node[name] = address
        if node.get("title"):
            node["title"] = escape_tags(" ".join(node["title"].split()).replace("\\", "\\\\"))
        if node.name == "img":
            node["alt"] = re.sub(r"[\\\[\]`]", r"\\\g<0>", " ".join(node.get("alt", "").split()))


def tidy_text(soup):
    """Collapse source line breaks to spaces, as browsers do.

    The writer drops other whitespace at the edge of <b> or <a>, which glues words,
    and a wrapped source line starting with "1." or "#" would become a list or heading.
    """
    for text in soup.find_all(string=re.compile(r"[\t\n\f\r\xa0]|  ")):
        if text.find_parent("pre") is not None:
            continue
        tidy = re.sub(r"^[ \xa0]+|[ \xa0]+$", " ", re.sub(r"[ \t\n\f\r]+", " ", text))
        text.replace_with(tidy.lstrip(" ") if getattr(text.previous_sibling, "name", None) == "br" else tidy)
    for node in soup(["a", "b", "strong", "i", "em", "u", "s", "del", "code"]):
        if node.get_text() and not node.get_text(strip=True) and node.find("img") is None:
            node.unwrap()  # the writer drops emphasis around a lone space, space included
    for node in soup("rt"):
        if node.parent.find("rp") is None:  # browsers put the reading above the word
            node.insert(0, "(")
            node.append(")")


def tidy_lists(soup):
    """Repair lists nested directly in lists, and write definition lists as bold terms with bullets."""
    for node in soup.select("ul > ul, ul > ol, ol > ul, ol > ol"):
        item = node.find_previous_sibling("li")
        if item is None:
            node.wrap(soup.new_tag("li"))
        else:
            item.append(node.extract())
    for node in soup("dt"):
        node.name = "p"
        if node.get_text(strip=True) and node.find(BLOCKS + ["b", "strong"]) is None:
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
        if link.find(BLOCKS) is None:
            continue
        holder = next((node for node in link(HEADINGS) if node.get_text(strip=True)), None)
        if holder is None and link.find(["ul", "ol", "table", "pre", "blockquote"]) is None:
            for node in link(BLOCKS):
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


def protect_code(soup, preserved):
    for node in soup(["code", "kbd", "samp"]):
        if node.find(["br"] + BLOCKS) is None or node.find_parent("pre") is not None:
            continue
        if node.name == "code" and node.find_parent(HEADINGS + ["a", "table"]) is None:
            node.name = "pre"  # several lines of code; an inline code span would break
        else:
            for block in node(["br"] + BLOCKS):
                block.insert_after(" ")
                block.unwrap()
    for node in soup("pre"):
        if node.find_parent("table") is not None:
            continue  # Keep semantic <pre> inside its protected HTML table.
        for line in node("br"):
            line.replace_with("\n")
        for block in node(BLOCKS):
            if not block.get_text().endswith("\n"):
                block.append("\n")
        text = node.get_text()
        # HTML ignores a line break directly after <pre>.
        protect(node, fenced(re.sub(r"^\r?\n", "", text), code_language(node)), preserved)


def spans(cell):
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
        plain = not any(map(spans, cells))
        if not (str(table.get("role", "")).lower() in {"presentation", "none"} or not data and (
                table.find("table") is not None or plain and len(cells) == 1 or nested and (len(rows) == 1 or not plain)
                or plain and cells and all(cell.find("pre") for cell in cells))):
            continue
        layouts.add(id(table))
        for node in own:
            if node.name in {"td", "th"}:
                if not node.get_text(strip=True) and node.find("img") is None:
                    node.clear()
                node.name = "div" if node.find(BLOCKS) else "span"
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
    rows = table("tr")
    for node in list(table.children):
        if node.name != "tr":  # caption and stray text
            if node.name == "caption":
                node.name = "p"
            table.insert_before(node.extract())
    width = max((len(row(["td", "th"])) for row in rows), default=0)
    for row in rows:
        cells = row(["td", "th"])
        if row is rows[0] and id(row) in head:
            for cell in cells:
                cell.name = "th"
        for _ in range(width - len(cells)):
            row.append(soup.new_tag(cells[-1].name))
        for node in [node for cell in cells for node in cell(BLOCKS)]:
            if node.name == "li":
                number = len(node.find_previous_siblings("li")) + 1
                node.insert(0, f"{number}. " if node.parent.name == "ol" else "- ")
            node.insert_before(soup.new_tag("br"))
            node.insert_after(soup.new_tag("br"))
        for node in row(BLOCKS):
            node.unwrap()


class LocalHtmlConverter:
    def __init__(self, options):
        self.options = options

    def convert(self, source: Path):
        data = source.read_bytes()
        text, decode_warning = decode_text(data, self.options.encoding, declared_encoding(data, META_CHARSET))
        soup = HtmlSoup(text, "html.parser")
        title = " ".join(soup.title.get_text().split()) if soup.title else ""
        if soup.title:
            soup.title.decompose()  # outside <head> the writer would print it as body text
        warnings, preserved = [], {}
        if decode_warning:
            warnings.append(decode_warning)
        special = (PreformattedString, RubyTextString, RubyParenthesisString)
        for text in soup.find_all(string=lambda text: isinstance(text, special)):
            # Comments and Word's "<![if ...]>" are not text; get_text() would skip the other kinds.
            hidden = isinstance(text, PreformattedString) and not isinstance(text, CData)
            text.replace_with("" if hidden else NavigableString(text))
        for node in soup.find_all("img"):
            # Taken out of the tag: the writer would use a data-src that sanitize_html never checked.
            lazy = [node.attrs.pop(name, "") for name in ("data-src", "data-lazy-src", "data-original")]
            lazy = next(filter(None, lazy), "")
            if lazy and str(node.get("src", "data:")).startswith("data:"):
                node["src"] = lazy  # src only holds a placeholder until script loads the picture
        protect_math(soup, preserved)
        sanitize_html(soup)
        if not self.options.include_hidden:
            hidden = [node for node in soup.find_all(True)
                      if node.has_attr("hidden") or HIDDEN_STYLE.search(str(node.get("style", "")))]
            for node in hidden:
                if not node.decomposed:
                    node.decompose()
            if hidden:
                warnings.append("Hidden HTML elements were skipped.")
        heading = next((" ".join(node.get_text().split()) for node in soup("h1") if node.find_parent("pre") is None), "")
        tidy_text(soup)
        marks = [node for node in soup.find_all("a", href=re.compile("^#"))
                 if node.get_text(strip=True) in {"¶", "#", "§"} and node.find_parent(HEADINGS + ["dt", "caption", "figcaption"])]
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
        protect_scripts(soup, preserved)
        protect_code(soup, preserved)
        total = 0
        root = source.resolve().parent
        for node in soup.find_all("img"):
            address = str(node.get("src", ""))
            if not address and not node.get("alt"):
                node.decompose()
                continue
            parsed = urlsplit(address)
            if parsed.scheme or parsed.netloc:
                warnings.append("External or inline HTML image was not fetched or repackaged.")
                if parsed.scheme not in {"http", "https", "data"}:
                    del node["src"]
                continue
            candidate = (root / unquote(parsed.path)).resolve()
            if not candidate.is_relative_to(root) or not candidate.is_file() or candidate.suffix.lower() not in MIME_TYPES:
                warnings.append("Local HTML image is missing, unsupported, or outside the document folder.")
                continue
            total += candidate.stat().st_size
            if total > self.options.max_uncompressed_bytes or (total * 4 + 2) // 3 > self.options.max_output_bytes:
                raise ValueError("HTML assets exceed media budget")
            node["src"] = encode_image_data_uri(candidate)
        for node in soup.find_all("a", href=True):
            address = str(node["href"])
            scheme = url_scheme(address)
            if scheme and scheme not in {"https", "http", "mailto"}:
                del node["href"]
                warnings.append("Unsupported link scheme removed.")
            elif not scheme and not address.startswith("#"):
                warnings.append("Relative document links require their original companion files.")
        for node in [table for table in soup("table") if table.find_parent("table") is None]:
            if node.find("table") or node.find("pre") or any(map(spans, node(["td", "th"]))):
                for inner in [node, *node.find_all(True)]:
                    inner.attrs = {name: value for name, value in inner.attrs.items()
                                   if name in {"colspan", "rowspan", "href", "src", "alt", "start"}}
                for inner in node(["span", "font"]):
                    inner.unwrap()
                for row in node("tr"):
                    row.insert_after("\n")
                protect(node, str(node), preserved)
                warnings.append("Complex table preserved as HTML to retain cell spans and nesting.")
            else:
                tidy_table(soup, node)
        escape_markdown_text(soup)
        escape_line_starts(soup)
        escape_tag_text(soup)
        try:
            markdown = MarkdownWriter(keep_data_uris=True, bullets="-").convert_soup(soup)
        except RecursionError:
            markdown = soup.get_text("\n", strip=True)
            warnings.append("The page nests too deeply; its text was kept without headings, lists or tables.")
        # Finished code and tables are still behind tokens here.
        markdown = re.sub(r"\n(?:[ \t]*\n){2,}", "\n\n", re.sub(r"(?<=[^\s|]) {2,}(?=\S)", " ", markdown)).strip()
        if title and (not heading or heading not in title):
            markdown = f"# {escape_inline(title)}\n\n" + markdown
        return ConversionResult(source, source.suffix[1:], restore(markdown, preserved), tuple(dict.fromkeys(warnings)))
