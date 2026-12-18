"""Semantic HTML conversion with local assets and untouched pre blocks."""
import html
from pathlib import Path
from urllib.parse import unquote, urlsplit
import re
from uuid import uuid4

from bs4 import BeautifulSoup, NavigableString
from markitdown.converters._html_converter import HtmlConverter

from ..core.encoding import decode_text
from ..core.models import ConversionResult
from ..core.serialization import TAG_LIKE, escape_inline, fenced
from ..embedded_media.converter import MIME_TYPES, encode_image_data_uri


META_CHARSET = re.compile(rb"<meta[^>]+charset\s*=\s*[\"']?\s*([A-Za-z0-9_.:-]+)", re.I)
# WHATWG Encoding: these labels mean windows-1252 in HTML.
WINDOWS_1252_LABELS = {"iso-8859-1", "iso8859-1", "latin1", "l1", "us-ascii", "ascii", "windows-1252", "cp1252"}


def declared_charset(data):
    """Return the <meta> charset when it is a known, non-UTF codec."""
    import codecs
    match = META_CHARSET.search(data[:4096])
    if match is None:
        return None
    label = match.group(1).decode("ascii").lower()
    label = "cp1252" if label in WINDOWS_1252_LABELS else label
    try:
        name = codecs.lookup(label).name
    except LookupError:
        return None
    return None if name.startswith("utf") else name


HIDDEN_STYLE = re.compile(r"display\s*:\s*none|visibility\s*:\s*hidden", re.I)


def protect_scripts(soup, preserved):
    """Keep superscript/subscript; the Markdown writer would flatten x² to x2."""
    for node in soup.find_all(["sup", "sub"]):
        if node.find_parent("pre") is not None or node.find(True) is not None:
            continue
        token = "PRESERVEDSCRIPT" + uuid4().hex.upper()
        preserved[token] = f"<{node.name}>{html.escape(node.get_text(), quote=False)}</{node.name}>"
        node.replace_with(token)


ACTIVE_TAGS = ["script", "style", "iframe", "object", "embed", "frame", "frameset",
               "base", "meta", "link", "template"]
INERT_WRAPPERS = ["svg", "math", "form", "button", "select", "textarea"]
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
            scheme = urlsplit(value).scheme.lower() if name.lower() in URL_ATTRIBUTES else ""
            if (name.lower().startswith("on") or name.lower() in {"action", "formaction", "srcdoc"}
                    or (scheme and scheme not in SAFE_SCHEMES
                        and not (scheme == "data" and value.lower().startswith("data:image/")))):
                del node.attrs[name]


def escape_tag_text(soup):
    """Keep document text such as "<img onerror=...>" literal instead of raw Markdown HTML."""
    for text in soup.find_all(string=TAG_LIKE):
        if type(text) is NavigableString and text.find_parent(["pre", "code"]) is None:
            text.replace_with(TAG_LIKE.sub(r"\\<", text))
    for node in soup.find_all("img", alt=TAG_LIKE):
        node["alt"] = TAG_LIKE.sub(r"\\<", node["alt"])  # alt becomes Markdown image text


class LocalHtmlConverter:
    def __init__(self, options):
        self.options = options

    def convert(self, source: Path):
        data = source.read_bytes()
        text, decode_warning = None, None
        declared = declared_charset(data) if self.options.encoding in {"utf-8-sig", "auto"} else None
        if declared and not data.startswith((b"\xef\xbb\xbf", b"\xff\xfe", b"\xfe\xff")):
            try:
                text = data.decode(declared)
            except UnicodeDecodeError:
                pass
        if text is None:
            text, decode_warning = decode_text(data, self.options.encoding)
        soup = BeautifulSoup(text, "html.parser")
        title = " ".join(soup.title.get_text().split()) if soup.title else ""
        if soup.title:
            soup.title.decompose()  # outside <head> the writer would print it as body text
        warnings, preserved = [], {}
        if decode_warning:
            warnings.append(decode_warning)
        sanitize_html(soup)
        if not self.options.include_hidden:
            hidden = [node for node in soup.find_all(True)
                      if node.has_attr("hidden") or HIDDEN_STYLE.search(str(node.get("style", "")))]
            for node in hidden:
                if not node.decomposed:
                    node.decompose()
            if hidden:
                warnings.append("Hidden HTML elements were skipped.")
        protect_scripts(soup, preserved)
        for node in soup.find_all("pre"):
            if node.find_parent("table") is not None:
                continue  # Keep semantic <pre> inside its protected HTML table.
            token = "PRESERVED" + uuid4().hex.upper()
            preserved[token] = fenced(node.get_text(), "")
            node.replace_with(token)
        total = 0
        root = source.resolve().parent
        for node in soup.find_all("img"):
            address = str(node.get("src", ""))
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
            scheme = urlsplit(address).scheme.lower()
            if scheme and scheme not in {"https", "http", "mailto"}:
                del node["href"]
                warnings.append("Unsupported link scheme removed.")
            elif not scheme and not address.startswith("#"):
                warnings.append("Relative document links require their original companion files.")
        for node in list(soup.find_all("table")):
            if node.find_parent("table") is not None:
                continue
            if node.find(["td", "th"], attrs={"colspan": True}) or node.find(["td", "th"], attrs={"rowspan": True}) or node.find("table") or node.find("pre"):
                token = "PRESERVEDTABLE" + uuid4().hex.upper()
                preserved[token] = str(node)
                node.replace_with(token)
                warnings.append("Complex table preserved as HTML to retain cell spans and nesting.")
        escape_tag_text(soup)
        markdown = HtmlConverter().convert_string(str(soup), keep_data_uris=True).markdown
        heading = soup.find("h1")
        if title and (heading is None or " ".join(heading.get_text().split()) not in title):
            markdown = f"# {escape_inline(title)}\n\n" + markdown.lstrip("\n")
        for token, block in reversed(list(preserved.items())):
            inline = token.startswith("PRESERVEDSCRIPT")
            markdown = markdown.replace(token, block if inline else "\n\n" + block + "\n")
        return ConversionResult(source, source.suffix[1:], markdown, tuple(dict.fromkeys(warnings)))
