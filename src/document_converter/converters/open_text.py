"""Read OpenDocument text documents (.odt) into one local HTML page; the base of the slide and sheet readers.

The format is OASIS OpenDocument 1.3 with the extensions of LibreOffice. Paragraphs, tables and notes are those of the
.doc reader, which writes the page.
"""
from base64 import b64decode
from collections import Counter
from functools import lru_cache
from html import escape
from io import BytesIO
from itertools import chain, repeat
import posixpath
import re
from urllib.parse import unquote
from zipfile import ZIP_DEFLATED, ZipFile
from zlib import crc32

from lxml import etree
import olefile

from ..core import progress
from ..core.models import UnsupportedSource
from . import omml
from .docx_structure import CODE_STYLE, _format, _meaningful_alt
from .embedded import linked_name, part_token
from .legacy_word import _DELETED, _HIDDEN, _NO_ALT, _PAGE, Span, _Document, _filled, _Objects, _Paragraph, _Table
from .local_html_converter import REMOTE_PICTURE, picture_link, url_scheme
from .office_package import DAMAGED
from .pptx_source import symbol_text

_SPACES = {uri: prefix for prefix, uri in {
    **{name: f"urn:oasis:names:tc:opendocument:xmlns:{path}:1.0" for name, path in {
        "office": "office", "style": "style", "text": "text", "table": "table", "draw": "drawing", "number": "datastyle",
        "presentation": "presentation", "fo": "xsl-fo-compatible", "svg": "svg-compatible", "chart": "chart", "form": "form",
        "manifest": "manifest"}.items()},
    "loext": "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0",
    "calcext": "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0",
    "math": "http://www.w3.org/1998/Math/MathML", "xlink": "http://www.w3.org/1999/xlink",
    "dc": "http://purl.org/dc/elements/1.1/", "xml": "http://www.w3.org/XML/1998/namespace"}.items()}
_URIS = {prefix: uri for uri, prefix in _SPACES.items()}
LOCKED = "This file is password-protected. Remove the password in LibreOffice, save it, and convert again."
_CHARACTERS = {"lt": "&#60;", "gt": "&#62;", "amp": "&#38;", "quot": "&#34;", "apos": "&#39;"}
_INDEXES = {"text:table-of-content", "text:illustration-index", "text:table-index", "text:object-index", "text:user-index"}
_SKIPPED = {
    "office:forms", "office:annotation-end", "office:event-listeners", "svg:title", "svg:desc", "draw:glue-point", "text:number",
    "text:sequence-decls", "text:variable-decls", "text:user-field-decls", "text:dde-connection-decls", "text:script",
    "text:alphabetical-index-auto-mark-file", "text:table-of-content-source", "text:illustration-index-source", "text:table-index-source",
    "text:object-index-source", "text:user-index-source", "text:alphabetical-index-source", "text:bibliography-source",
    "text:note-citation", "table:table-source", "table:shapes", "table:title", "table:desc", "math:annotation"}
_FORMATS = {"1": "decimal", "a": "lowerLetter", "A": "upperLetter", "i": "lowerRoman", "I": "upperRoman",
            "01, 02, 03, ...": "decimalZero", "1st": "ordinal"}
_KNOWN = re.compile(r"heading [1-6]|title|toc [1-9]|table of figures|caption|(?:intense )?quote|list (?:bullet|number) [2-5]")
_ALIASES = {"quotations": "quote", "source text": "source code", "teletype": "source code", "figure index 1": "table of figures"}
_CONTROL = re.compile("[\0-\x08\x0b\x0c\x0e-\x1f\x7f\xad\ufffe\uffff]")
_PLAIN = Span("", False, False, "", False, False, "", False, "", "")
MAX_DEPTH = 100  # elements inside each other; deeper ones give their text only
MAX_REPEAT = 1000  # copies of one cell or row of a text table
_ACCENTS = {"^": "\\hat", "ˆ": "\\hat", "̂": "\\hat", "~": "\\tilde", "˜": "\\tilde", "¯": "\\bar", "‾": "\\bar", "̅": "\\overline",
            "→": "\\vec", "⃗": "\\vec", "˙": "\\dot", "¨": "\\ddot", "ˇ": "\\check", "´": "\\acute", "`": "\\grave", "˘": "\\breve"}
_FUNCTIONS = set("arccos arcsin arctan cos cosh cot coth csc det exp gcd inf lim ln log max min sec sin sinh sup tan tanh".split())


@lru_cache(maxsize=4096)
def q(name):
    """"text:p" as lxml writes it."""
    prefix, local = name.split(":")
    return f"{{{_URIS[prefix]}}}{local}"


@lru_cache(maxsize=4096)
def _short(tag):
    space, _, local = tag[1:].rpartition("}")
    return f"{_SPACES.get(space, '?')}:{local}"


def kind(node):
    """"text:p" for an element, "" for comments and entities."""
    return _short(node.tag) if isinstance(node.tag, str) else ""


def whole(node, name, default=1):
    """A count from the file."""
    text = node.get(q(name), "")
    return int(text) if text.isascii() and text.isdigit() and len(text) < 10 else default


def words(node):
    return " ".join("".join(node.itertext()).split())


def mended(data):
    """Broken XML without the faults that would end its reading; libxml2 drops the named characters after any error."""
    text = re.sub("[\0-\x08\x0b\x0c\x0e-\x1f]", "", data.decode("utf-8", "replace"))
    text = re.sub(r"^\s*<\?xml.*?(\?>|(?=<))", "", text, flags=re.S)
    return re.sub("&(lt|gt|amp|quot|apos);", lambda match: _CHARACTERS[match[1]], text).encode("utf-8")


def parse(data):
    """(root element or None, whether the XML is broken); a broken part is read as far as it goes."""
    settings = {"resolve_entities": False, "no_network": True, "load_dtd": False, "collect_ids": False, "remove_comments": True}
    try:
        return etree.fromstring(data, etree.XMLParser(**settings)), False
    except (etree.XMLSyntaxError, ValueError):
        pass
    try:
        return etree.fromstring(mended(data), etree.XMLParser(recover=True, **settings)), True
    except (etree.XMLSyntaxError, ValueError):
        return None, True


class Package:
    """The parts of one OpenDocument file."""

    def __init__(self, archive):
        self.archive, self.names, self.damaged = archive, set(archive.namelist()), False
        if "META-INF/manifest.xml" in self.names and b"encryption-data" in (self.read("META-INF/manifest.xml") or b""):
            raise UnsupportedSource(LOCKED)
        if "content.xml" not in self.names:
            raise UnsupportedSource(DAMAGED)

    def read(self, name):
        """The bytes of a part, up to where it is damaged; None when nothing can be read."""
        chunks, check = [], 0
        try:
            with self.archive.open(name) as part:
                part._expected_crc = None  # it would cost the last chunk of the part; checked below
                while chunk := part.read(1 << 16):
                    chunks.append(chunk)
                    check = crc32(chunk, check)
            self.damaged = self.damaged or check != self.archive.getinfo(name).CRC
        except Exception:  # zipfile and zlib fail in many ways on damaged packages
            self.damaged = True
        return b"".join(chunks) or None

    def xml(self, name):
        data = self.read(name) if name in self.names else None
        root, broken = parse(data) if data else (None, data is not None)
        self.damaged = self.damaged or broken
        return root


class Styles:
    """The styles that count in one part: the common ones, and the automatic ones of that part."""

    def __init__(self, common, own):
        self.nodes, self.lists, self.fonts, self.automatic, self.outline, self.cache = {}, {}, {}, set(), {}, {}
        for group, automatic in ((common, False), (own, True)):
            for node in group:
                name = kind(node)
                if name in {"style:style", "style:default-style"}:
                    key = node.get(q("style:family")), node.get(q("style:name"))
                    self.nodes[key] = node
                    if automatic:
                        self.automatic.add(key)
                elif name in {"text:list-style", "text:outline-style"}:
                    levels = {whole(level, "text:level"): level for level in node}
                    self.lists[node.get(q("style:name"))] = levels
                    if name == "text:outline-style":
                        self.outline = levels
                elif name == "style:font-face":
                    self.fonts[node.get(q("style:name"))] = node.get(q("svg:font-family"), "")

    def chain(self, family, name):
        """(name, element) of a style and its ancestors, nearest first."""
        seen = set()
        while name and name not in seen and (family, name) in self.nodes and len(seen) < MAX_DEPTH:
            seen.add(name)
            style = self.nodes[family, name]
            yield name, style
            name = style.get(q("style:parent-style-name"))

    def shown_name(self, name, style):
        return (style.get(q("style:display-name")) or re.sub("_([0-9a-f]{2,4})_", lambda match: chr(int(match[1], 16)), name)).lower()

    def name(self, name):
        """The name of a paragraph style as Word calls it: that of the nearest ancestor with a meaning, or the nearest one."""
        names = [self.shown_name(*entry) for entry in self.chain("paragraph", name) if ("paragraph", entry[0]) not in self.automatic]
        names = [_ALIASES.get(text) or re.sub("^contents (?=[1-9]$)", "toc ", text) for text in names]
        return next((text for text in names if _KNOWN.fullmatch(text) or CODE_STYLE.fullmatch(text)), (names or [""])[0])

    def value(self, family, name, attribute):
        """An attribute of the style's properties, from the nearest style that has it."""
        return next((found for _, style in self.chain(family, name) for part in style
                     if (found := part.get(q(attribute))) is not None), None)

    def look(self, family, name):
        """What the style changes in a Span, and "hidden".

        Bold and italic of a named paragraph style are its design, not emphasis; they only count as "heavy".
        """
        key = family, name
        if key not in self.cache:
            changes = {}
            for name, style in reversed(list(self.chain(family, name))):
                shown = self.shown_name(name, style)
                own = (family, name) in self.automatic or family == "text" and not shown.endswith(" char")
                for part in style.iterchildren(q("style:text-properties")):
                    get = lambda attribute: part.get(q(attribute))  # noqa: E731, B023 -- used in this turn only
                    weight, slant, line, position = map(get, (
                        "fo:font-weight", "fo:font-style", "style:text-line-through-style", "style:text-position"))
                    font = get("fo:font-family") or self.fonts.get(get("style:font-name"))
                    changes |= {"heavy": weight in {"bold", "600", "700", "800", "900"}} if weight else {}
                    changes |= {"strong": changes["heavy"]} if weight and own else {}
                    changes |= {"em": slant in {"italic", "oblique"}} if slant and own else {}
                    changes |= {"strike": line != "none"} if line and own else {}
                    changes |= {"font": font.split(",")[0].strip(" '\"").lower()} if font else {}
                    if position and own:
                        height = re.match(r"\s*(super|sub|-?[\d.]+)", position)
                        height = height[1] if height else "0"
                        changes["script"] = "sub" if height == "sub" or height.startswith("-") else "sup" if height.strip("0.") else ""
                    if get("text:display"):
                        changes["hidden"] = get("text:display") == "none"
                if family == "text" and CODE_STYLE.fullmatch(_ALIASES.get(shown, shown)):
                    changes["code"] = True
            self.cache[key] = changes
        return self.cache[key]


class _Count:
    """The counters of one list; lists that continue it share them."""

    def __init__(self, number):
        self.number, self.values, self.forms = number, {}, {}

    def label(self, levels, level, start=None, together=False):
        """(kind, label) of the next item, as docx_structure._Numbering tells them.

        ``together``: slides count over neighbouring lists as long as the format stays the same.
        """
        node = levels.get(level)
        for deeper in [key for key in self.values if key > level]:
            del self.values[deeper]
        if node is None or kind(node) != "text:list-level-style-number":
            self.values.pop(level, None)
            return "bullet", ""
        form = self.form(node)
        if start is not None or level not in self.values or together and self.forms.get(level) != form:
            self.values[level] = whole(node, "text:start-value") if start is None or start > 0x7FFF else start  # as LibreOffice
        else:
            self.values[level] += 1
        self.forms[level] = form
        pattern = node.get(q("style:num-list-format")) or node.get(q("loext:num-list-format"))
        if pattern and form[0]:
            text = re.sub(r"%(\d+)%", lambda match: self.number_text(levels.get(int(match[1])), int(match[1])), pattern)
        else:
            shown = min(whole(node, "text:display-levels"), level) if form[0] else 0
            numbers = [self.number_text(levels.get(other), other) for other in range(level - shown + 1, level + 1)]
            text = form[1] + ".".join(filter(None, numbers)) + form[2]
        text = " ".join(text.split())
        return ("ordered", text) if text else ("none", "")

    @staticmethod
    def form(node):
        return tuple(node.get(q(name)) or "" for name in ("style:num-format", "style:num-prefix", "style:num-suffix")) + (
            node.get(q("text:start-value")),)

    def number_text(self, node, level):
        name = "" if node is None else node.get(q("style:num-format")) or ""
        value = self.values.get(level, 1 if node is None else whole(node, "text:start-value"))
        if name in {"a", "A"} and node.get(q("style:num-letter-sync")) != "true" and value > 26:
            text = ""
            while value > 0:  # aa, ab, ac; Word writes aa, bb, cc
                value, rest = divmod(value - 1, 26)
                text = chr(ord(name) + rest) + text
            return text
        listed = name.split(", ")
        if name not in _FORMATS and listed[-1] == "..." and value < len(listed):
            return listed[value - 1]
        return _format(value, _FORMATS.get(name, "decimal")) if name else ""


def _sign(text):
    return "".join(omml.CHR_BO[char] + " " if char in omml.CHR_BO else omml.T.get(char, char) for char in omml.escape_latex(text))


def latex(node):
    """MathML as LaTeX."""
    name = kind(node).partition(":")[2]
    if not name or name.startswith("annotation") or name in {"mspace", "mphantom", "none"}:
        return ""
    if name in {"mi", "mn", "mo", "ms", "mtext"}:
        text = words(node)
        if name == "mi" and len(text) > 1 and text.isalpha():
            return f"\\{text} " if text in _FUNCTIONS else f"\\mathrm{{{text}}}"
        return f"\\text{{{omml.escape_latex(text)}}}" if name in {"ms", "mtext"} and text else _sign(text)
    parts = [latex(child) for child in node]
    if name == "semantics":
        return parts[0] if parts else ""
    if name == "mfenced":
        return node.get("open", "(") + node.get("separators", ",")[:1].join(parts) + node.get("close", ")")
    if name == "mfrac" and len(parts) == 2:
        return f"\\frac{{{parts[0]}}}{{{parts[1]}}}"
    if name == "mroot" and len(parts) == 2:
        return f"\\sqrt[{parts[1]}]{{{parts[0]}}}"
    if name in {"munder", "mover"} and len(parts) == 2 and parts[0].strip() not in {*omml.CHR_BO.values(), *("\\" + name for name in _FUNCTIONS)}:
        mark = _ACCENTS.get(words(node[1])) if name == "mover" else None
        return f"{mark}{{{parts[0]}}}" if mark else f"\\{name[1:]}set{{{parts[1]}}}{{{parts[0]}}}"
    signs = {"msub": "_", "msup": "^", "msubsup": "_^", "munder": "_", "mover": "^", "munderover": "_^"}.get(name)
    if signs and len(parts) == len(signs) + 1:
        base = parts[0].strip() if len(parts[0].strip()) == 1 or parts[0].strip() in omml.CHR_BO.values() else f"{{{parts[0]}}}"
        return base + "".join(f"{sign}{{{part}}}" for sign, part in zip(signs, parts[1:]) if part)
    if name == "mtable":
        return "\\begin{matrix}" + " \\\\ ".join(parts) + "\\end{matrix}"
    if name in {"mtr", "mlabeledtr"}:
        return " & ".join(parts)
    text = "".join(parts)
    return f"\\sqrt{{{text}}}" if name == "msqrt" else text


class _Embedded(_Objects):
    """The objects in the package: files of other programs, and OpenDocument files spread over a folder."""

    def __init__(self, package):
        self.package = package

    @staticmethod
    def place(number):
        return ""

    def file(self, number):
        name, suffix = number
        if suffix:
            packed = BytesIO()
            with ZipFile(packed, "w", ZIP_DEFLATED) as archive:
                for part in sorted(self.package.names):
                    if part.startswith(name + "/") and not part.endswith("/"):
                        archive.writestr(part[len(name) + 1:], self.package.read(part) or b"")
            return "object" + suffix, packed.getvalue(), False
        data = self.package.read(name) or b""
        if data.startswith(b"PK"):
            super().__init__(data, None)
            self.names = {"Package"}
            return super().file(number)
        if not data.startswith(olefile.MAGIC):
            return None
        try:
            with olefile.OleFileIO(data) as container:
                super().__init__(data, container)
                return super().file(number)
        except Exception:  # olefile has no common error for damaged files
            return None

    def read(self, number, name):
        return self.data if name == "Package" and self.container is None else super().read(number, name)


class OpenText(_Document):
    """The text of one document with its formats; the HTML is made as for a .doc file."""

    slides = False

    def __init__(self, package, folder, options):
        self.begin(folder, options, _Embedded(package))
        self.package = package
        content, page = package.xml("content.xml"), package.xml("styles.xml")
        if content is None:
            raise UnsupportedSource(DAMAGED)
        self.body = next(content.iter(q("office:body")), None)
        self.pages = page

        def group(root, *names):
            return [style for name in names if root is not None for part in root.iterchildren(q(name)) for style in part]
        common = group(page, "office:font-face-decls", "office:styles") + group(content, "office:font-face-decls", "office:styles")
        self.styles = Styles(common, group(content, "office:automatic-styles"))
        self.page_styles = Styles(common, group(page, "office:automatic-styles"))
        self.position = self.depth = self.sequence = 0
        self.times = 1  # how often the cell that is read stands in the document, by its own repetition and those around it
        self.names, self.saved, self.equations, self.masters = [], {}, {}, {}
        self.states, self.outline, self.index_styles, self.spaced = {}, _Count("outline"), None, True
        self.note_texts, self.note_counts, self.remarks, self.ranges, self.quotes = {}, Counter(), [], set(), {}
        self.controls = {node.get(q(name)): node for form in content.iter(q("office:forms")) for node in form.iter(etree.Element)
                         for name in ("xml:id", "form:id") if node.get(q(name))}

    def warn(self, message):
        if message not in self.warnings:
            self.warnings.append(message)

    # Text of a paragraph ---------------------------------------------------------------------------------------------

    def put(self, paragraph, look, text, html=None, plain=False):
        if html is None:
            text = symbol_text(_CONTROL.sub("", text), look.font)
            html = escape(text, quote=False)
        elif html.startswith("<img"):
            look = _PLAIN._replace(link=look.link)
        if not html:
            return
        paragraph.spans.append(look._replace(text=text, html=html))
        if text:
            self.spaced = text[-1].isspace()
            for name in self.ranges:  # comments on this text
                self.quoted += len(text)
                if self.quoted < 1_000_000:
                    self.quotes[name].append(text)

    def raw(self, paragraph, look, text):
        """Text as it stands in the XML, where any white space is one space."""
        if text:
            text = re.sub("[ \t\r\n]+", " ", text)
            self.put(paragraph, look, text[1:] if self.spaced and text[0] == " " else text)

    def phrases(self, node, paragraph, look):
        if self.depth >= MAX_DEPTH:
            self.warn("Parts of this file are nested too deeply; only their text was kept.")
            self.raw(paragraph, look, "".join(node.itertext()))
            return
        self.depth += 1
        self.raw(paragraph, look, node.text)
        for child in node:
            self.phrase(child, paragraph, look)
            self.raw(paragraph, look, child.tail)
        self.depth -= 1

    def styled(self, look, family, name):
        """The look inside an element of this style, or None for hidden text."""
        changes = dict(self.styles.look(family, name)) if name else {}
        if changes.pop("hidden", False) and not self.options.include_hidden:
            self.warn(_HIDDEN)
            return None
        return look._replace(**changes) if changes else look

    def phrase(self, node, paragraph, look):
        name = kind(node)
        if name == "office:annotation-end":
            self.ranges.discard(node.get(q("office:name")))
        if not name or name in _SKIPPED:
            return
        if name == "text:s":
            self.put(paragraph, look, " " * min(whole(node, "text:c"), 1000))
        elif name == "text:tab":
            self.put(paragraph, look, "\t")
        elif name == "text:line-break":
            self.put(paragraph, look, "\n", "<br>")
        elif name == "text:span":
            look = self.styled(look, "text", node.get(q("text:style-name")))
            if look is not None:
                self.phrases(node, paragraph, look)
        elif name == "text:a":
            self.phrases(node, paragraph, look._replace(link=self.target(node.get(q("xlink:href"), "")) or look.link))
        elif name in {"text:bookmark", "text:bookmark-start", "text:reference-mark", "text:reference-mark-start"}:
            self.names.append((node.get(q("text:name"), ""), paragraph.range[0]))
        elif name == "text:note":
            self.note_mark(node, paragraph, look)
        elif name == "office:annotation":
            self.remark(node)
        elif name == "text:ruby":
            for part, form in (("text:ruby-base", "{}"), ("text:ruby-text", "({})")):
                for child in node.iterchildren(q(part)):
                    self.raw(paragraph, look, form.format("".join(child.itertext())))
        elif name in {"text:page-number", "text:page-count"}:
            if not words(node).startswith("<"):  # "<number>": no page yet
                self.phrases(node, paragraph, look._replace(font=_PAGE))
        elif name in {"text:hidden-text", "text:hidden-paragraph"} and node.get(q("text:is-hidden")) == "true" \
                and not self.options.include_hidden:
            self.warn(_HIDDEN)
        elif name.startswith(("draw:", "dr3d:")):
            self.shape(node, paragraph, look)
        elif name in {"text:p", "text:h", "text:list", "table:table"}:  # a block where text belongs
            self.block(node, paragraph.after)
        else:
            paragraph.caption = paragraph.caption or name == "text:sequence"
            self.phrases(node, paragraph, look)

    def target(self, address):
        """The address of a link, unless a click on it would run something."""
        address = address.strip()
        if address.startswith("#"):
            name = unquote(address[1:])
            return "#" + (self.outline_name(name.removesuffix("|outline")) if name.endswith("|outline") else name)
        if url_scheme(address) in {"", "http", "https", "mailto"}:
            return address.removeprefix("../")  # from inside the package
        self.warn("Unsupported link scheme removed.")
        return ""

    @staticmethod
    def outline_name(text):
        """Links to headings give their number and text."""
        return "\0" + re.sub(r"^[\d.]+|\W", "", text).casefold()

    def bookmarks(self):
        return self.names

    def note_mark(self, node, paragraph, look):
        sort = "endnote" if node.get(q("text:note-class")) == "endnote" else "footnote"
        index = self.note_counts[sort]
        self.note_counts[sort] += 1
        self.note_texts[sort, index] = blocks = []
        token = self.note(sort, index)
        if not token:
            return
        self.put(paragraph, look._replace(script=""), "", token)
        body, mark = node.find(q("text:note-body")), node.find(q("text:note-citation"))
        blocks += self.apart(body, "note") if body is not None else []
        own = "" if mark is None else mark.get(q("text:label"), "")
        if own:
            shown = re.sub(r"[^\w ]", lambda match: f"&#{ord(match[0])};", own)
            self.parts[token] = re.sub(r"\[\d+\]", lambda _: f"[{shown}]", self.parts[token])
            first = next((block for block in blocks if isinstance(block, _Paragraph)), None)
            if first is not None:
                first.spans.insert(0, _PLAIN._replace(text=own + " ", html=shown + " "))

    def note_blocks(self, sort, index):
        return self.note_texts[sort, index]

    def remark(self, node):
        text = " ".join(filter(None, (words(part) for part in node.iter(q("text:p"), q("text:h")))))
        name = node.get(q("office:name"))
        if text:
            self.remarks.append((name, " ".join((node.findtext(q("dc:creator")) or "").split()), text))
            if name and name not in self.quotes and len(self.ranges) < 20:
                self.ranges.add(name)
                self.quotes[name] = []

    def comment_lines(self):
        lines = []
        for name, author, text in self.remarks:
            anchor = "" if name in self.ranges else " ".join("".join(self.quotes.get(name, ())).split())  # a range without an end is none
            lines.append((f'On "{escape(anchor, quote=False)}" ' if anchor else "")
                         + (f"({escape(author, quote=False)}): " if author else ": " if anchor else "") + escape(text, quote=False))
        return lines

    # Frames and shapes -----------------------------------------------------------------------------------------------

    def apart(self, node, place):
        """The blocks of a text of its own: a box, a note, a cell."""
        outer = self.place, self.spaced, self.index_styles
        self.place, self.spaced, self.index_styles, blocks = place, True, None, []
        self.children(node, blocks)
        self.place, self.spaced, self.index_styles = outer
        return blocks

    def shape(self, node, paragraph, look):
        """What floats at this place: pictures in the text, text boxes after the paragraph."""
        name = kind(node)
        if name == "draw:a":
            look = look._replace(link=self.target(node.get(q("xlink:href"), "")) or look.link)
        if name in {"draw:a", "draw:g"} and self.depth < MAX_DEPTH:
            self.depth += 1
            for child in node:
                if kind(child).startswith("draw:"):
                    self.shape(child, paragraph, look)
            self.depth -= 1
        elif name == "draw:frame":
            self.frame(node, paragraph, look)
        elif name == "draw:control":
            self.put(paragraph, look, self.control(self.controls.get(node.get(q("draw:control")))))
        elif name != "draw:page-thumbnail":
            paragraph.after += self.apart(node, self.place or "box")

    def frame(self, node, paragraph, look):
        """The children of a frame are alternatives, the best one first."""
        content = {kind(child): child for child in reversed(node)}
        table = content.get("table:table")
        if "draw:text-box" in content or table is not None:
            paragraph.after += self.apart(node if table is not None else content["draw:text-box"], self.place or "box")
            return
        for name in ("draw:object", "draw:object-ole"):
            if name in content and self.object(content[name], node, paragraph, look):
                return
        images = node.findall(q("draw:image"))
        if images:
            self.put(paragraph, look, "", self.picture(node, images))
            for image in images[:1]:
                paragraph.after += self.apart(image, self.place or "box")
        elif "draw:plugin" in content:
            self.warn("Embedded audio and video were left out.")
        elif {"draw:object", "draw:object-ole", "draw:applet", "draw:floating-frame"} & content.keys():
            address = next(filter(None, (child.get(q("xlink:href")) for child in content.values())), "")
            self.put(paragraph, look, f"[Linked file: {linked_name(address)}]" if address.startswith(("../", "/")) or url_scheme(address)
                     else f"[Embedded object: {node.get(q('draw:name')) or 'unknown'}]")

    def described(self, node):
        text = " ".join((node.findtext(q("svg:desc")) or node.findtext(q("svg:title")) or "").split())
        return text if _meaningful_alt(text) else ""

    def picture(self, node, images):
        """An <img> of the first picture that can be shown, or its name."""
        alt, last = self.described(node), ""
        for image in images:
            data, last = image.find(q("office:binary-data")), posixpath.normpath(unquote(image.get(q("xlink:href"), "")))
            if last not in self.saved or data is not None:
                try:
                    content = b64decode(words(data)) if data is not None else self.package.read(last) if last in self.package.names else b""
                except ValueError:
                    content = b""
                self.saved[last] = self.save(content or b"")
            if self.saved[last]:
                break
        else:
            remote = next((address for image in images if url_scheme(address := image.get(q("xlink:href"), "")) in {"http", "https"}), "")
            if remote:
                self.warn(REMOTE_PICTURE)
                return picture_link(alt, remote)
        return self.image(self.saved.get(last, ""), {"alt": alt, "file": re.split(r"[\\/]", last)[-1], "name": node.get(q("draw:name"), "")})

    def image(self, name, props):
        text = super().image(name, {0x0105: props.get("file", "").encode("utf-16-le")})
        return text.replace(_NO_ALT, f'alt="{escape(props["alt"])}"') if props.get("alt") else text

    def object(self, node, frame, paragraph, look):
        """Write a formula, a chart or an embedded file; False when only its picture can be shown."""
        part = posixpath.normpath(unquote(node.get(q("xlink:href"), "")))
        root = node[0] if len(node) else self.package.xml(part + "/content.xml")
        if root is None:
            return part in self.package.names and not self.quiet and bool(
                self.optional(lambda: self.embed(paragraph, look, (part, "")), False))
        if kind(root) == "math:math":
            text = latex(root).strip()
            text = " ".join(text.split()).replace("|", "\\vert ").replace("<", "\\lt ").replace("](", "]{}(")
            if text:
                token = part_token()
                self.parts[token], self.equations[token] = f"${text}$", text
                self.put(paragraph, look._replace(strong=False, em=False, script="", strike=False), "", token)
            return bool(text)
        body = root.find(q("office:body"))
        content = kind(body[0]) if body is not None and len(body) else ""
        if content == "office:chart":
            paragraph.after += self.chart(body)
            return True
        suffix = {"office:text": ".odt", "office:spreadsheet": ".ods", "office:presentation": ".odp", "office:drawing": ".odp"}.get(content)
        return bool(suffix) and not self.quiet and not len(node) and bool(
            self.optional(lambda: self.embed(paragraph, look, (part, suffix)), False))

    def chart(self, body):
        """The title and the values of a chart, as docx_structure.chart_rows gives them."""
        titles = [words(node) for name in ("chart:title", "chart:subtitle") for node in body.iterfind(f".//{q('chart:chart')}/{q(name)}")]
        axes = [words(node) for node in body.iterfind(f".//{q('chart:axis')}/{q('chart:title')}")]
        title = " ".join(filter(None, [*titles, f"({'; '.join(filter(None, axes))})" if any(axes) else ""]))
        rows = []
        for row in body.iter(q("table:table-row")):
            cells = [(words(cell) or cell.get(q("office:value"), ""), min(whole(cell, "table:number-columns-repeated"), MAX_REPEAT))
                     for cell in row if kind(cell) == "table:table-cell"]
            self.count(sum(repeat for _, repeat in cells))
            rows.append(["" if "nan" in text.lower() and text != "Finance" and not text.isalpha() else text
                         for text, repeat in cells for _ in range(repeat)])
        rows = [row for row in rows if any(row)]
        if rows and rows[0] and not rows[0][0]:
            rows[0][0] = "Category"
        name = "Chart" + (f": {escape(title, quote=False)}" if title else "")
        if not rows:
            self.warn("A chart without stored values was left out.")
        return [f"<h3>{name}</h3>" if self.slides else f"<p>{name}</p>",
                '<table role="table">' + "".join(
                    "<tr>" + "".join(f"<{tag}>{escape(text, quote=False)}</{tag}>" for text in row) + "</tr>"
                    for tag, row in zip(chain(["th"], repeat("td")), rows)) + "</table>" if rows else "<p>[Chart data unavailable]</p>"]

    @staticmethod
    def control(node):
        """What a form field shows."""
        name = kind(node) if node is not None else ""
        if name in {"form:checkbox", "form:radio"}:
            checked = node.get(q("form:current-state")) == "checked" or node.get(q("form:current-selected")) == "true"
            return ("\u2611 " if checked else "\u2610 ") + node.get(q("form:label"), "")
        if name in {"form:listbox", "form:combobox"}:
            chosen = [item.get(q("form:label"), "") for item in node if item.get(q("form:current-selected")) == "true"]
            return node.get(q("form:current-value")) or ", ".join(chosen)
        if name in {"form:password", "form:hidden", ""}:
            return ""
        return node.get(q("form:current-value")) or node.get(q("form:value")) or node.get(q("form:label")) or \
            " ".join(filter(None, map(words, node.iter(q("text:p")))))

    # Blocks ----------------------------------------------------------------------------------------------------------

    def children(self, node, blocks):
        if self.depth >= MAX_DEPTH:
            self.warn("Parts of this file are nested too deeply; only their text was kept.")
            text = words(node)
            if text:
                blocks.append(_Paragraph(place=self.place, spans=[_PLAIN._replace(text=text, html=escape(text, quote=False))]))
            return
        self.depth += 1
        for child in node:
            self.block(child, blocks)
        self.depth -= 1

    def block(self, node, blocks):
        name = kind(node)
        if not name or name in _SKIPPED:
            return
        if name in {"text:p", "text:h"}:
            paragraph = self.paragraph(node)
            if paragraph is not None:
                blocks.append(paragraph)
        elif name == "text:list":
            self.list(node, blocks, 1, None, None)
        elif name == "table:table":
            blocks.append(self.table(node))
        elif name == "text:tracked-changes":
            if node.find(".//" + q("text:deletion")) is not None:
                self.warn(_DELETED)
        elif name == "text:numbered-paragraph":
            state = self.states.setdefault(node.get(q("text:list-id")) or node.get(q("text:style-name")), _Count(id(node)))
            self.item(node, blocks, whole(node, "text:level"), node.get(q("text:style-name")), state)
        elif name.startswith("draw:") or name == "office:annotation":
            paragraph = self.new_paragraph("")
            self.phrase(node, paragraph, _PLAIN)
            blocks += [paragraph] if paragraph.spans or paragraph.after else []
        elif node.get(q("text:display")) == "none" or node.get(q("text:display")) == "condition" and node.get(q("text:is-hidden")) == "true":
            if self.options.include_hidden:
                self.children(node, blocks)
            else:
                self.warn(_HIDDEN)
        elif name in _INDEXES:
            self.index_styles = {entry.get(q("text:style-name")): whole(entry, "text:outline-level") for entry in node.iter()
                             if kind(entry).endswith("-entry-template")}
            self.children(node, blocks)
            self.index_styles = None
        else:
            contents = self.index_styles
            if name == "text:index-title":
                self.index_styles = None
            self.children(node, blocks)
            self.index_styles = contents

    def new_paragraph(self, name):
        self.position += 1
        self.spaced = True
        return _Paragraph(name=name, place=self.place, range=(self.position, self.position + 1))

    def paragraph(self, node, listed=False):
        style = node.get(q("text:style-name"))
        look = self.styled(_PLAIN, "paragraph", style)
        if look is None:
            return None
        paragraph = self.new_paragraph(self.styles.name(style))
        master = self.styles.chain("paragraph", style)
        self.masters |= {found: True for _, entry in master if (found := entry.get(q("style:master-page-name")))}
        self.phrases(node, paragraph, look)
        paragraph.props["align"] = int(self.styles.value("paragraph", style, "fo:text-align") == "center")
        shown = [span for span in paragraph.spans if span.html.strip()]
        if len(shown) == 1 and shown[0].html in self.equations and self.place != "cell":
            self.parts[shown[0].html] = f"$${self.equations[shown[0].html]}$$"
        if kind(node) == "text:h":
            level = max(1, whole(node, "text:outline-level"))
            paragraph.props["outline"] = level - 1
            paragraph.name = f"heading {min(level, 6)}"
            self.names.append((self.outline_name(paragraph.text), paragraph.range[0]))
            if not listed and node.get(q("text:is-list-header")) != "true" and paragraph.text.strip() \
                    and self.styles.value("paragraph", style, "style:list-style-name") is None and self.outline_numbered(style):
                start = whole(node, "text:start-value", None) if node.get(q("text:restart-numbering")) == "true" else None
                label = self.outline.label(self.styles.outline, level, start)
                paragraph.item = (*label, level - 1, "outline") if label[0] == "ordered" else None
        elif not listed and paragraph.text.strip():
            entry = re.fullmatch(r"toc ([1-9])|table of figures", paragraph.name)
            chain = [name for name, _ in self.styles.chain("paragraph", style)]
            level = next((self.index_styles[name] for name in chain if name in self.index_styles), 1) if self.index_styles else 1
            if self.index_styles is not None or entry:
                paragraph.item = "bullet", "", (int(entry[1] or 1) if entry else level) - 1, "contents"
        return paragraph

    def outline_numbered(self, style):
        """A heading style may switch the numbering of its level off with an empty name."""
        return next((name for _, entry in self.styles.chain("paragraph", style)
                     if (name := entry.get(q("style:list-style-name"))) is not None), "Outline") != ""

    def list(self, node, blocks, level, style, state):
        style = node.get(q("text:style-name")) or style
        if state is None:
            state = self.states.get(("id", node.get(q("text:continue-list"), "")))
            if state is None and node.get(q("text:continue-numbering")) == "true":
                state = self.states.get(style)
            if state is None:
                self.sequence += 1
                state = self.outline if style == "Outline" else _Count(self.sequence)
            self.states[style] = self.states["id", node.get(q("xml:id"))] = state
        if self.depth >= MAX_DEPTH:
            self.children(node, blocks)
            return
        self.depth += 1
        for item in node:
            if kind(item) in {"text:list-item", "text:list-header"}:
                self.item(item, blocks, level, item.get(q("text:style-override")) or style, state)
        self.depth -= 1

    def item(self, node, blocks, level, style, state):
        """One list item: its first paragraph has the label, the others go on below it."""
        levels = self.styles.lists.get(style, {})
        waiting = kind(node) != "text:list-header"
        for child in node:
            if kind(child) == "text:list":
                self.list(child, blocks, level + 1, style, state)
                continue
            if kind(child) not in {"text:p", "text:h"}:
                self.block(child, blocks)
                continue
            paragraph = self.paragraph(child, listed=True)
            if paragraph is None:
                continue
            blocks.append(paragraph)
            if not waiting:
                if paragraph.text.strip() or paragraph.spans:
                    paragraph.item = "more", "", level - 1, state.number
                continue
            waiting = False
            depth = re.fullmatch(r"list (?:bullet|number) ([2-5])", paragraph.name)  # a list of one level each, as Word makes them
            depth = int(depth[1]) if depth and level == 1 else level
            label = self.numbered(levels, level, whole(node, "text:start-value", None), state)
            if label and label[0] == "ordered" and label[1].isdecimal():
                label = "ordered", label[1] + "."  # a plain number is a list item in Markdown only with a dot
            paragraph.item = label and (*label, depth - 1, state.number)

    def numbered(self, levels, level, start, state):
        return state.label(levels, level, start)

    # Tables ----------------------------------------------------------------------------------------------------------

    def rows(self, table, header=False):
        for node in table:
            name = kind(node)
            if name == "table:table-row":
                yield node, header
            elif name in {"table:table-header-rows", "table:table-rows", "table:table-row-group"}:
                yield from self.rows(node, header or name == "table:table-header-rows")

    def table(self, node):
        table, spans = _Table(), {}  # spans: {column: [rows left, columns]} of the cells that reach into the next rows
        outer = self.times
        for row, header in self.rows(node):
            if row.get(q("table:visibility"), "visible") != "visible" and not self.options.include_hidden:
                self.warn("Hidden table rows were skipped.")
                continue
            cells, edges, column, reach = [], [], 0, 0
            lines = min(whole(row, "table:number-rows-repeated"), MAX_REPEAT)
            for cell in row:
                name = kind(cell)
                if name not in {"table:table-cell", "table:covered-table-cell"}:
                    continue
                covered, repeat = name == "table:covered-table-cell", min(whole(cell, "table:number-columns-repeated"), MAX_REPEAT)
                self.count(repeat * lines * outer)
                self.times = outer * max(1, repeat * lines)
                blocks = [] if covered else self.apart(cell, "cell")
                self.times = outer
                stored = cell.get(q("office:value")) or cell.get(q("office:string-value"))
                if stored and not len(cell):  # some programs give the value alone
                    blocks = [_Paragraph(place="cell", spans=[_PLAIN._replace(text=stored, html=escape(stored, quote=False))])]
                for _ in range(repeat):
                    if covered:
                        if column in spans:
                            cells.append([])
                            edges.append((column, column + spans[column][1], 1))
                        column += 1
                        continue
                    column = max(column, reach)
                    across, down = (min(max(1, whole(cell, f"table:number-{side}-spanned")), MAX_REPEAT) for side in ("columns", "rows"))
                    reach = column + across
                    if down > 1:
                        spans[column] = [down, across]
                    cells.append(blocks)
                    edges.append((column, reach, 3 if down > 1 else 0))
                    column += 1
            spans = {key: [left - 1, across] for key, (left, across) in spans.items() if left > 1}
            table.rows += [({"header": header, "edges": edges}, cells)] * lines
        return table

    def row_cells(self, props, cells):
        return [(blocks, left * 1000, right * 1000, down) for blocks, (left, right, down) in zip(_filled(cells), props["edges"])]

    # The document ----------------------------------------------------------------------------------------------------

    def convert(self):
        text = self.body.find(q("office:text"))
        blocks, total = [], len(text)
        for index, child in enumerate(text):
            self.block(child, blocks)
            if index % 500 == 499:
                progress.report(index, total)
        return self.write_all(blocks)

    def header_parts(self):
        """The headers, then the footers, of the pages that the text uses."""
        pages = {} if self.pages is None else {page.get(q("style:name")): page for page in self.pages.iter(q("style:master-page"))}
        names = [name for name in self.masters if name in pages] or [name for name in pages if name in {"Standard", "MP0"}] or list(pages)[:1]
        for name in names:  # grows while it is read
            following = pages[name].get(q("style:next-style-name"))
            if following in pages and following not in names:
                names.append(following)
        self.styles, parts = self.page_styles, []
        for side in ("header", "footer"):
            for name in names:
                parts += [self.apart(area, "edge") for area in pages[name] if kind(area).startswith("style:" + side)
                          and area.get(q("style:display")) != "false"]
        return parts


def odf_to_html(source, folder, options):
    """See router._reader for the contract."""
    from .open_documents import _page
    from .open_slides import OpenSlides
    with ZipFile(source) as archive:
        package = Package(archive)
        reader = OpenText(package, folder, options)
        content = {kind(child) for child in reader.body} if reader.body is not None else set()
        if content & {"office:presentation", "office:drawing"}:
            reader = OpenSlides(package, folder, options)
        elif "office:text" not in content:
            raise UnsupportedSource(DAMAGED if package.damaged else
                                    "This OpenDocument type is not supported; use a text document, spreadsheet, or presentation.")
        blocks = reader.convert()
    notes = [note[5].upper() + note[6:] if note.startswith("Word ") else note.replace("Word ", "") for note in reader.warnings]
    if package.damaged:
        notes.insert(0, "Parts of this file are damaged and were left out; compare the result with the original.")
    return _page("", blocks, folder), list(dict.fromkeys(notes)), reader.parts
