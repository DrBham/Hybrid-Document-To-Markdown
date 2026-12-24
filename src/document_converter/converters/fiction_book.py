"""Turn a FictionBook 2 file (.fb2) into one local HTML page, which LocalHtmlConverter reads like any other."""
from base64 import b64decode
from html import escape
from html.entities import html5
import re
from urllib.parse import unquote
from zipfile import BadZipFile, ZipFile

from lxml import etree

from ..core import progress
from ..core.encoding import declared_encoding, decode_text
from ..core.models import UnsupportedSource
from ..embedded_media.pictures import save_picture
from .embedded import part_token
from .local_html_converter import url_scheme
from .office_package import DAMAGED, check_archive

XML_ENCODING = re.compile(rb"<\?xml[^>]*?encoding\s*=\s*[\"']([A-Za-z0-9_.:-]+)")
MAX_DEPTH = 60
_ENTITY = re.compile(r"&(?!(?:amp|lt|gt|quot|apos);)([A-Za-z][A-Za-z0-9]{1,30});")
_INLINE = {"strong": "strong", "emphasis": "em", "strikethrough": "s", "sub": "sub", "sup": "sup", "code": "code",
           "b": "strong", "i": "em"}  # the last two are no FictionBook, but many files have them
_WORDS_APART = {"p", "v", "subtitle", "text-author", "title", "date", "stanza", "tr", "td", "th", "section", "cite", "poem", "empty-line"}
_MARK = re.compile(r"\W*\w{0,4}\W*")  # the number of a note
_NOTES = {"notes", "footnotes", "comments", "endnotes"}
_TAGS = re.compile("<[^>]*>")
_AMPERSAND = re.compile(r"&(?!#?\w{1,31};)")


def _name(node):
    # Not etree.QName: damaged files hold names that it refuses.
    return re.split("[}:]", node.tag)[-1].lower() if isinstance(node.tag, str) else ""


def _href(node):
    """The target of a link or picture; files write the xlink attribute under many prefixes."""
    return next((value.strip() for key, value in node.attrib.items() if re.split("[}:]", key)[-1] == "href"), "")


def _child(node, name):
    return next((child for child in node if _name(child) == name), None) if node is not None else None


def _text(node):
    return " ".join("".join(node.itertext()).split()) if node is not None else ""


def _parse(data):
    """The tree of the file, and whether it is damaged."""
    strict = {"resolve_entities": False, "no_network": True, "load_dtd": False, "huge_tree": True, "collect_ids": False,
              "remove_comments": True, "remove_pis": True}
    try:
        return etree.fromstring(data, etree.XMLParser(**strict)), False
    except (etree.XMLSyntaxError, ValueError):
        text = decode_text(data, "auto", declared_encoding(data, XML_ENCODING))[0]
    text = re.sub(r"^\s*<\?xml[^>]*\?>", "", text)
    named = _ENTITY.sub(lambda match: escape(html5.get(match[1] + ";", match[0])), text)  # &nbsp; is no XML
    named = _AMPERSAND.sub("&amp;", named)
    named = re.sub("[\0-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", "", named)
    try:
        return etree.fromstring(named.encode(), etree.XMLParser(encoding="utf-8", **strict)), False
    except (etree.XMLSyntaxError, ValueError):
        try:
            return etree.fromstring(named.encode(), etree.XMLParser(encoding="utf-8", recover=True, **strict)), True
        except (etree.XMLSyntaxError, ValueError):
            return None, True


class _Book:
    """One pass over the bodies. ``block`` returns HTML blocks, ``inline`` phrasing HTML."""

    def __init__(self, root, folder):
        self.root, self.folder = root, folder
        self.warnings, self.parts, self.saved, self.skipped = [], {}, {}, 0
        self.binaries, self.notes, self.numbers, self.targets = {}, {}, {}, set()
        marks, places = set(), set()
        for node in root.iter():
            name = _name(node)
            if name == "binary":
                self.binaries.setdefault(node.get("id"), node)
            elif node.get("id"):
                places.add(node.get("id"))
            if name == "a" and _href(node).startswith("#"):
                self.targets.add(_href(node)[1:])
                if node.get("type") == "note":
                    marks.add(_href(node)[1:])
        self.targets &= places
        self.bodies = [node for node in root if _name(node) == "body"]
        for body in self.bodies[1:]:
            for section in body.iter("{*}section", "section"):
                if section.get("id") in (self.targets if (body.get("name") or "").lower() in _NOTES else marks):
                    self.notes.setdefault(section.get("id"), section)

    # Phrasing content -----------------------------------------------------------

    def inline(self, node, depth=0):
        if depth > MAX_DEPTH:
            return escape("".join(node.itertext()))
        parts = [escape(node.text or "")]
        for child in node:
            parts += self.phrase(child, depth + 1), escape(child.tail or "")
        return "".join(parts)

    def phrase(self, node, depth):
        name = _name(node)
        if name == "image":
            return self.picture(node)
        if not name:
            return ""
        text = self.inline(node, depth)
        if name in _INLINE:
            return f"<{_INLINE[name]}>{text}</{_INLINE[name]}>" if text.strip() else text
        if name == "a":
            address = _href(node)
            if address[:1] == "#" and address[1:] in self.notes:
                return ("" if _MARK.fullmatch(_text(node)) else text) + self.note(address[1:])
            if address and (address[0] != "#" or address[1:] in self.targets):
                text = f'<a href="{escape(address)}">{text}</a>'
        return self.anchor(node) + (f" {text} " if name in _WORDS_APART else text)

    def note(self, key):
        if key not in self.numbers:
            self.numbers[key] = len(self.numbers) + 1
        return self.token(f"[^{self.numbers[key]}]")

    def token(self, markdown):
        """Stands for finished Markdown, which would be escaped as text of the page."""
        token = part_token()
        self.parts[token] = markdown
        return token

    def picture(self, node):
        address, alt, title = _href(node), node.get("alt") or node.get("title") or "", node.get("title") or ""
        more = f' alt="{escape(alt or "Image")}"' + (f' title="{escape(title)}"' if title != alt else "")
        if url_scheme(address) in {"http", "https"}:
            return f'<img src="{escape(address)}"{more}>'
        key = unquote(address.lstrip("#"))
        if key not in self.saved:
            binary = self.binaries.get(key)
            try:
                data = b64decode("".join(binary.itertext())) if binary is not None else b""
            except ValueError:
                data = b""
            self.saved[key] = save_picture(data, self.folder, len(self.saved) + 1) if data else None
        if self.saved[key] is None:
            self.skipped += 1
            return escape(f"[Picture not included: {alt or key}]")
        return f'<img src="{self.saved[key]}"{more}>'

    def anchor(self, node):
        """The place an internal link points to."""
        key = node.get("id")
        if key not in self.targets or key in self.notes:
            return ""
        return self.token(f'<a id="{escape(key)}"></a>')

    # Blocks -----------------------------------------------------------------------

    def blocks(self, node, level, depth):
        """The blocks in a node; paragraphs in a row that hold nothing but code are one block of code."""
        output, code = [f"<p>{escape(node.text)}</p>"] if (node.text or "").strip() else [], []
        for child in [*node, None]:
            lines = [] if child is None else [part for part in child if _name(part) == "code"] if _name(child) == "p" else []
            if len(lines) == 1 and len(child) == 1 and not (child.text or "").strip() and not (lines[0].tail or "").strip():
                code.append(child)
                continue
            if len(code) > 1:
                output.append(f"<pre>\n{escape(chr(10).join(''.join(_child(line, 'code').itertext()) for line in code))}</pre>")
            else:
                output += [f"<p>{self.inline(line)}</p>" for line in code]
            code = []
            if child is not None:
                output += self.block(child, level, depth)
                if child.tail and child.tail.strip():
                    output.append(f"<p>{escape(child.tail)}</p>")
        return output

    def block(self, node, level, depth):
        name = _name(node)
        if depth > MAX_DEPTH:
            return [f"<p>{escape(' '.join(node.itertext()))}</p>"]
        if name == "section":
            return self.section(node, level, depth)
        if name in {"p", "text-author", "date", "v"}:
            text = self.inline(node)
            return [f"<p>{self.anchor(node)}{text}</p>"] if text.strip() else []
        if name == "title":
            return self.heading(node, level)
        if name == "subtitle":
            text = self.inline(node)
            if not any(char.isalnum() for char in _TAGS.sub("", text)):
                return [f"<p>{text}</p>"] if text.strip() else []  # "* * *" between two scenes
            return [f"<h{min(level, 6)}>{self.anchor(node)}{text}</h{min(level, 6)}>"]
        if name in {"epigraph", "cite"}:
            inner = "".join(self.blocks(node, level, depth + 1))
            return [f"<blockquote>{self.anchor(node)}{inner}</blockquote>"] if inner else []
        if name == "poem":
            return self.poem(node, level, depth)
        if name == "stanza":
            return self.stanza(node)
        if name == "table":
            return self.table(node)
        if name == "image":
            return [f"<p>{self.picture(node)}</p>"]
        if name in {"empty-line", ""}:
            return []
        if len(node) and not (node.text or "").strip():
            return self.blocks(node, level, depth + 1)
        text = self.inline(node)
        return [f"<p>{text}</p>"] if text.strip() else []

    def heading(self, node, level, anchor=""):
        text = " ".join(filter(str.strip, (self.inline(line) for line in node))) or self.inline(node)
        level = min(level, 6)
        return [f"<h{level}>{anchor}{text}</h{level}>"] if text.strip() else []

    def section(self, node, level, depth):
        if self.notes.get(node.get("id")) is node:
            return []  # comes with the footnotes
        anchor, title = self.anchor(node), _child(node, "title")
        output = self.heading(title, level, anchor) if title is not None else []
        if anchor and not output:
            output.append(f"<p>{anchor}</p>")
        if title is not None:
            title.clear(keep_tail=True)
        return output + self.blocks(node, level + 1 if title is not None else level, depth + 1)

    def poem(self, node, level, depth):
        output = []
        for child in node:
            if _name(child) == "title":
                output += [f"<p><strong>{self.inline(line)}</strong></p>" for line in child if _text(line)]
            else:
                output += self.block(child, level, depth + 1)
        return output

    def stanza(self, node):
        output, lines = [], []
        for child in node:
            if _name(child) == "v":
                lines.append(self.inline(child))
            else:
                output += [f"<p><strong>{self.inline(line)}</strong></p>"
                           for line in (child if _name(child) == "title" else [child]) if _text(line)]
        return output + ([f"<p>{'<br>'.join(lines)}</p>"] if any(map(str.strip, lines)) else [])

    def table(self, node):
        rows = []
        for row in node.iter("{*}tr", "tr"):
            cells = []
            for cell in row:
                if _name(cell) in {"td", "th"}:
                    span = "".join(f' {name}="{int(cell.get(name))}"' for name in ("colspan", "rowspan")
                                   if re.fullmatch(r"[1-9]\d{0,2}", cell.get(name, "")) and cell.get(name) != "1")
                    cells.append(f"<{_name(cell)}{span}>{self.inline(cell).strip()}</{_name(cell)}>")
            rows.append(f"<tr>{''.join(cells)}</tr>")
        anchor = self.anchor(node)
        return ([f"<p>{anchor}</p>"] if anchor else []) + ([f'<table role="table">{"".join(rows)}</table>'] if rows else [])

    # The book ---------------------------------------------------------------------

    def description(self):
        """Title, and blocks with what a reader sees before the first page."""
        info = _child(_child(self.root, "description"), "title-info")
        if info is None:
            return "", [], set()
        people = {"author": [], "translator": []}
        for person in info:
            if _name(person) in people:
                names = [_text(_child(person, part)) for part in ("first-name", "middle-name", "last-name")]
                people[_name(person)].append(" ".join(filter(None, names)) or _text(_child(person, "nickname")))
        title, authors = _text(_child(info, "book-title")), ", ".join(filter(None, people["author"]))
        date = _child(info, "date")
        series = ["{} {}".format(node.get("name", ""), node.get("number", "")).strip() for node in info if _name(node) == "sequence"]
        lines = [("", authors), ("Translator: ", ", ".join(filter(None, people["translator"]))),
                 ("Series: ", "; ".join(filter(None, series))),
                 ("Date: ", _text(date) or (date.get("value", "") if date is not None else "")),
                 ("Language: ", _text(_child(info, "lang")))]
        output = [f"<p>{label}{escape(value)}</p>" for label, value in lines if value]
        cover = _child(info, "coverpage")
        output += [f"<p>{self.picture(image)}</p>" for image in (cover if cover is not None else ()) if _name(image) == "image"]
        annotation = _child(info, "annotation")
        if annotation is not None:
            output += self.blocks(annotation, 2, 1)
        return title, output, set(re.findall(r"\w+", f"{title} {authors}".lower()))

    def footnotes(self):
        """The notes in the order of their marks; a note may bring up others."""
        texts = {}
        while len(texts) < len(self.notes):
            key = next((key for key in [*self.numbers][len(texts):]), None) or next(key for key in self.notes if key not in texts)
            self.note(key)  # the ones without a mark come last
            title = _child(self.notes[key], "title")
            if title is not None and _MARK.fullmatch(_text(title)):
                title.clear(keep_tail=True)
            texts[key] = " ".join(self.inline(self.notes[key]).split())
        return [f"<p>{self.token(f'[^{self.numbers[key]}]:')} {text}</p>" for key, text in texts.items()]

    def convert(self):
        title, output, known = self.description()
        level = 2 if title else 1
        for index, body in enumerate(self.bodies):
            below, emptied = level, all(_name(child) == "title" or self.notes.get(child.get("id")) is child for child in body)
            for child in list(body):
                if _name(child) == "title":
                    # Most first bodies repeat the title and the author, and the notes of the others are footnotes now.
                    words = re.findall(r"\w+", " ".join(child.itertext()).lower())
                    if not (index and emptied or known.issuperset(words)) or child.find(".//{*}image") is not None:
                        output += self.heading(child, level)
                        below = level + 1
                else:
                    output += self.block(child, below, 1)
            progress.report(index + 1, len(self.bodies))
        output += self.footnotes()
        if self.skipped:
            self.warnings.append(f"{self.skipped} picture(s) are missing, linked, or in a format Markdown viewers cannot show.")
        return title, output


def _unzipped(source, options):
    """The book in a zip archive: many libraries hand books out as .fb2.zip."""
    check_archive(source, options)
    try:
        with ZipFile(source) as archive:
            name = next((name for name in archive.namelist() if name.lower().endswith(".fb2")), None)
            return archive.read(name) if name else b""
    except (BadZipFile, NotImplementedError, RuntimeError, OSError, EOFError) as exc:
        raise UnsupportedSource(DAMAGED) from exc


def fb2_to_html(source, folder, options):
    data = source.read_bytes()
    root, damaged = _parse(_unzipped(source, options) if data.startswith(b"PK\3\4") else data)
    if root is None or _name(root) != "fictionbook":
        raise UnsupportedSource(DAMAGED)
    book = _Book(root, folder)
    title, blocks = book.convert()
    if damaged:
        book.warnings.append("This book is damaged. What could still be read is included; check for missing text.")
    path = folder / "document.html"
    path.write_text(f"<html><head><title>{escape(title)}</title></head><body>{''.join(blocks)}</body></html>", encoding="utf-8")
    return path, book.warnings, book.parts
