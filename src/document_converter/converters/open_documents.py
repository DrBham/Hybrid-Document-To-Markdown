"""Turn EPUB and OpenDocument (ODT, ODS, ODP) packages into one local HTML page.

The page then goes through LocalHtmlConverter, so sanitizing, tables, images and
escaping behave as they do for any other HTML file.
"""
from html import escape
from pathlib import Path
import posixpath
import re
from urllib.parse import unquote, urlsplit
from zipfile import ZipFile

from bs4 import BeautifulSoup
from lxml import etree

from ..core.models import UnsupportedSource
from ..embedded_media.converter import MIME_TYPES
from ..embedded_media.pictures import as_png
from .embedded import part_token
from .local_html_converter import REMOTE_PICTURE, picture_link, url_scheme

NS = {
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
    "presentation": "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0",
    "fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
    "svg": "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
    "chart": "urn:oasis:names:tc:opendocument:xmlns:chart:1.0",
    "manifest": "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0",
    "math": "http://www.w3.org/1998/Math/MathML",
    "xlink": "http://www.w3.org/1999/xlink",
    "dc": "http://purl.org/dc/elements/1.1/",
}
_STRONG = re.compile("</?strong>")  # headings are bold already
PREFIX = {uri: prefix for prefix, uri in NS.items()}


def _q(name):
    prefix, local = name.split(":")
    return f"{{{NS[prefix]}}}{local}"


def _parse(data):
    # lxml keeps entities unresolved, never touches the network, and caps amplification.
    return etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False, collect_ids=False))


def _page(title, blocks, folder):
    path = folder / "document.html"
    path.write_text(f"<html><head><title>{escape(title)}</title></head><body>{''.join(blocks)}</body></html>",
                    encoding="utf-8")
    return path


class _Media:
    """Copy referenced pictures out of the package under names we choose."""

    def __init__(self, archive, folder):
        self.archive, self.folder, self.saved, self.skipped = archive, folder, {}, 0
        self.names = set(archive.namelist())

    def tag(self, part, alt="", address=""):
        if address:
            return picture_link(alt, address)
        suffix = Path(part).suffix.lower()
        if part in self.names and part not in self.saved and (suffix not in MIME_TYPES or suffix in {".tif", ".tiff"}):
            drawn = as_png(self.archive.read(part))
            if drawn is not None:
                self.saved[part] = f"image{len(self.saved) + 1}.png"
                (self.folder / self.saved[part]).write_bytes(drawn)
        if part not in self.saved and (part not in self.names or suffix not in MIME_TYPES):
            self.skipped += 1
            return escape(f"[Picture not included: {alt or re.split(r'[\\/]', part)[-1]}]")
        if part not in self.saved:
            name = f"image{len(self.saved) + 1}{suffix}"
            (self.folder / name).write_bytes(self.archive.read(part))
            self.saved[part] = name
        return f'<img src="{self.saved[part]}" alt="{escape(alt or "Image")}">'

    def warnings(self):
        return [f"{self.skipped} picture(s) are missing, linked, or in a format Markdown viewers cannot show."] if self.skipped else []


def epub_to_html(source, folder, options):
    with ZipFile(source) as archive:
        names = set(archive.namelist())
        if "META-INF/container.xml" not in names:
            raise UnsupportedSource("This file is not a valid EPUB book.")
        rootfile = _parse(archive.read("META-INF/container.xml")).find(".//{*}rootfile")
        package = _parse(archive.read(rootfile.get("full-path")))
        base = posixpath.dirname(rootfile.get("full-path"))

        def resolve(owner, address):
            return posixpath.normpath(posixpath.join(owner, unquote(urlsplit(address).path)))

        items = {item.get("id"): item for item in package.iterfind(".//{*}manifest/{*}item")}
        chapters = [resolve(base, items[ref.get("idref")].get("href"))
                    for ref in package.iterfind(".//{*}spine/{*}itemref") if ref.get("idref") in items]
        if "META-INF/encryption.xml" in names:
            locked = {unquote(node.get("URI", "")) for node in _parse(archive.read("META-INF/encryption.xml")).iter("{*}CipherReference")}
            if locked & set(chapters):  # font obfuscation alone is harmless
                raise UnsupportedSource("This book is protected by DRM and cannot be converted.")
        media, blocks, warnings = _Media(archive, folder), [], []
        present = [part for part in dict.fromkeys(chapters) if part in names]
        if len(present) < len(set(chapters)):
            warnings.append(f"{len(set(chapters)) - len(present)} chapter(s) listed in the book are missing from the file.")
        for part in present:
            soup = BeautifulSoup(archive.read(part), "lxml")  # twice as fast on long chapters
            owner = posixpath.dirname(part)
            for node in soup.find_all(["img", "image"]):
                address = node.get("src") or node.get("xlink:href") or node.get("href") or ""
                if url_scheme(address):
                    node.name, node["src"] = "img", address
                    continue
                node.replace_with(BeautifulSoup(media.tag(resolve(owner, address), node.get("alt", "")), "html.parser"))
            for link in soup.find_all("a", href=True):
                if not url_scheme(link["href"]):
                    link.unwrap()  # chapter files no longer exist in the single output
            body = soup.body or soup
            blocks.append(body.decode_contents())
        title = package.findtext(".//{*}metadata/{*}title") or ""
        authors = [node.text.strip() for node in package.iterfind(".//{*}metadata/{*}creator") if node.text and node.text.strip()]
        if authors:
            blocks.insert(0, f"<p>{escape(', '.join(authors))}</p>")
        return _page(title, blocks, folder), warnings + media.warnings()


class _OpenDocument:
    """One pass over content.xml. ``block`` returns HTML blocks, ``inline`` phrasing HTML."""

    SKIP = {"office:forms", "text:sequence-decls", "text:variable-decls", "text:user-field-decls", "text:dde-connection-decls",
            "office:annotation-end", "svg:title", "svg:desc", "table:table-column", "table:table-columns", "draw:glue-point",
            "table:content-validations", "table:calculation-settings", "table:named-expressions", "table:database-ranges",
            "table:table-source", "table:shapes", "office:event-listeners", "text:alphabetical-index-source", "text:bibliography-source",
            "text:table-of-content-source", "text:illustration-index-source", "text:table-index-source", "text:object-index-source",
            "text:user-index-source", "presentation:footer-decl", "presentation:header-decl", "presentation:date-time-decl"}

    def __init__(self, archive, folder, options):
        self.archive, self.options = archive, options
        self.names = set(archive.namelist())
        self.media = _Media(archive, folder)
        self.warnings, self.notes, self.comments, self.floating = [], [], [], []
        self.styles, self.lists, self.counters, self.marks = {}, {}, {}, {}
        self.cells = 0
        content = _parse(archive.read("content.xml"))
        self.roots = [content] + ([_parse(archive.read("styles.xml"))] if "styles.xml" in self.names else [])
        for root in reversed(self.roots):  # automatic styles in content.xml win
            for style in root.iter(_q("style:style")):
                self.styles[style.get(_q("style:family")), style.get(_q("style:name"))] = style
            for style in root.iter(_q("text:list-style")):
                self.lists[style.get(_q("style:name"))] = {
                    level.get(_q("text:level")): level for level in style}
        self.body = content.find(_q("office:body"))

    @staticmethod
    def name(node):
        if not isinstance(node.tag, str):
            return ""
        tag = etree.QName(node)
        return f"{PREFIX.get(tag.namespace, '?')}:{tag.localname}"

    def chain(self, family, name):
        """A style and its ancestors, nearest first."""
        seen = set()
        while name and name not in seen and (family, name) in self.styles:
            seen.add(name)
            style = self.styles[family, name]
            yield name, style
            name = style.get(_q("style:parent-style-name"))

    def prop(self, family, name, attribute, own=False):
        for _, style in self.chain(family, name):
            for properties in style:
                value = properties.get(_q(attribute))
                if value is not None:
                    return value
            if own:
                break
        return None

    def emphasize(self, family, name, text, own=False):
        if not text.strip():
            return text
        position = self.prop(family, name, "style:text-position", own) or ""
        for wanted, tag in (
            ((self.prop(family, name, "fo:font-weight", own) or "") in {"bold", "600", "700", "800", "900"}, "strong"),
            ((self.prop(family, name, "fo:font-style", own) or "") in {"italic", "oblique"}, "em"),
            ((self.prop(family, name, "style:text-line-through-style", own) or "none") != "none", "s"),
            (position.startswith("super") or re.match(r"[1-9]", position), "sup"),
            (position.startswith(("sub", "-")), "sub"),
        ):
            if wanted:
                text = f"<{tag}>{text}</{tag}>"
        return text

    # Phrasing content -----------------------------------------------------------

    def inline(self, node):
        parts = [escape(node.text or "")]
        for child in node:
            parts.append(self.phrase(child))
            parts.append(escape(child.tail or ""))
        return "".join(parts)

    def phrase(self, node):
        name = self.name(node)
        if not name or name in self.SKIP:
            return ""
        if name == "text:s":
            return " " * min(int(node.get(_q("text:c"), "1")), 1000)
        if name == "text:tab":
            return " "
        if name == "text:line-break":
            return "<br>"
        if name == "text:span":
            style = node.get(_q("text:style-name"))
            if self.prop("text", style, "text:display") == "none" and not self.options.include_hidden:
                self.warnings.append("Hidden text was skipped.")
                return ""
            return self.emphasize("text", style, self.inline(node))
        if name in {"text:a", "draw:a"}:
            return f'<a href="{escape(node.get(_q("xlink:href"), ""))}">{self.inline(node)}</a>' if not self.local_link(node) else self.inline(node)
        if name == "text:note":
            number = len(self.notes) + 1
            self.notes.append("")  # reserve the number before a nested note takes it
            body = node.find(_q("text:note-body"))
            self.notes[number - 1] = " ".join(self.inline(p) for p in body.iter(_q("text:p"), _q("text:h"))) if body is not None else ""
            return self.mark(f"[^{number}]")
        if name == "office:annotation":
            author = node.findtext(_q("dc:creator")) or ""
            text = " ".join("".join(p.itertext()) for p in node.iter(_q("text:p"))).strip()
            if text:
                self.comments.append((f"({escape(author)}) " if author else "") + escape(text))
            return ""
        if name == "text:ruby":
            base, reading = node.find(_q("text:ruby-base")), node.find(_q("text:ruby-text"))
            return (self.inline(base) if base is not None else "") + (f"({self.inline(reading)})" if reading is not None else "")
        if name.startswith("draw:"):
            picture = self.picture(node) if name == "draw:frame" else None
            if picture:
                return picture
            anchored = self.block(node)  # nested paragraphs replace self.floating, so build first
            self.floating.extend(anchored)
            return ""
        return self.inline(node)

    def mark(self, markdown):
        """A token for finished Markdown, which would be escaped as text of the page."""
        token = part_token()
        self.marks[token] = markdown
        return token

    @staticmethod
    def local_link(node):
        address = node.get(_q("xlink:href"), "")
        return address.startswith("#") or not url_scheme(address)

    def picture(self, frame):
        """An <img> for a frame that only holds a picture; None for text boxes and objects."""
        images = frame.findall(_q("draw:image"))
        if not images or any(self.name(child) in {"draw:object", "draw:text-box", "table:table"} for child in frame):
            return None
        alt = (frame.findtext(_q("svg:desc")) or frame.findtext(_q("svg:title")) or "").strip()
        addresses = [image.get(_q("xlink:href"), "") for image in images]
        parts = [posixpath.normpath(unquote(address)) for address in addresses]
        best = next((part for part in parts if part in self.names and Path(part).suffix.lower() in MIME_TYPES), parts[0])
        caption = " ".join(filter(None, ("".join(p.itertext()).strip() for image in images for p in image.iter(_q("text:p")))))
        remote = next(filter(url_scheme, addresses), "") if best not in self.names else ""
        if url_scheme(remote) in {"http", "https"}:
            self.warnings.append(REMOTE_PICTURE)
        return self.media.tag(best, alt or caption or frame.get(_q("draw:name"), ""), remote) + escape(caption and " " + caption)

    # Blocks -----------------------------------------------------------------------

    def blocks(self, node):
        output = []
        for child in node:
            output.extend(self.block(child))
        return output

    def finish(self, html):
        """A block followed by the shapes anchored inside it."""
        floating, self.floating = self.floating, []
        return ([html] if html else []) + floating

    def block(self, node):
        name = self.name(node)
        if not name or name in self.SKIP:
            return []
        if name == "text:h":
            level = min(max(int(node.get(_q("text:outline-level"), "1")), 1), 6)
            text = _STRONG.sub("", self.inline(node))
            return self.finish(f"<h{level}>{text}</h{level}>" if text.strip() else "")
        if name == "text:p":
            return self.paragraph(node)
        if name == "text:list":
            return [self.list(node, 1, None)]
        if name == "table:table":
            return self.finish(self.table(node))
        if name == "text:tracked-changes":
            if node.find(".//" + _q("text:deletion")) is not None:
                self.warnings.append("Tracked deletions were left out; the text is shown with all changes accepted.")
            return []
        if name == "text:section" and node.get(_q("text:display")) == "none" and not self.options.include_hidden:
            self.warnings.append("Hidden text was skipped.")
            return []
        if name == "draw:frame":
            picture = self.picture(node)
            if picture:
                return [f"<p>{picture}</p>"]
            embedded = node.find(_q("draw:object"))
            if embedded is not None and len(embedded) == 0:
                return self.embedded(embedded)
            return [block for child in node if self.name(child) != "draw:image" for block in self.block(child)]
        if name in {"office:annotation", "text:note", "text:span", "text:a"}:
            return self.finish(self.phrase(node))
        return self.blocks(node)

    def paragraph(self, node):
        style = node.get(_q("text:style-name"))
        text = self.inline(node)
        ancestry = {name for name, _ in self.chain("paragraph", style)} | {style}
        if not text.strip():
            return self.finish("")
        if "Title" in ancestry:
            return self.finish(f"<h1>{_STRONG.sub('', text)}</h1>")
        if "Preformatted_20_Text" in ancestry:
            return self.finish(f"<pre>{text.replace('<br>', chr(10))}</pre>")
        text = self.emphasize("paragraph", style, text, own=True)
        return self.finish(f"<blockquote>{text}</blockquote>" if "Quotations" in ancestry else f"<p>{text}</p>")

    def list(self, node, level, inherited):
        style = node.get(_q("text:style-name")) or inherited
        definition = self.lists.get(style, {}).get(str(level))
        ordered = definition is not None and self.name(definition) == "text:list-level-style-number" and definition.get(_q("style:num-format"))
        start = int(definition.get(_q("text:start-value"), "1")) if ordered else 1
        if node.get(_q("text:continue-numbering")) == "true" or node.get(_q("text:continue-list")):
            start = self.counters.get((style, level), start)
        items, plain, count = [], [], 0
        for item in node:
            if self.name(item) not in {"text:list-item", "text:list-header"}:
                continue
            content = []
            for child in item:
                content.extend([self.list(child, level + 1, style)] if self.name(child) == "text:list" else self.block(child))
            plain.extend(content)
            if not content:
                continue
            count += self.name(item) == "text:list-item"
            # A lone paragraph needs no <p>, which would make the list loose.
            content = [re.sub(r"^<p>(.*)</p>$", r"\1", content[0], flags=re.S)] + content[1:]
            items.append(f"<li>{''.join(content)}</li>")
        self.counters[style, level] = start + count
        if any(self.name(child) == "text:h" for item in node for child in item):
            return "".join(plain)  # numbered headings are stored as list items
        return (f'<ol start="{start}">{"".join(items)}</ol>' if ordered else f"<ul>{''.join(items)}</ul>") if items else ""

    def embedded(self, node):
        """A chart's own data table, or a formula's source text."""
        part = posixpath.normpath(node.get(_q("xlink:href"), "")) + "/content.xml"
        if part not in self.names:
            self.warnings.append("An embedded object could not be read and was skipped.")
            return []
        if part in self.marks:
            return []  # shown before
        self.marks[part] = ""
        root = _parse(self.archive.read(part))
        if self.name(root) == "math:math":
            source = root.find(".//" + _q("math:annotation"))
            text = "".join((source if source is not None else root).itertext()).strip()
            return [f"<p>Formula: <code>{escape(text)}</code></p>"] if text else []
        titles = ["".join(title.itertext()).strip() for kind in ("chart:title", "chart:subtitle") for title in root.iter(_q(kind))]
        output = ["<p>Chart: " + escape("; ".join(filter(None, titles)) or "untitled") + "</p>"]
        for table in root.iter(_q("table:table")):
            output.append(self.table(table))
        if len(output) == 1 and not any(titles):
            self.warnings.append("An embedded object has no readable text and was only named.")
        return output

    # Tables -----------------------------------------------------------------------

    def rows(self, table):
        for node in table:
            name = self.name(node)
            if name == "table:table-row":
                yield node
            elif name in {"table:table-header-rows", "table:table-rows", "table:table-row-group"}:
                yield from self.rows(node)

    def table(self, table, spans=True):
        """HTML table. Repeated empty cells and rows, which pad sheets to a million rows, are not expanded."""
        rows, empty_rows = [], 0
        for row in self.rows(table):
            if row.get(_q("table:visibility"), "visible") != "visible" and not self.options.include_hidden:
                self.warnings.append("Hidden or filtered rows were skipped in: " + (table.get(_q("table:name")) or "a table"))
                continue
            cells, padding = [], 0
            for cell in row:
                kind = self.name(cell)
                if kind not in {"table:table-cell", "table:covered-table-cell"}:
                    continue
                repeat = int(cell.get(_q("table:number-columns-repeated"), "1"))
                if kind == "table:covered-table-cell" and spans:
                    continue
                content = self.cell(cell)
                span = "".join(f' {html}="{int(cell.get(_q(odf)))}"' for html, odf in (
                    ("colspan", "table:number-columns-spanned"), ("rowspan", "table:number-rows-spanned"))
                    if spans and int(cell.get(_q(odf), "1")) > 1)
                if not content and not span:
                    padding += repeat
                    continue
                self.count(padding + repeat)
                cells += [("", "")] * padding + [(content, span)] * repeat
                padding = 0
            if spans:
                cells += [("", "")] * min(padding, 64)  # real, empty cells of a text table
            repeat = int(row.get(_q("table:number-rows-repeated"), "1"))
            if not cells:
                empty_rows += repeat
                continue
            self.count((empty_rows + repeat - 1) * len(cells))
            rows += [[]] * empty_rows + [cells] * repeat
            empty_rows = 0
        if not rows:
            return ""
        width = max(map(len, rows))
        html = []
        for index, cells in enumerate(rows):
            tag = "th" if index == 0 else "td"
            if not spans:
                cells = cells + [("", "")] * (width - len(cells))
            html.append("<tr>" + "".join(f"<{tag}{span}>{content}</{tag}>" for content, span in cells) + "</tr>")
        return "<table>" + "".join(html) + "</table>"

    def count(self, cells):
        self.cells += cells
        if self.cells > self.options.max_cells:
            raise UnsupportedSource(f"This file has more than {self.options.max_cells:,} table cells. Split it into smaller files.")

    def cell(self, cell):
        blocks = [block for block in self.blocks(cell) if block]
        text = "<br>".join(re.sub(r"^<p>(.*)</p>$", r"\1", block, flags=re.S) for block in blocks)
        if not text:
            value = next((cell.get(_q("office:" + kind)) for kind in ("value", "date-value", "time-value", "boolean-value", "string-value")
                          if cell.get(_q("office:" + kind)) is not None), "")
            text = escape(value)
        formula = cell.get(_q("table:formula"))
        if formula:
            formula = re.sub(r"^\w+:(?==)", "", formula)
            formula = re.sub(r"\[([^\[\]]*)\]", lambda m: re.sub(r"(^|:)\.", r"\1", m[1]), formula)  # [.A1:.B2] -> A1:B2
            text = escape(formula) + (f" → {text}" if text else "")
        return text

    # Documents --------------------------------------------------------------------

    def convert(self):
        kind = next((child for child in self.body if self.name(child) in {
            "office:text", "office:spreadsheet", "office:presentation", "office:drawing"}), None)
        if kind is None:
            raise UnsupportedSource("This OpenDocument type is not supported; use a text document, spreadsheet, or presentation.")
        name = self.name(kind)
        if name == "office:spreadsheet":
            output = self.sheets(kind)
        elif name in {"office:presentation", "office:drawing"}:
            output = self.slides(kind)
        else:
            output = self.blocks(kind)
        output += [f"<p>{self.mark(f'[^{index}]:')} {text}</p>" for index, text in enumerate(self.notes, 1)]
        extras = []
        if name == "office:text" and len(self.roots) > 1:
            lines = [" ".join("".join(node.itertext()).split()) for part in ("style:header", "style:footer")
                     for area in self.roots[1].iter(_q(part)) for node in area.iter(_q("text:p"), _q("text:h"))]
            lines = list(dict.fromkeys(filter(None, lines)))
            if lines:
                extras.append("<h2>Headers and footers</h2><ul>" + "".join(f"<li>{escape(line)}</li>" for line in lines) + "</ul>")
                self.warnings.append("Headers and footers are listed at the end.")
        if self.comments:
            extras.append("<h2>Comments</h2><ul>" + "".join(f"<li>{text}</li>" for text in self.comments) + "</ul>")
            self.warnings.append("Comments are listed at the end.")
        return output + (["<hr>"] + extras if extras else [])

    def sheets(self, body):
        output = []
        for sheet in body.iterchildren(_q("table:table")):
            title = sheet.get(_q("table:name"), "Sheet")
            if self.prop("table", sheet.get(_q("table:style-name")), "table:display") == "false" and not self.options.include_hidden:
                self.warnings.append(f"Hidden worksheet skipped: {title}")
                continue
            output.append(f"<h2>{escape(title)}</h2>")
            output += self.finish(self.table(sheet, spans=False))
            shapes = sheet.find(_q("table:shapes"))
            if shapes is not None:
                output += self.blocks(shapes)
        return output

    def slides(self, body):
        output = []
        for index, page in enumerate(body.iterchildren(_q("draw:page")), 1):
            if self.prop("drawing-page", page.get(_q("draw:style-name")), "presentation:visibility") == "hidden" and not self.options.include_hidden:
                self.warnings.append(f"Hidden slides were skipped: {index}")
                continue
            title, content, notes = "", [], []
            for shape in page:
                role = shape.get(_q("presentation:class"))
                if shape.get(_q("presentation:placeholder")) == "true":
                    continue
                if self.name(shape) == "presentation:notes":
                    notes = [block for frame in shape
                             if frame.get(_q("presentation:class")) not in {"page", "header", "footer", "date-time", "page-number"}
                             and frame.get(_q("presentation:placeholder")) != "true" for block in self.block(frame)]
                elif role == "title" and not title:
                    title = _STRONG.sub("", " ".join(self.inline(p) for p in shape.iter(_q("text:p")))).strip()
                else:
                    content += self.block(shape)
            output.append(f"<h2>Slide {index}{': ' + title if title else ''}</h2>")
            output += self.finish("") + content
            if notes:
                output += ["<h3>Speaker notes</h3>"] + notes
        return output


def odf_to_html(source, folder, options):
    with ZipFile(source) as archive:
        names = archive.namelist()
        if "content.xml" not in names:
            raise UnsupportedSource("This file is not a valid OpenDocument file.")
        if "META-INF/manifest.xml" in names and b"encryption-data" in archive.read("META-INF/manifest.xml"):
            raise UnsupportedSource("This file is password-protected. Remove the password in LibreOffice, save it, and convert again.")
        document = _OpenDocument(archive, folder, options)
        blocks = document.convert()
        return _page("", blocks, folder), document.warnings + document.media.warnings(), document.marks
