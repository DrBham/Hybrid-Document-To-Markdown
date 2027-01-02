"""Semantic Word and PowerPoint output through one HTML-to-Markdown pass."""
import html
import re
import unicodedata
from io import BytesIO
from pathlib import Path
from urllib.parse import quote
from uuid import uuid4
from dataclasses import replace
from xml.parsers.expat import ExpatError

import mammoth
from mammoth.conversion import _DocumentConverter
from bs4 import BeautifulSoup, NavigableString, Tag

from ..core import progress
from ..core.models import ConversionResult, UnsupportedSource
from ..core.options import ConversionOptions
from ..core.markdown_escaping import ENTITY_PATTERN, escape_pattern, escape_inline_text, code_fence, metadata_section, replace_tokens
from ..embedded_media.placement import ImageCollector
from .docx_structure import DAMAGED_PART_ERRORS, MAMMOTH_STYLE_MAP, TOKEN_PATTERN, analyze_docx, equation_markdown, restore_structure
from .embedded_files import EmbeddedFiles
from .html_converter import REMOTE_PICTURE_WARNING, BaseMarkdownWriter, escape_markdown_syntax, remote_picture_link, protect_superscripts, url_scheme
from .pptx_reader import DRAWINGML, RELATIONSHIPS, SlideWriter, picture_data, prepare_presentation
from .office_package import DAMAGED_MESSAGE
from .office_structure import presentation_structure

SEMANTIC_NOTICE = "Tables with merged cells and notes were written as HTML."
NOTE = ("footnote-", "endnote-")
EMPHASIS = ["strong", "em", "b", "i", "s"]
HEADINGS = ["h1", "h2", "h3", "h4", "h5", "h6"]
INLINE = re.compile(r"(?:OFFICEINLINE|PRESERVEDSCRIPT)[0-9A-F]{32}")
# Mammoth reports unknown styles and every drawing detail it skips; none of these hold text.
HARMLESS = re.compile(r"Unrecognised (paragraph|run) style|(Paragraph|Run|Table) style with ID .* was referenced but not defined"
                      r"|An unrecognised element was ignored: (v:|office-word:|\{urn:schemas-microsoft-com:|w:tblPrEx|w:smartTagPr"
                      r"|w:altChunk|w:perm(?:Start|End)|w:customXml\w+Range|w:separator|w:continuationSeparator)"
                      r"|Image of type .* is unlikely to display")  # converter.py redraws such pictures or names them
# What the library says about lost content, in words for the reader.
PLAIN = {"A w:sym element": "A symbol of a special font could not be read and was left out.",
         "unexpected non-cell element": "Merged cells of a table may stand as separate cells. Compare it with the document."}
# Paragraph text that Markdown would read as a heading, quote, fence, rule or link definition.
LINE_START = re.compile(r"^((?:HDMLIST[0-9A-F]{32})?\s*)(#{1,6}(?=\s|$)|>|`{3}|~{3}|\[(?=[^\]]*\]:)|(?:=+|-+)(?=\s*$))")

_search_style = _DocumentConverter._find_style


def _find_style(self, element, element_type):
    """Mammoth tries every rule of the style map for each paragraph and run; equal ones get the same answer."""
    if element_type not in {"paragraph", "run"}:
        return _search_style(self, element, element_type)
    found = self.__dict__.setdefault("_found_styles", {})
    self._searches = self.__dict__.get("_searches", 0) + 1
    if self._searches % 2000 == 0:
        progress.still_working()
    level = getattr(element, "numbering", None)
    key = element_type, element.style_id, element.style_name, level and (level.level_index, level.is_ordered)
    if key not in found:
        found[key] = _search_style(self, element, element_type)
    return found[key]


_DocumentConverter._find_style = _find_style


def _hold(kind, value, held):
    token = kind + uuid4().hex.upper()
    held[token] = value
    return token


def _promote_header_row(table):
    """Use a simple table's first row as its Markdown header.

    Without <th>, the Markdown table writer invents an empty header row and
    demotes the real header to data.
    """
    first = table.find("tr")
    for cell in first.find_all(["td", "th"], recursive=False) if first is not None else ():
        cell.name = "th"
        _unwrap_full_bold(cell)


def _unwrap_full_bold(node):
    """Headings and header cells are already emphasized; drop bold that wraps all of them."""
    for strong in node.find_all(["strong", "b"]):
        if strong.get_text(strip=True) == node.get_text(strip=True):
            strong.unwrap()


def _keep_cell_lines(table, line_break):
    """Paragraphs and line breaks inside a pipe-table cell become <br>; a pipe would end the cell."""
    for cell in table.find_all(["td", "th"]):
        blocks = [block for block in cell.find_all(["p", *HEADINGS]) if block.get_text(strip=True)]
        for block in blocks[:-1]:
            block.append(line_break)
        for line in cell.find_all("br"):
            line.replace_with(line_break)
        for text in cell.find_all(string=re.compile(r"\|")):
            text.replace_with(text.replace("|", r"\|"))


def _compact_html(block):
    """One source line per row or note, without paragraph tags around a single paragraph."""
    for cell in block.find_all(["td", "th", "li"]):
        children = [child for child in cell.children if isinstance(child, Tag) or child.strip()]
        if len(children) == 1 and children[0].name == "p":
            children[0].unwrap()
    for node in block.find_all(EMPHASIS):
        if not node.get_text(strip=True) and node.find("img") is None:
            node.unwrap()
    for box in block.find_all("input"):
        box.replace_with("☑" if box.has_attr("checked") else "☐")
    for text in block.find_all(string=re.compile(r"[ \t\r\n]{2,}")):
        text.replace_with(re.sub(r"[ \t\r\n]+", " ", text))
    for row in block.find_all(["tr", "li"]):
        row.insert_after("\n")
    # A blank line would end the HTML block.
    return re.sub(r"\n\s*\n", "\n", str(block))


def _shown(node):
    """Text of a node as written to Markdown: scripts and code spans add punctuation around it."""
    if not isinstance(node, Tag):
        return str(node)
    return "".join(f"<{text}>" if text.parent.name in {"sup", "sub", "code"} else text for text in node.strings)


def _edge(text, last):
    """The character a reader's Markdown parser meets at one end of the text."""
    if last:
        return ")" if re.search(INLINE.pattern + "$", text) else text[-1]
    if text.startswith("HDMLIST"):
        return " "
    return "[" if INLINE.match(text) or text.startswith("HDMMATH") else text[0]


def _neighbour(node, forward):
    """The character next to an inline node inside its block, or a space at the edge."""
    while node.parent is not None and node.name not in {"p", "li", "td", "th", "div", "blockquote", *HEADINGS}:
        sibling = node.next_sibling if forward else node.previous_sibling
        while sibling is not None:
            if sibling.name == "br":
                return " "
            text = _shown(sibling)
            if text:
                # Adjacent markers, as in **a***b*, would merge into one.
                if sibling.name in EMPHASIS:
                    return "*"
                return " " if not forward and re.search(r"HDMLIST[0-9A-F]{32}$", text) else _edge(text, last=not forward)
            sibling = sibling.next_sibling if forward else sibling.previous_sibling
        node = node.parent
    return " "


def _settle_emphasis(soup, held):
    """Make bold, italic and strike-through survive Markdown's delimiter rules."""
    nodes = soup.find_all(EMPHASIS)
    for node in reversed(nodes):  # inner first
        # Spaces and line breaks at the edge belong outside the markers.
        for index, move in ((0, node.insert_before), (-1, node.insert_after)):
            while node.contents:
                edge = node.contents[index]
                if isinstance(edge, Tag):
                    if edge.name != "br" and (edge.contents or edge.name == "img"):
                        break
                    move(edge.extract())
                    continue
                text = str(edge)
                kept = text.rstrip() if index else text.lstrip()
                space = text[len(kept):] if index else text[:len(text) - len(kept)]
                edge.replace_with(kept) if kept else edge.extract()
                if space:
                    move(NavigableString(space))
                if kept:
                    break
        if not node.contents:
            node.decompose()

    def mark(character):
        return character != "*" and unicodedata.category(character)[0] in "PS"

    for node in nodes:
        text = "" if node.decomposed else _shown(node)
        if not text:
            continue
        # CommonMark: a marker between a letter and punctuation neither opens nor closes.
        for inside, outside in ((_edge(text, False), _neighbour(node, False)), (_edge(text, True), _neighbour(node, True))):
            if not outside.isspace() and not mark(outside) and (outside == "*" or mark(inside)):
                node.insert_before(_hold("OFFICEINLINE", f"<{node.name}>", held))
                node.insert_after(_hold("OFFICEINLINE", f"</{node.name}>", held))
                node.unwrap()
                break


def _drop_unsafe_links(soup):
    dropped = False
    for node in soup.find_all("a", href=True):
        address = str(node["href"]).strip()
        if address.startswith("//") or url_scheme(address) not in {"", "http", "https", "mailto"}:
            node.unwrap()
            dropped = True
    return dropped


def _settle_links(soup, held, brackets):
    """Write links here: the Markdown writer drops mailto and breaks on quotes in addresses."""
    links = []
    for node in soup.find_all("a", href=True):
        url, label = str(node["href"]).strip(), node.get_text()
        if not label.strip() or not url:
            node.unwrap()
            continue
        if url == "mailto:" + label or url == label and not url.startswith("http"):
            node.replace_with(label)
            continue
        if url == label and not re.search(r"[\s<>]", url):
            node.replace_with(_hold("OFFICEINLINE", f"<{url}>", held))
            continue
        links.append((node, re.sub(ENTITY_PATTERN, "&amp;", quote(url, safe=":/?#[]@!$&*+,;=%~'()"))))
    protect_superscripts(soup, held)  # raised text is escaped on its own; the rest holds links and follows later
    escape_markdown_syntax(soup)
    for node, url in links:
        for text in node.find_all(string=re.compile(r"[\[\]]")):
            text.replace_with(escape_pattern(r"[\[\]]", text))
        node.insert_before(_hold("OFFICEINLINE", "[", held))
        node.insert_after(_hold("OFFICEINLINE", f"](<{url}>)" if brackets or re.search(r"[()]", url) else f"]({url})", held))
        node.unwrap()


def _escape_blocks(soup):
    """Keep document text such as "# 5" or "[a](b)" from turning into Markdown structure."""
    for block in soup.find_all(["p", "li"]):
        if block.find_parent("table") is not None:
            continue
        starts = [block.contents[0]] if block.contents else []
        starts += [line.next_sibling for line in block.find_all("br", recursive=False)]
        for text in starts:
            if type(text) is NavigableString and LINE_START.match(text):
                text.replace_with(LINE_START.sub(r"\1\\\2", text))


def _mark_tasks(soup, held):
    """A paragraph that starts with a checkbox is a task list item."""
    for box in soup.find_all("input", type="checkbox"):
        block, label = box.parent, box.next_sibling
        if block.name == "p" and not any(str(node).strip() for node in box.previous_siblings) \
                and block.get_text(strip=True) and block.find_parent("table") is None:
            box.insert_before(_hold("OFFICEINLINE", "- ", held))
            if type(label) is NavigableString:
                label.replace_with(label.lstrip())


def _to_markdown(soup, held, brackets=False):
    """Shared Word and PowerPoint rendering: (Markdown, warnings)."""
    blocks, warnings = {}, ()
    for node in soup.find_all("pre"):
        for line in node.find_all("br"):
            line.replace_with("\n")
        node.replace_with(_hold("OFFICEBLOCK", code_fence(re.sub(r"[ \t]+$", "", node.get_text(), flags=re.M)).rstrip("\n"), blocks))
    for node in soup.find_all("code"):
        # One line only: a second line starting with "<script>" would open an HTML block, backticks or not.
        for line in node.find_all("br"):
            line.replace_with(" ")
        for text in node.find_all(string=re.compile(r"[\r\n]")):
            text.replace_with(re.sub(r"[\r\n]+", " ", text))
    for heading in soup.find_all(HEADINGS):
        _unwrap_full_bold(heading)
    if _drop_unsafe_links(soup):
        warnings += ("Unsupported link scheme removed.",)
    for table in soup.find_all("table"):
        cells = [cell for cell in table.find_all(["td", "th"]) if cell.find_parent("table") is table]
        if not table.get_text(strip=True) and table.find("input") is None:
            table.decompose()
        elif len(cells) == 1 and len(cells[0].find_all(["p", "table", *HEADINGS], recursive=False)) > 1:
            cells[0].name = "div"  # a frame around text, not data
            table.replace_with(cells[0].extract())
    semantic = False
    for node in soup.find_all(["table", "ol"]):
        if node.find_parent("table") is not None or node.parent is None:
            continue
        if node.name == "table":
            keep = node.find("table") or node.find(["td", "th"], colspan=True) or node.find(["td", "th"], rowspan=True)
        else:
            keep = node.find(id=lambda value: value and value.startswith(NOTE))
        # Retain spans, nested tables, and footnote anchor IDs as semantic HTML.
        if keep:
            semantic = True
            node.replace_with(_hold("OFFICEBLOCK", _compact_html(node), blocks))
    if semantic:
        warnings += (SEMANTIC_NOTICE,)
    progress.still_working()
    _mark_tasks(soup, held)
    _settle_links(soup, held, brackets)
    _settle_emphasis(soup, held)
    _escape_blocks(soup)
    line_break = "OFFICEBREAK" + uuid4().hex.upper()
    for table in soup.find_all("table"):
        _promote_header_row(table)
        _keep_cell_lines(table, line_break)
    progress.still_working()
    protect_superscripts(soup, held)
    page = BeautifulSoup(str(soup), "html.parser")
    try:
        markdown = BaseMarkdownWriter(bullets="-").convert_soup(page).strip()
    except RecursionError:
        markdown = page.get_text("\n", strip=True)
    markdown = re.sub(r"\n(?:[ \t]*\n){2,}", "\n\n", markdown)  # paragraphs of spaces and line breaks
    # Each run is looked at from its start only: 30,000 spaces took 15 seconds when every one of them was a start.
    markdown = re.sub(f"(?:(?<! ) +)?{line_break} *", line_break, markdown)
    markdown = re.sub(rf"(?<!{line_break})(?:{line_break})+\|", " |", markdown)  # empty lines at the end of a cell
    markdown = markdown.replace(line_break, "<br>")
    markdown = re.sub(r"\n*(OFFICEBLOCK[0-9A-F]{32})\n*", lambda match: "\n\n" + blocks.get(match[1], match[1]) + "\n\n", markdown)

    def shown(match):
        # A link inside superscript is one held piece inside another.
        value = held.get(match.group())
        return match.group() if value is None else INLINE.sub(shown, value)

    return INLINE.sub(shown, markdown).strip("\n"), warnings


def _link_headings(soup, structure, held):
    """Point internal links at Markdown heading anchors; keep an anchor for other targets."""
    headings, used = {}, {}
    for heading in soup.find_all(HEADINGS):
        if heading.find_parent("table") is not None:
            continue
        text = TOKEN_PATTERN.sub(lambda match: structure.label(match.group(), match.string[match.end():]), heading.get_text())
        slug = re.sub(r"[^\w\- ]", "", text.strip().lower()).replace(" ", "-")
        count = used[slug] = used.get(slug, -1) + 1
        headings[heading] = f"{slug}-{count}" if count else slug
    targets = {node["id"]: node for node in soup.find_all("a", id=True) if not node.has_attr("href")}
    kept = set()
    for link in soup.find_all("a", href=re.compile("^#")):
        name = link["href"][1:]
        if name.startswith(NOTE):
            continue
        heading = targets[name].find_parent(HEADINGS) if name in targets else None
        if heading in headings and headings[heading]:
            link["href"] = "#" + headings[heading]
        elif name in targets:
            kept.add(name)
        else:
            link.unwrap()
    for name, node in targets.items():
        if name in kept:
            node.replace_with(_hold("OFFICEINLINE", f'<a id="{html.escape(name)}"></a>', held))
        else:
            node.decompose()


class OfficeConverter:
    def __init__(self, options: ConversionOptions | None = None):
        self.options = options or ConversionOptions()

    def convert(self, source: Path):
        return self._convert_pptx(source) if source.suffix.lower() == ".pptx" else self._convert_docx(source)

    def _convert_pptx(self, source):
        images, held = ImageCollector(), {}

        def picture(shape, data=None, mime=None):
            if data is None:
                data, mime = picture_data(shape)
            if data is None:
                link = next((blip.get(RELATIONSHIPS + "link") for blip in shape._element.iter(DRAWINGML + "blip")), None)
                relation = shape.part.rels.get(link or "")
                if relation is None or not relation.is_external:
                    return "[Image unavailable in source]"
                if url_scheme(relation.target_ref) in {"http", "https"}:
                    writer.warn(REMOTE_PICTURE_WARNING)
                return remote_picture_link(shape._element._nvXxPr.cNvPr.get("descr"), relation.target_ref)
            words = shape._element._nvXxPr.cNvPr
            return images.add(data, mime or "image/png", words.get("descr") or words.get("title") or shape.name)

        def equation(node):
            return _hold("OFFICEINLINE", equation_markdown(node)[0], held)

        deck, warnings = prepare_presentation(source.read_bytes(), self.options.include_hidden)
        # A slide shows the results of a sheet, never its formulas.
        objects = EmbeddedFiles(replace(self.options, spreadsheet_view="cached"))
        writer = SlideWriter(deck, picture, equation, objects)
        sections, names = [], writer.sections()
        for number, slide in enumerate(deck.slides, 1):
            markdown, notices = _to_markdown(BeautifulSoup(writer.slide(slide), "html.parser"), held, brackets=True)
            writer.slide_comments(slide, number)
            name = f"<!-- Section: {html.escape(names[number]).replace('--', '—')} -->\n" if number in names else ""
            sections.append(f"{name}<!-- Slide number: {number} -->\n{markdown}".rstrip())
            for notice in notices:
                writer.warn(notice)
            progress.report(number, len(deck.slides))
        warnings += tuple(writer.warnings + objects.warnings)
        for title, items, notice in (
            ("Headers and footers", map(escape_inline_text, writer.edges), "Slide headers, footers and dates are listed at the end."),
            ("Comments", writer.comments, "Slide comments are listed at the end."),
        ):
            items = list(dict.fromkeys(items))
            if items:
                sections.append(("---\n\n" if len(sections) == len(deck.slides) else "")
                                + f"## {title}\n\n" + "\n".join("- " + item for item in items))
                warnings += (notice,)
        if objects.files:
            sections.append(("---\n\n" if len(sections) == len(deck.slides) else "") + objects.file_list())
        result = ConversionResult(source, "pptx", objects.place("\n\n".join(sections)), warnings, inline_images=tuple(images.images),
                                  replaced_images=frozenset(objects.replaced))
        if self.options.metadata_mode == "embedded":
            package = BytesIO()
            deck.save(package)  # without hidden slides
            result.markdown += "\n\n" + metadata_section(
                "Presentation source structure",
                presentation_structure(package),
                "presentation-structure",
            )
            result.warnings += ("Presentation topology and chart source data are preserved in the source-structure appendix; spatial relationships are not inferred.",)
        return result

    def _convert_docx(self, source):
        images = ImageCollector()

        @mammoth.images.img_element
        def collect_image(image):
            try:
                with image.open() as stream:
                    data = stream.read()
            except (*DAMAGED_PART_ERRORS, KeyError):
                return {"alt": "[Image unavailable in source]"}
            return {"src": images.add(data, image.content_type, image.alt_text or "Word document image")}

        objects = EmbeddedFiles(self.options)
        structure = analyze_docx(source.read_bytes(), include_hidden=self.options.include_hidden, objects=objects, images=images)
        progress.still_working()
        with (BytesIO(structure.package) if structure.package else source.open("rb")) as stream:
            try:
                result = mammoth.convert_to_html(stream, style_map=MAMMOTH_STYLE_MAP, include_embedded_style_map=False, convert_image=collect_image)
            except (*DAMAGED_PART_ERRORS, ExpatError, LookupError, ValueError, TypeError, AttributeError, RecursionError) as exc:  # a broken package
                raise UnsupportedSource(DAMAGED_MESSAGE) from exc
        progress.still_working()
        soup = BeautifulSoup(result.value, "html.parser")
        for node in soup.find_all("img"):
            if not node.get("src"):
                node.replace_with(node.get("alt", ""))
        shown = {node.get("src"): node for node in soup.find_all("img")}
        for index, item in enumerate(images.images):
            node = shown.get(item.token)
            if node is not None:
                images.images[index] = replace(item, html=node.find_parent("table") is not None
                                               or node.find_parent("li", id=re.compile("^(foot|end)note-")) is not None)
                node.replace_with(item.token)
        references, held = {}, {}
        for node in soup.find_all(id=lambda value: value and value.startswith(("footnote-ref-", "endnote-ref-"))):
            if node.parent.name == "sup":
                node = node.parent
            node.replace_with(_hold("OFFICEREFERENCE", str(node), references))
        _link_headings(soup, structure, held)
        markdown, notices = _to_markdown(soup, held)
        markdown = replace_tokens(markdown, references)
        markdown = restore_structure(markdown, structure)
        appendix = "\n\n".join(filter(None, (structure.appendix, objects.file_list())))
        if appendix:
            markdown = markdown.rstrip("\n") + "\n\n---\n\n" + appendix + "\n"
        markdown = objects.place(markdown)
        # Unknown Word style names only mean "rendered as a normal paragraph/run"; they are not content loss.
        warnings = tuple(next((plain for start, plain in PLAIN.items() if message.message.startswith(start)), message.message)
                         for message in result.messages if not HARMLESS.match(message.message))
        warnings += structure.warnings + tuple(objects.warnings) + notices + ((SEMANTIC_NOTICE,) if references else ())
        return ConversionResult(source, "docx", markdown, tuple(dict.fromkeys(warnings)), inline_images=tuple(images.images),
                                replaced_images=frozenset(objects.replaced))
