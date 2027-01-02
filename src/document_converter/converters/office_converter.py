"""Converts Word documents and presentations: mammoth and pptx_reader make HTML of them, and this module the Markdown.

Pieces that are finished Markdown or HTML already, such as links and tables with merged cells, are taken out of the
HTML. A token, a word that nothing on the way changes, holds the place of each until the end. core.router calls
OfficeConverter.
"""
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
from ..core.markdown_escaping import (ENTITY_PATTERN, escape_pattern, escape_inline_text, code_fence, metadata_section,
                                      replace_tokens)
from ..embedded_media.placement import ImageCollector
from .docx_structure import MAMMOTH_STYLE_MAP, analyze_docx, equation_markdown, restore_structure
from .docx_xml import DAMAGED_PART_ERRORS, RELATIONSHIP, TOKEN_PATTERN
from .embedded_files import EmbeddedFiles
from .html_converter import (REMOTE_PICTURE_WARNING, BaseMarkdownWriter, escape_markdown_syntax, remote_picture_link,
                             protect_superscripts, url_scheme)
from .pptx_reader import DRAWINGML, SlideWriter, picture_data, prepare_presentation
from .office_package import DAMAGED_MESSAGE
from .office_structure import presentation_structure

HTML_TABLES_WARNING = "Tables with merged cells and notes were written as HTML."
NOTE_ID_PREFIXES = ("footnote-", "endnote-")
EMPHASIS_TAGS = ["strong", "em", "b", "i", "s"]
HEADING_TAGS = ["h1", "h2", "h3", "h4", "h5", "h6"]
# The tokens for pieces inside a line; those of PRESERVEDSCRIPT come from protect_superscripts.
INLINE_TOKEN_PATTERN = re.compile(r"(?:OFFICEINLINE|PRESERVEDSCRIPT)[0-9A-F]{32}")
# Mammoth reports unknown styles and every drawing detail it skips; none of these hold text.
HARMLESS_MESSAGE_PATTERN = re.compile(
    r"Unrecognised (paragraph|run) style|(Paragraph|Run|Table) style with ID .* was referenced but not defined"
    r"|An unrecognised element was ignored: (v:|office-word:|\{urn:schemas-microsoft-com:|w:tblPrEx|w:smartTagPr"
    r"|w:altChunk|w:perm(?:Start|End)|w:customXml\w+Range|w:separator|w:continuationSeparator)"
    r"|Image of type .* is unlikely to display")  # embedded_media.converter redraws such pictures or names them
# {start of a message of mammoth about lost content: the warning that the reader gets for it}
_MERGED_CELLS_WARNING = "Merged cells of a table may stand as separate cells. Compare it with the document."
WARNING_BY_MESSAGE_START = {
    "A w:sym element": "A symbol of a special font could not be read and was left out.",
    "unexpected non-cell element": _MERGED_CELLS_WARNING,
    "unexpected non-row element": _MERGED_CELLS_WARNING,
}
# The start of a paragraph that Markdown would read as a heading, quote, fence, rule or link definition.
BLOCK_MARKER_PATTERN = re.compile(
    r"^((?:HDMLIST[0-9A-F]{32})?\s*)(#{1,6}(?=\s|$)|>|`{3}|~{3}|\[(?=[^\]]*\]:)|(?:=+|-+)(?=\s*$))")


# Faster styles in mammoth -----------------------------------------------------------------------------------

_find_style_in_map = _DocumentConverter._find_style


def _find_style_once(self, element, element_type):
    """Takes the place of _DocumentConverter._find_style, which tries every rule of the style map for each element.

    Paragraphs and runs that are equal to the rules get the style that was found for the first of them.
    """
    if element_type not in {"paragraph", "run"}:
        return _find_style_in_map(self, element, element_type)
    style_by_key = self.__dict__.setdefault("_style_by_key", {})
    self._search_count = self.__dict__.get("_search_count", 0) + 1
    if self._search_count % 2000 == 0:
        progress.still_working()
    list_level = getattr(element, "numbering", None)
    key = (element_type, element.style_id, element.style_name,
           list_level and (list_level.level_index, list_level.is_ordered))
    if key not in style_by_key:
        style_by_key[key] = _find_style_in_map(self, element, element_type)
    return style_by_key[key]


_DocumentConverter._find_style = _find_style_once


# Tokens -----------------------------------------------------------------------------------------------------

def _add_token(prefix, content, content_by_token):
    """A new token for a piece of finished Markdown or HTML; ``content_by_token`` keeps the piece."""
    token = prefix + uuid4().hex.upper()
    content_by_token[token] = content
    return token


def _restore_tokens(markdown, block_by_token, inline_by_token):
    """The Markdown with the pieces in the place of their tokens, and a blank line around every block."""
    markdown = re.sub(r"\n*(OFFICEBLOCK[0-9A-F]{32})\n*",
                      lambda match: "\n\n" + block_by_token.get(match[1], match[1]) + "\n\n", markdown)

    def restore_inline(match):
        content = inline_by_token.get(match[0])
        if content is None:
            return match[0]
        return INLINE_TOKEN_PATTERN.sub(restore_inline, content)  # superscript can hold the token of a link

    return INLINE_TOKEN_PATTERN.sub(restore_inline, markdown).strip("\n")


# Code, tables and lists -------------------------------------------------------------------------------------

def _store_code_blocks(soup, block_by_token):
    for block in soup.find_all("pre"):
        for line_break in block.find_all("br"):
            line_break.replace_with("\n")
        code = re.sub(r"[ \t]+$", "", block.get_text(), flags=re.M)
        block.replace_with(_add_token("OFFICEBLOCK", code_fence(code).rstrip("\n"), block_by_token))


def _join_lines_of_code_spans(soup):
    """One line only: a second line starting with "<script>" would open an HTML block, backticks or not."""
    for code in soup.find_all("code"):
        for line_break in code.find_all("br"):
            line_break.replace_with(" ")
        for text in code.find_all(string=re.compile(r"[\r\n]")):
            text.replace_with(re.sub(r"[\r\n]+", " ", text))


def _remove_layout_tables(soup):
    """Remove empty tables, and the table around a text that stands in a single cell as in a frame."""
    for table in soup.find_all("table"):
        cells = [cell for cell in table.find_all(["td", "th"]) if cell.find_parent("table") is table]
        if not table.get_text(strip=True) and table.find("input") is None:
            table.decompose()
        elif len(cells) == 1 and len(cells[0].find_all(["p", "table", *HEADING_TAGS], recursive=False)) > 1:
            cells[0].name = "div"
            table.replace_with(cells[0].extract())


def _store_html_blocks(soup, block_by_token):
    """Take out what only HTML can show: merged cells, nested tables, and notes that links lead to. True if any."""
    has_html_blocks = False
    for node in soup.find_all(["table", "ol"]):
        if node.find_parent("table") is not None or node.parent is None:
            continue
        if node.name == "table":
            needs_html = (node.find("table") or node.find(["td", "th"], colspan=True)
                          or node.find(["td", "th"], rowspan=True))
        else:
            needs_html = node.find(id=lambda value: value and value.startswith(NOTE_ID_PREFIXES))
        if needs_html:
            has_html_blocks = True
            node.replace_with(_add_token("OFFICEBLOCK", _compact_html(node), block_by_token))
    return has_html_blocks


def _compact_html(block):
    """The HTML of a table or a list of notes: a line for each row or note, no <p> around a single paragraph."""
    for cell in block.find_all(["td", "th", "li"]):
        children = [child for child in cell.children if isinstance(child, Tag) or child.strip()]
        if len(children) == 1 and children[0].name == "p":
            children[0].unwrap()
    for node in block.find_all(EMPHASIS_TAGS):
        if not node.get_text(strip=True) and node.find("img") is None:
            node.unwrap()
    for checkbox in block.find_all("input"):
        checkbox.replace_with("☑" if checkbox.has_attr("checked") else "☐")
    for text in block.find_all(string=re.compile(r"[ \t\r\n]{2,}")):
        text.replace_with(re.sub(r"[ \t\r\n]+", " ", text))
    for row in block.find_all(["tr", "li"]):
        row.insert_after("\n")
    # A blank line would end the HTML block.
    return re.sub(r"\n\s*\n", "\n", str(block))


def _promote_header_row(table):
    """Use a simple table's first row as its Markdown header.

    Without <th>, the Markdown table writer invents an empty header row and
    demotes the real header to data.
    """
    first_row = table.find("tr")
    if first_row is None:
        return
    for cell in first_row.find_all(["td", "th"], recursive=False):
        cell.name = "th"
        _unwrap_full_bold(cell)


def _unwrap_full_bold(node):
    """Headings and header cells are already emphasized; drop bold that wraps all of them."""
    for bold in node.find_all(["strong", "b"]):
        if bold.get_text(strip=True) == node.get_text(strip=True):
            bold.unwrap()


def _keep_cell_lines(table, line_break_token):
    """Put a token at the end of each line in a cell, which becomes <br>, and escape pipes: one would end the cell."""
    for cell in table.find_all(["td", "th"]):
        blocks = [block for block in cell.find_all(["p", *HEADING_TAGS]) if block.get_text(strip=True)]
        for block in blocks[:-1]:
            block.append(line_break_token)
        for line_break in cell.find_all("br"):
            line_break.replace_with(line_break_token)
        for text in cell.find_all(string=re.compile(r"\|")):
            text.replace_with(text.replace("|", r"\|"))


def _write_line_breaks(markdown, line_break_token):
    """Markdown with <br> for the tokens of _keep_cell_lines, without spaces around it and empty lines after it."""
    # Each run is looked at from its start only: 30,000 spaces took 15 seconds when every one of them was a start.
    markdown = re.sub(f"(?:(?<! ) +)?{line_break_token} *", line_break_token, markdown)
    markdown = re.sub(rf"(?<!{line_break_token})(?:{line_break_token})+\|", " |", markdown)  # at the end of a cell
    return markdown.replace(line_break_token, "<br>")


def _mark_task_items(soup, inline_by_token):
    """Make a task list item of each paragraph that starts with a checkbox."""
    for checkbox in soup.find_all("input", type="checkbox"):
        paragraph, label = checkbox.parent, checkbox.next_sibling
        is_first = not any(str(node).strip() for node in checkbox.previous_siblings)
        if paragraph.name == "p" and is_first and paragraph.get_text(strip=True) \
                and paragraph.find_parent("table") is None:
            checkbox.insert_before(_add_token("OFFICEINLINE", "- ", inline_by_token))
            if type(label) is NavigableString:
                label.replace_with(label.lstrip())


# Bold, italic and strike-through ----------------------------------------------------------------------------

def _protect_emphasis(soup, inline_by_token):
    """Keep emphasis where Markdown would show the asterisks instead: there the HTML tags are written."""
    nodes = soup.find_all(EMPHASIS_TAGS)
    for node in reversed(nodes):  # inner first
        _move_outer_spaces_out(node)
    for node in nodes:
        text = "" if node.decomposed else _written_text(node)
        if not text:
            continue
        ends = ((_outer_char(text, is_last=False), _neighbour_char(node, forward=False)),
                (_outer_char(text, is_last=True), _neighbour_char(node, forward=True)))
        if any(_breaks_marker(inside, outside) for inside, outside in ends):
            node.insert_before(_add_token("OFFICEINLINE", f"<{node.name}>", inline_by_token))
            node.insert_after(_add_token("OFFICEINLINE", f"</{node.name}>", inline_by_token))
            node.unwrap()


def _move_outer_spaces_out(node):
    """Move spaces and line breaks at both ends of an emphasized text out of it; remove it when nothing is left."""
    for is_last, move_out in ((False, node.insert_before), (True, node.insert_after)):
        while node.contents:
            child = node.contents[-1 if is_last else 0]
            if isinstance(child, Tag):
                if child.name != "br" and (child.contents or child.name == "img"):
                    break
                move_out(child.extract())
                continue
            text = str(child)
            kept_text = text.rstrip() if is_last else text.lstrip()
            spaces = text[len(kept_text):] if is_last else text[:len(text) - len(kept_text)]
            if kept_text:
                child.replace_with(kept_text)
            else:
                child.extract()
            if spaces:
                move_out(NavigableString(spaces))
            if kept_text:
                break
    if not node.contents:
        node.decompose()


def _breaks_marker(inside, outside):
    """Whether a marker between these two characters has no effect.

    CommonMark: a marker between a letter and punctuation neither opens nor closes.
    """
    if outside.isspace() or _is_punctuation(outside):
        return False
    return outside == "*" or _is_punctuation(inside)


def _is_punctuation(char):
    """Whether CommonMark counts a character as punctuation; the asterisk, as part of a marker, does not count."""
    return char != "*" and unicodedata.category(char)[0] in "PS"


def _written_text(node):
    """The text of a node, with "<>" around superscript, subscript and code: the Markdown has punctuation there."""
    if not isinstance(node, Tag):
        return str(node)
    return "".join(f"<{text}>" if text.parent.name in {"sup", "sub", "code"} else text for text in node.strings)


def _outer_char(text, is_last):
    """The first or last character of a text in the finished Markdown, in which tokens have become links or tags."""
    if is_last:
        return ")" if re.search(INLINE_TOKEN_PATTERN.pattern + "$", text) else text[-1]
    if text.startswith("HDMLIST"):
        return " "
    return "[" if INLINE_TOKEN_PATTERN.match(text) or text.startswith("HDMMATH") else text[0]


def _neighbour_char(node, forward):
    """The character before or after an inline node in its block, or a space at the edge of the block."""
    while node.parent is not None and node.name not in {"p", "li", "td", "th", "div", "blockquote", *HEADING_TAGS}:
        sibling = node.next_sibling if forward else node.previous_sibling
        while sibling is not None:
            if sibling.name == "br":
                return " "
            text = _written_text(sibling)
            if text:
                # Markers side by side, as in **a***b*, would merge into one.
                if sibling.name in EMPHASIS_TAGS:
                    return "*"
                follows_list_label = not forward and re.search(r"HDMLIST[0-9A-F]{32}$", text)
                return " " if follows_list_label else _outer_char(text, is_last=not forward)
            sibling = sibling.next_sibling if forward else sibling.previous_sibling
        node = node.parent
    return " "


# Links and special characters -------------------------------------------------------------------------------

def _drop_unsafe_links(soup):
    """Keep only the text of links to a network share ("//server") or with an unusual scheme; True if any."""
    has_dropped = False
    for link in soup.find_all("a", href=True):
        address = str(link["href"]).strip()
        if address.startswith("//") or url_scheme(address) not in {"", "http", "https", "mailto"}:
            link.unwrap()
            has_dropped = True
    return has_dropped


def _write_links(soup, inline_by_token, always_use_brackets):
    """Write the links here: the Markdown writer drops mailto and breaks on quotes in addresses.

    The text around them is escaped on the way. ``always_use_brackets`` puts every address in "<>".
    """
    labelled_links = []
    for link in soup.find_all("a", href=True):
        url, label = str(link["href"]).strip(), link.get_text()
        if not label.strip() or not url:
            link.unwrap()
        elif url == "mailto:" + label or url == label and not url.startswith("http"):
            link.replace_with(label)
        elif url == label and not re.search(r"[\s<>]", url):
            link.replace_with(_add_token("OFFICEINLINE", f"<{url}>", inline_by_token))
        else:
            quoted_url = quote(url, safe=":/?#[]@!$&*+,;=%~'()")
            labelled_links.append((link, re.sub(ENTITY_PATTERN, "&amp;", quoted_url)))
    # Superscript is escaped on its own; that with a link in it stays and follows later.
    protect_superscripts(soup, inline_by_token)
    escape_markdown_syntax(soup)
    for link, url in labelled_links:
        for text in link.find_all(string=re.compile(r"[\[\]]")):
            text.replace_with(escape_pattern(r"[\[\]]", text))
        needs_brackets = always_use_brackets or re.search(r"[()]", url)
        target = f"](<{url}>)" if needs_brackets else f"]({url})"
        texts = link.find_all(string=True)
        if texts[0][0].isspace() and texts[0].strip():  # the space belongs before the link
            link.insert_before(" ")
            texts[0].replace_with(texts[0].lstrip())
        link.insert_before(_add_token("OFFICEINLINE", "[", inline_by_token))
        link.insert_after(_add_token("OFFICEINLINE", target, inline_by_token))
        link.unwrap()


def _escape_block_markers(soup):
    """Keep document text such as "# 5" or "[a]: b" from turning into Markdown structure."""
    for block in soup.find_all(["p", "li"]):
        if block.find_parent("table") is not None:
            continue
        line_starts = [block.contents[0]] if block.contents else []
        line_starts += [line_break.next_sibling for line_break in block.find_all("br", recursive=False)]
        for text in line_starts:
            if type(text) is NavigableString and BLOCK_MARKER_PATTERN.match(text):
                text.replace_with(BLOCK_MARKER_PATTERN.sub(r"\1\\\2", text))


# From HTML to Markdown --------------------------------------------------------------------------------------

def _to_markdown(soup, inline_by_token, always_use_brackets=False):
    """(Markdown, warnings) for the HTML of a Word document or a slide.

    ``inline_by_token`` has what the tokens stand for that are in the HTML already; it gets those that are added here.
    """
    block_by_token, warnings = {}, ()
    _store_code_blocks(soup, block_by_token)
    _join_lines_of_code_spans(soup)
    for heading in soup.find_all(HEADING_TAGS):
        _unwrap_full_bold(heading)
    if _drop_unsafe_links(soup):
        warnings += ("Unsupported link scheme removed.",)
    _remove_layout_tables(soup)
    if _store_html_blocks(soup, block_by_token):
        warnings += (HTML_TABLES_WARNING,)
    progress.still_working()
    _mark_task_items(soup, inline_by_token)
    _write_links(soup, inline_by_token, always_use_brackets)
    _protect_emphasis(soup, inline_by_token)
    _escape_block_markers(soup)
    line_break_token = "OFFICEBREAK" + uuid4().hex.upper()
    for table in soup.find_all("table"):
        _promote_header_row(table)
        _keep_cell_lines(table, line_break_token)
    progress.still_working()
    protect_superscripts(soup, inline_by_token)
    markdown = _write_page(soup)
    markdown = _write_line_breaks(markdown, line_break_token)
    return _restore_tokens(markdown, block_by_token, inline_by_token), warnings


def _write_page(soup):
    """The Markdown of the prepared HTML, with the tokens still in it."""
    page = BeautifulSoup(str(soup), "html.parser")
    try:
        markdown = BaseMarkdownWriter(bullets="-").convert_soup(page).strip()
    except RecursionError:  # elements inside each other, a thousand deep
        markdown = page.get_text("\n", strip=True)
    return re.sub(r"\n(?:[ \t]*\n){2,}", "\n\n", markdown)  # paragraphs of spaces and line breaks


# Word documents ---------------------------------------------------------------------------------------------

def _convert_with_mammoth(source, package, images):
    """The result of mammoth: HTML and messages. ``package`` has the rewritten file, or None for the source itself."""

    @mammoth.images.img_element
    def collect_image(image):
        try:
            with image.open() as stream:
                data = stream.read()
        except (*DAMAGED_PART_ERRORS, KeyError):
            return {"alt": "[Image unavailable in source]"}
        return {"src": images.add(data, image.content_type, image.alt_text or "Word document image")}

    with (BytesIO(package) if package else source.open("rb")) as stream:
        try:
            return mammoth.convert_to_html(stream, style_map=MAMMOTH_STYLE_MAP, include_embedded_style_map=False,
                                           convert_image=collect_image)
        except (*DAMAGED_PART_ERRORS, ExpatError, LookupError, ValueError, TypeError, AttributeError,
                RecursionError) as exc:  # a broken package
            raise UnsupportedSource(DAMAGED_MESSAGE) from exc


def _place_picture_tokens(soup, images):
    """Put the token of each picture, or the text for a missing one, in the place of its <img>.

    A picture in a table or a note is marked: what stands there may be written as HTML.
    """
    for node in soup.find_all("img"):
        if not node.get("src"):
            node.replace_with(node.get("alt", ""))
    node_by_token = {node.get("src"): node for node in soup.find_all("img")}
    for index, image in enumerate(images.images):
        node = node_by_token.get(image.token)
        if node is not None:
            is_in_table = node.find_parent("table") is not None
            is_in_note = node.find_parent("li", id=re.compile("^(foot|end)note-")) is not None
            images.images[index] = replace(image, html=is_in_table or is_in_note)
            node.replace_with(image.token)


def _store_note_references(soup):
    """Take the raised numbers that lead to a note out of the HTML: {token: HTML of the number}."""
    reference_by_token = {}
    for node in soup.find_all(id=lambda value: value and value.startswith(("footnote-ref-", "endnote-ref-"))):
        if node.parent.name == "sup":
            node = node.parent
        node.replace_with(_add_token("OFFICEREFERENCE", str(node), reference_by_token))
    return reference_by_token


def _heading_anchors(soup, structure):
    """{heading: the anchor that Markdown viewers give it}; a number tells equal headings apart."""
    anchor_by_heading, last_number_by_slug = {}, {}
    for heading in soup.find_all(HEADING_TAGS):
        if heading.find_parent("table") is not None:
            continue
        text = TOKEN_PATTERN.sub(lambda match: structure.label(match[0], match.string[match.end():]),
                                 heading.get_text())
        slug = re.sub(r"[^\w\- ]", "", text.strip().lower()).replace(" ", "-")
        number = last_number_by_slug[slug] = last_number_by_slug.get(slug, -1) + 1
        anchor_by_heading[heading] = f"{slug}-{number}" if number else slug
    return anchor_by_heading


def _resolve_internal_links(soup, structure, inline_by_token):
    """Point links inside the document at the anchors of headings; keep an anchor of our own for other targets."""
    anchor_by_heading = _heading_anchors(soup, structure)
    target_by_name = {node["id"]: node for node in soup.find_all("a", id=True) if not node.has_attr("href")}
    linked_names = set()  # of targets outside headings
    for link in soup.find_all("a", href=re.compile("^#")):
        name = link["href"][1:]
        if name.startswith(NOTE_ID_PREFIXES):
            continue
        heading = target_by_name[name].find_parent(HEADING_TAGS) if name in target_by_name else None
        if heading in anchor_by_heading and anchor_by_heading[heading]:
            link["href"] = "#" + anchor_by_heading[heading]
        elif name in target_by_name:
            linked_names.add(name)
        else:
            link.unwrap()
    for name, node in target_by_name.items():
        if name in linked_names:
            anchor = f'<a id="{html.escape(name)}"></a>'
            node.replace_with(_add_token("OFFICEINLINE", anchor, inline_by_token))
        else:
            node.decompose()


def _describe_messages(messages):
    """The warnings for what mammoth reports, without what is no loss of content, such as an unknown style name."""
    warnings = []
    for message in (entry.message for entry in messages):
        if not HARMLESS_MESSAGE_PATTERN.match(message):
            warnings.append(next((warning for start, warning in WARNING_BY_MESSAGE_START.items()
                                  if message.startswith(start)), message))
    return tuple(warnings)


# Presentations ----------------------------------------------------------------------------------------------

def _describe_missing_picture(shape, warn):
    """A link to a picture that stands on the web, or what says that the picture is not in the file."""
    link = next((blip.get(RELATIONSHIP + "link") for blip in shape._element.iter(DRAWINGML + "blip")), None)
    relation = shape.part.rels.get(link or "")
    if relation is None or not relation.is_external:
        return "[Image unavailable in source]"
    if url_scheme(relation.target_ref) in {"http", "https"}:
        warn(REMOTE_PICTURE_WARNING)
    return remote_picture_link(shape._element._nvXxPr.cNvPr.get("descr"), relation.target_ref)


def _convert_slides(writer, inline_by_token):
    """The Markdown of each slide, with its number and the name of a section that starts there in comments."""
    slides, name_by_number = [], writer.read_section_names()
    for number, slide in enumerate(writer.deck.slides, 1):
        soup = BeautifulSoup(writer.write_slide(slide), "html.parser")
        markdown, warnings = _to_markdown(soup, inline_by_token, always_use_brackets=True)
        writer.collect_comments(slide, number)
        section = ""
        if number in name_by_number:
            section_name = html.escape(name_by_number[number]).replace("--", "—")  # "--" may not stand in a comment
            section = f"<!-- Section: {section_name} -->\n"
        slides.append(f"{section}<!-- Slide number: {number} -->\n{markdown}".rstrip())
        for warning in warnings:
            writer.warn(warning)
        progress.report(number, len(writer.deck.slides))
    return slides


def _list_at_end(title, items):
    """A section with each text once, or an empty text without any."""
    items = list(dict.fromkeys(items))
    return f"## {title}\n\n" + "\n".join("- " + item for item in items) if items else ""


class OfficeConverter:
    """Converts a .docx or .pptx file to a ConversionResult."""

    def __init__(self, options: ConversionOptions | None = None):
        self.options = options or ConversionOptions()

    def convert(self, source: Path):
        return self._convert_pptx(source) if source.suffix.lower() == ".pptx" else self._convert_docx(source)

    def _convert_pptx(self, source):
        images, inline_by_token = ImageCollector(), {}

        def write_picture(shape, data=None, mime_type=None):
            """The token of a picture; without ``data`` it is the one that the shape itself shows."""
            if data is None:
                data, mime_type = picture_data(shape)
            if data is None:
                return _describe_missing_picture(shape, writer.warn)
            properties = shape._element._nvXxPr.cNvPr
            name = "" if shape.name.startswith("Google Shape;") else shape.name  # Google numbers every shape
            label = properties.get("descr") or properties.get("title") or name or "Picture"
            return images.add(data, mime_type or "image/png", label)

        def write_equation(node):
            markdown, _ = equation_markdown(node)
            return _add_token("OFFICEINLINE", markdown, inline_by_token)

        deck, warnings = prepare_presentation(source.read_bytes(), self.options.include_hidden)
        # A slide shows the results of a sheet, never its formulas.
        embedded_files = EmbeddedFiles(replace(self.options, spreadsheet_view="cached"))
        writer = SlideWriter(deck, write_picture, write_equation, embedded_files)
        sections = _convert_slides(writer, inline_by_token)
        warnings += tuple(writer.warnings + embedded_files.warnings)
        appendix = []
        header_footer_list = _list_at_end("Headers and footers", map(escape_inline_text, writer.header_footer_texts))
        if header_footer_list:
            appendix.append(header_footer_list)
            warnings += ("Slide headers, footers and dates are listed at the end.",)
        comment_list = _list_at_end("Comments", writer.comments)
        if comment_list:
            appendix.append(comment_list)
            warnings += ("Slide comments are listed at the end.",)
        if embedded_files.files:
            appendix.append(embedded_files.file_list())
        if appendix:
            sections.append("---\n\n" + "\n\n".join(appendix))
        result = ConversionResult(source, "pptx", embedded_files.place("\n\n".join(sections)), warnings,
                                  inline_images=tuple(images.images),
                                  replaced_images=frozenset(embedded_files.replaced))
        if self.options.metadata_mode == "embedded":
            self._add_source_structure(result, deck)
        return result

    @staticmethod
    def _add_source_structure(result, deck):
        """Add the shapes, connectors and chart sources of the slides for programs that read the Markdown."""
        package = BytesIO()
        deck.save(package)  # without hidden slides
        result.markdown += "\n\n" + metadata_section(
            "Presentation source structure",
            presentation_structure(package),
            "presentation-structure",
        )
        result.warnings += ("Presentation topology and chart source data are preserved in the source-structure "
                            "appendix; spatial relationships are not inferred.",)

    def _convert_docx(self, source):
        images, embedded_files = ImageCollector(), EmbeddedFiles(self.options)
        structure = analyze_docx(source.read_bytes(), include_hidden=self.options.include_hidden,
                                 objects=embedded_files, images=images)
        progress.still_working()
        mammoth_result = _convert_with_mammoth(source, structure.package, images)
        progress.still_working()
        soup = BeautifulSoup(mammoth_result.value, "html.parser")
        _place_picture_tokens(soup, images)
        reference_by_token, inline_by_token = _store_note_references(soup), {}
        _resolve_internal_links(soup, structure, inline_by_token)
        markdown, markdown_warnings = _to_markdown(soup, inline_by_token)
        markdown = replace_tokens(markdown, reference_by_token)
        markdown = restore_structure(markdown, structure)
        appendix = "\n\n".join(filter(None, (structure.appendix, embedded_files.file_list())))
        if appendix:
            markdown = markdown.rstrip("\n") + "\n\n---\n\n" + appendix + "\n"
        markdown = embedded_files.place(markdown)
        warnings = _describe_messages(mammoth_result.messages) + structure.warnings + tuple(embedded_files.warnings)
        warnings += markdown_warnings
        if reference_by_token:
            warnings += (HTML_TABLES_WARNING,)
        return ConversionResult(source, "docx", markdown, tuple(dict.fromkeys(warnings)),
                                inline_images=tuple(images.images),
                                replaced_images=frozenset(embedded_files.replaced))
