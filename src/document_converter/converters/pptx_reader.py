"""Reads a presentation (.pptx) as HTML: headings, nested lists, tables, charts and diagrams, slide by slide.

office_converter opens the file with prepare_presentation, asks a SlideWriter for the HTML of every slide and makes
Markdown of it. legacy_powerpoint uses the order of shapes, the numbers of lists and the links for .ppt files.
"""
import html
import re
from contextlib import suppress
from functools import lru_cache, partial
from io import BytesIO
from itertools import groupby
from typing import NamedTuple

from lxml import etree

from ..core.markdown_escaping import escape_inline_text, description_without_path
from .docx_numbering import format_list_number, letter_number, roman_number
from .docx_structure import CODE_FONTS, SYMBOL_FONTS, symbol_text
from .docx_xml import COMPATIBILITY, RELATIONSHIP, VML, to_integer, parse_part
from .office_charts import chart_rows, diagram_items, modern_chart_rows
from .embedded_files import linked_file_name

HIDDEN_SLIDES_WARNING = "Hidden slides were skipped: {}"
# Namespaces in the form that stands before the name of an element or attribute: DRAWINGML + "t".
DRAWINGML = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
PRESENTATIONML = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
CHART = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
MODERN_CHART = "{http://schemas.microsoft.com/office/drawing/2014/chartex}"  # the kinds that Office 2016 added
DIAGRAM = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}"
MATH = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
OFFICE = "{urn:schemas-microsoft-com:office:office}"  # the attributes that Office adds to VML drawings
POWERPOINT_2010 = "{http://schemas.microsoft.com/office/powerpoint/2010/main}"
SVG = "{http://schemas.microsoft.com/office/drawing/2016/SVG/main}"
# Shapes with text, pictures, groups and connectors.
SHAPE_TAGS = {PRESENTATIONML + "sp", PRESENTATIONML + "pic", PRESENTATIONML + "grpSp", PRESENTATIONML + "cxnSp"}
CHECK_MARK, CROSS_MARK = "\u2713", "\u2717"
# {any tick or cross that serves as a bullet: the plain one that is written for it}
MARK_BY_SIGN = {
    **dict.fromkeys("\u2713\u2714\u2611\U0001f5f8\U0001f5f9", CHECK_MARK),
    **dict.fromkeys("\u2715\u2716\u2717\u2718\u2612\U0001f5f4\U0001f5f5\U0001f5f6\U0001f5f7", CROSS_MARK),
}
ROW_TOLERANCE_EMU = 100_000  # about 3 mm: shapes that are meant to stand side by side differ by less in height


class AutomaticNumber(NamedTuple):
    """The bullet of a numbered list item."""

    kind: str  # the name in DrawingML, such as "arabicPeriod" or "alphaLcParenR"
    start: int


def _is_true(value):
    return value in {"1", "true", "on"}


# Opening a presentation -------------------------------------------------------------------------------------

def prepare_presentation(data: bytes, include_hidden: bool):
    """(presentation, warnings): a presentation that python-pptx can read in full, without what is hidden.

    A hidden slide stays as an empty one, so that the others keep their numbers.
    """
    from pptx import Presentation  # here: Word and old PowerPoint files use this module without it

    deck = Presentation(BytesIO(data))
    hidden_slide_numbers, has_hidden_shapes, has_lost_ink = [], False, False
    for number, slide in enumerate(deck.slides, 1):
        roots = [slide._element]
        if slide.has_notes_slide:
            roots.append(slide.notes_slide._element)
        for root in roots:
            has_lost_ink = _unwrap_shapes(root) or has_lost_ink
        if include_hidden:
            continue
        if slide._element.get("show") in {"0", "false"}:
            hidden_slide_numbers.append(number)
            _remove_all_shapes(slide)
        else:
            has_hidden_shapes = _remove_hidden_shapes(slide) or has_hidden_shapes
    warnings = ()
    if hidden_slide_numbers:
        warnings += (HIDDEN_SLIDES_WARNING.format(", ".join(map(str, hidden_slide_numbers))),)
    if has_hidden_shapes:
        warnings += ("Hidden slide objects were skipped.",)
    if has_lost_ink:
        warnings += ("Ink drawings without a picture of them were left out.",)
    return deck, warnings


def _unwrap_shapes(root):
    """Put one version of each shape that is stored in several in the place of all; True if ink was left out.

    python-pptx skips shapes with several versions: equations, ink, newer kinds of pictures and charts.
    """
    for wrapper in list(root.iter(COMPATIBILITY + "AlternateContent")):
        parent_tag = wrapper.getparent().tag
        if not (parent_tag.startswith(PRESENTATIONML) or parent_tag == DRAWINGML + "p"):
            continue
        for element in _choose_version(wrapper):
            wrapper.addprevious(element)
        wrapper.getparent().remove(wrapper)
    ink_drawings = list(root.iter(PRESENTATIONML + "contentPart"))
    for drawing in ink_drawings:  # python-pptx fails on it
        drawing.getparent().remove(drawing)
    return bool(ink_drawings)


def _choose_version(wrapper):
    """The elements of the version that SlideWriter can read: the newer one (Choice) or the one for old programs."""
    choice, fallback = wrapper.find(COMPATIBILITY + "Choice"), wrapper.find(COMPATIBILITY + "Fallback")
    if choice is None:
        return [] if fallback is None else list(fallback)
    readable_content = choice.iter(DRAWINGML + "tbl", MODERN_CHART + "chart", MATH + "oMath")
    is_readable = any(child.tag in SHAPE_TAGS for child in choice) or next(readable_content, None) is not None
    if fallback is None:
        return list(choice)
    if not is_readable:
        return list(fallback)
    if next(choice.iter(MODERN_CHART + "chart"), None) is not None:
        return list(choice) + fallback.findall(PRESENTATIONML + "pic")  # the picture shows how the chart looks
    return list(choice)


def _remove_all_shapes(slide):
    shapes = list(slide.shapes)
    if slide.has_notes_slide:
        shapes += list(slide.notes_slide.shapes)
    for shape in shapes:
        shape._element.getparent().remove(shape._element)


def _remove_hidden_shapes(slide):
    """Remove the shapes that the selection pane of PowerPoint hides; True if there was one."""
    has_hidden_shapes = False
    for properties in list(slide._element.iter(PRESENTATIONML + "cNvPr")):
        if _is_true(properties.get("hidden")):
            shape = properties.getparent().getparent()
            shape.getparent().remove(shape)
            has_hidden_shapes = True
    return has_hidden_shapes


# Pictures and texts of shapes -------------------------------------------------------------------------------

def picture_data(shape):
    """(bytes, MIME type) of a picture, or (None, None). An SVG may come without a raster copy."""
    try:
        return shape.image.blob, shape.image.content_type
    except Exception:  # python-pptx: no r:embed, a missing part, an image type it does not know
        pass
    element = shape._element
    for picture in (*element.iter(SVG + "svgBlip"), *element.iter(DRAWINGML + "blip")):  # a video has only the second
        try:
            part = shape.part.related_part(picture.get(RELATIONSHIP + "embed"))
            return part.blob, "image/svg+xml" if picture.tag == SVG + "svgBlip" else part.content_type
        except (KeyError, AttributeError):
            continue
    return None, None


def _find_internal_part(part, relationship_id):
    """The part of the package that a relationship of ``part`` points to, or None."""
    relation = part.rels.get(relationship_id or "")
    return None if relation is None or relation.is_external else relation.target_part


def _is_placeholder(shape):
    """Whether a shape takes its place from the layout, such as a title or the body of a slide."""
    return getattr(shape, "is_placeholder", False)


def _is_hidden(shape):
    """Whether a shape of a layout, or a group around it, is hidden."""
    for node in (shape, *shape.iterancestors(PRESENTATIONML + "grpSp")):
        properties = node.find(f"*/{PRESENTATIONML}cNvPr")
        if properties is not None and _is_true(properties.get("hidden")):
            return True
    return False


def _single_line_text(element):
    """The text of an element in one line, without the number of the slide."""
    text_tag, break_tag = DRAWINGML + "t", DRAWINGML + "br"
    lines = []
    for paragraph in element.iter(DRAWINGML + "p"):
        lines.append("".join(" " if node.tag == break_tag else node.text or ""
                             for node in paragraph.iter(text_tag, break_tag)
                             if node.getparent().get("type") != "slidenum"))
    return " ".join(" ".join(lines).split())


def _decode_symbol(text, font):
    """Unicode for a single sign that is stored as a letter of a symbol font; any other text stays as it is."""
    sign = text.strip()
    if font.title() in SYMBOL_FONTS and re.fullmatch("[!-~\xa1-\xff]", sign):
        return symbol_text(chr(0xF000 + ord(sign)), font)  # where symbol fonts have their signs in Unicode
    return text


# Lists ------------------------------------------------------------------------------------------------------

def _find_level_styles(shape, master, level):
    """The styles that a paragraph of this level inherits, nearest first: of the shape, its layout and the master.

    None stands for a place without a style for the level.
    """
    style_tag = f"{DRAWINGML}lvl{level + 1}pPr"
    styles = []
    holder = shape
    while holder is not None:
        list_styles = holder._element.find(f"{PRESENTATIONML}txBody/{DRAWINGML}lstStyle")
        styles.append(None if list_styles is None else list_styles.find(style_tag))
        holder = getattr(holder, "_base_placeholder", None)
    if _is_placeholder(shape) and master is not None:
        placeholder_type = str(shape._element.ph.get("type", "obj"))
        group = {"title": "titleStyle", "ctrTitle": "titleStyle", "body": "bodyStyle", "subTitle": "bodyStyle",
                 "obj": "bodyStyle"}.get(placeholder_type, "otherStyle")
        styles.append(master.find(f"{PRESENTATIONML}txStyles/{PRESENTATIONML}{group}/{style_tag}"))
    return styles


def _inherit_no_styles(level):
    """Takes the place of _find_level_styles for the cells of a table."""
    return ()


def _find_bullet(paragraph, find_inherited_styles):
    """(level, bullet) of a paragraph. The bullet is None, "bullet", CHECK_MARK, CROSS_MARK or an AutomaticNumber.

    ``find_inherited_styles`` gives the styles that hold for a level, nearest first.
    """
    properties = paragraph.find(DRAWINGML + "pPr")
    level = 0 if properties is None else to_integer(properties.get("lvl"))
    for style in [properties, *find_inherited_styles(level)]:
        for node in style if style is not None else ():
            if node.tag == DRAWINGML + "buNone":
                return level, None
            if node.tag in {DRAWINGML + "buChar", DRAWINGML + "buBlip"}:
                font = style.find(DRAWINGML + "buFont")
                sign = _decode_symbol(node.get("char", ""), "" if font is None else font.get("typeface", ""))
                return level, MARK_BY_SIGN.get(sign, "bullet")
            if node.tag == DRAWINGML + "buAutoNum":
                return level, AutomaticNumber(node.get("type", "arabicPeriod"), to_integer(node.get("startAt"), 1))
    return level, None


def _has_ticks_and_crosses(paragraphs, find_inherited_styles):
    """Whether a list has both ticks and crosses. Only there they say something; else they are mere bullets."""
    return {CHECK_MARK, CROSS_MARK} <= {_find_bullet(paragraph, find_inherited_styles)[1] for paragraph in paragraphs}


def _is_code_line(paragraph):
    """Whether all the text of a paragraph is set in a font for code."""
    fonts = [run.find(f"{DRAWINGML}rPr/{DRAWINGML}latin") for run in paragraph.findall(DRAWINGML + "r")
             if (run.findtext(DRAWINGML + "t") or "").strip()]
    return bool(fonts) and all(font is not None and font.get("typeface", "").lower() in CODE_FONTS for font in fonts)


def list_number_text(kind, value):
    """The number of a list item as the slide shows it, such as "a) " or "IV. "."""
    if kind.startswith("circle"):
        return format_list_number(value, "decimalEnclosedCircle") + " "
    if kind.startswith("roman"):
        number = roman_number(value)
    elif kind.startswith("alpha"):
        number = letter_number(value)
    else:
        number = str(value)
    if "Uc" in kind:
        number = number.upper()
    return number + (". " if "Period" in kind else ") ")


class _TextBodyWriter:
    """Collects the HTML of the paragraphs of a text body, and opens and closes the nested lists."""

    def __init__(self):
        self.output = []
        self.open_lists = []  # (level, tag), the outermost first; the last item of each is open too
        self.bullet_by_level = {}
        self.item_count_by_level = {}

    def close_lists(self, level=-1):
        """Close the lists below this level; without one all of them."""
        while self.open_lists and self.open_lists[-1][0] > level:
            _, tag = self.open_lists.pop()
            self.output.append(f"</li></{tag}>")

    def add_paragraph(self, content):
        self.close_lists()
        self.output.append(f"<p>{content}</p>")

    def add_code_line(self, content):
        """Add a line of code; lines that follow each other share a block."""
        self.close_lists()
        if self.output and self.output[-1] == "</pre>":
            self.output[-1] = "\n"
        else:
            self.output.append("<pre>")
        self.output += [content, "</pre>"]

    def add_list_item(self, level, bullet, content):
        """Add an item; its bullet is "bullet" or an AutomaticNumber. The item stays open for a list inside it."""
        is_numbered = isinstance(bullet, AutomaticNumber)
        # Markdown has only 1, 2, 3: any other number becomes a part of the text.
        has_number_in_text = is_numbered and bullet.kind.startswith(("alpha", "roman", "circle"))
        tag = "ol" if is_numbered and not has_number_in_text else "ul"
        self.close_lists(level)
        if self.open_lists and self.open_lists[-1][0] == level:
            self.output.append("</li>")
            if self.bullet_by_level[level] != bullet:  # another kind of number, or another start
                _, previous_tag = self.open_lists.pop()
                self.output.append(f"</{previous_tag}>")
        if not self.open_lists or self.open_lists[-1][0] < level:
            self.output.append(f'<ol start="{bullet.start}">' if tag == "ol" else "<ul>")
            self.open_lists.append((level, tag))
            self.item_count_by_level[level] = 0
        self.bullet_by_level[level] = bullet
        if has_number_in_text:
            content = list_number_text(bullet.kind, bullet.start + self.item_count_by_level[level]) + content
            self.item_count_by_level[level] += 1
        self.output.append(f"<li>{content}")


# HTML -------------------------------------------------------------------------------------------------------

def join_inline_pieces(pieces):
    """The HTML of a paragraph from its (tags, address, HTML) pieces.

    Neighbours share a tag, so a raised or italic letter stays inside its bold phrase.
    """
    output = ""
    for url, pieces_of_link in groupby(pieces, lambda piece: piece[1]):
        content = _nest_tags(list(pieces_of_link), ["strong", "em", "s", "sup", "sub"])
        output += f'<a href="{html.escape(url)}">{content}</a>' if url and content.strip() else content
    return output


def _nest_tags(pieces, possible_tags):
    """The HTML of pieces with one address; each of ``possible_tags`` spans as many neighbours as have it."""
    output, start = "", 0
    while start < len(pieces):
        tags, _, content = pieces[start]
        end_by_tag = {}
        for tag in possible_tags:
            if tag in tags:
                end_by_tag[tag] = next((index for index in range(start, len(pieces)) if tag not in pieces[index][0]),
                                       len(pieces))
        if not end_by_tag:
            output += content
            start += 1
            continue
        outer_tag = max(end_by_tag, key=end_by_tag.get)  # the tag that goes on longest is around the others
        inner_tags = [tag for tag in possible_tags if tag != outer_tag]
        end = end_by_tag[outer_tag]
        output += f"<{outer_tag}>{_nest_tags(pieces[start:end], inner_tags)}</{outer_tag}>"
        start = end
    return output


def _html_table(rows):
    """A table of plain texts."""
    lines = ("".join(f"<td>{html.escape(value, quote=False)}</td>" for value in row) for row in rows)
    return "<table>" + "".join(f"<tr>{line}</tr>" for line in lines) + "</table>"


def _html_outline(items):
    """Nested lists from (level, text) pairs; a level never goes more than one step deeper than the one before."""
    output, open_level = "", -1
    for level, text in items:
        level = min(level, open_level + 1)
        if level > open_level:
            output += "<ul>"
        else:
            output += "</li></ul>" * (open_level - level) + "</li>"
        output += "<li>" + html.escape(text, quote=False)
        open_level = level
    return output + "</li></ul>" * (open_level + 1)


def _chart_heading(title):
    return "<h3>Chart" + (": " + html.escape(title, quote=False) if title else "") + "</h3>"


def _modern_chart_title(title):
    """The text of a title element of a modern chart: typed, or else the stored value of a cell."""
    typed_text = "".join(node.text or "" for node in title.iter(DRAWINGML + "t"))
    cell_text = title.findtext(f".//{MODERN_CHART}v") or ""
    return " ".join(typed_text.split() or cell_text.split())


def safe_web_address(url):
    """A paragraph with a link to this address; for a path on somebody's computer only the name of the file."""
    if description_without_path(url) != url:
        return f"<p>{html.escape(f'[Linked file: {linked_file_name(url)}]', quote=False)}</p>"
    return f'<p><a href="{html.escape(url)}">{html.escape(url, quote=False)}</a></p>'


class SlideWriter:
    """Writes the slides of a presentation as HTML, and collects what goes to the end of the document.

    ``write_picture`` gives the token for a picture shape, and ``write_equation`` the one for an equation.
    ``embedded_files`` is an EmbeddedFiles, which converts the files inside the presentation.
    """

    def __init__(self, deck, write_picture, write_equation, embedded_files):
        self.deck = deck
        self.write_picture = write_picture
        self.write_equation = write_equation
        self.embedded_files = embedded_files
        self.header_footer_texts = []  # with the texts that a layout puts on every slide
        self.comments = []
        self.warnings = []
        self.written_graphics = set()  # names of chart and diagram parts; the same one is not written twice
        self.read_layouts = set()  # names of layout and master parts whose texts are collected
        self.shape_address = None  # what a click on the shape opens that is being written

    def warn(self, message):
        if message not in self.warnings:
            self.warnings.append(message)

    # Text

    def write_inline(self, paragraph, part, plain=False):
        """The inline HTML of a paragraph; ``plain`` leaves out bold, italic and strike-through."""
        pieces = []
        for node in paragraph.iter(DRAWINGML + "r", DRAWINGML + "br", DRAWINGML + "fld",
                                   MATH + "oMathPara", MATH + "oMath"):
            if node.tag == DRAWINGML + "br":
                pieces.append(((), None, "<br>"))
            elif node.tag in {MATH + "oMathPara", MATH + "oMath"}:
                is_written_with_parent = node.tag == MATH + "oMath" and node.getparent().tag == MATH + "oMathPara"
                if not is_written_with_parent:
                    pieces.append(((), None, html.escape(self.write_equation(node), quote=False)))
            else:
                pieces.append(self.read_run(node, part, plain))
        return join_inline_pieces(pieces)

    def read_run(self, run, part, plain):
        """(tags, address, HTML) of a run of text or of a field."""
        text = run.findtext(DRAWINGML + "t") or ""
        properties = run.find(DRAWINGML + "rPr")
        tags, url = [], None
        if properties is not None:
            fonts = [font.get("typeface", "") for font in properties.iter(DRAWINGML + "sym", DRAWINGML + "latin")]
            symbol_font = properties.find(DRAWINGML + "sym")
            if symbol_font is not None and not text.isascii():
                text = _decode_symbol(text, symbol_font.get("typeface", ""))  # an arrow that is stored as a letter
            text = symbol_text(text, *fonts)
            baseline_shift = int(re.match(r"-?\d+|", properties.get("baseline", "")).group() or 0)
            if baseline_shift and text.strip():
                tags.append("sup" if baseline_shift > 0 else "sub")
            if not plain:
                if _is_true(properties.get("b")):
                    tags.append("strong")
                if _is_true(properties.get("i")):
                    tags.append("em")
                if properties.get("strike", "noStrike") != "noStrike":
                    tags.append("s")
            url = self.find_link_address(properties, part)
        return tuple(tags), url or self.shape_address, html.escape(text, quote=False).replace("\v", "<br>")

    def write_text_body(self, body, shape, part):
        """The paragraphs, nested lists and code blocks of the text in a shape."""
        master = None
        with suppress(KeyError):
            master = getattr(getattr(part, "slide_layout", None), "slide_master", None)
        find_inherited_styles = lru_cache(None)(
            partial(_find_level_styles, shape, None if master is None else master._element))
        paragraphs = body.findall(DRAWINGML + "p")
        marks_have_meaning = _has_ticks_and_crosses(paragraphs, find_inherited_styles)
        writer = _TextBodyWriter()
        for paragraph in paragraphs:
            content = self.write_inline(paragraph, part)
            is_blank = not re.sub(r"<br>|\s", "", content)
            if is_blank:
                continue
            level, bullet = _find_bullet(paragraph, find_inherited_styles)
            if bullet in {CHECK_MARK, CROSS_MARK}:
                if marks_have_meaning:
                    content = f"{bullet} {content}"
                bullet = "bullet"
            if bullet is not None:
                writer.add_list_item(level, bullet, content)
            elif _is_code_line(paragraph):
                writer.add_code_line(self.write_inline(paragraph, part, plain=True))
            else:
                writer.add_paragraph(content)
        writer.close_lists()
        return "".join(writer.output)

    def write_plain_text(self, root):
        """The text of a damaged slide or shape, without its layout."""
        self.warn("Parts of this presentation are damaged; the text of some slides stands without its layout.")
        lines = ("".join(node.text or "" for node in paragraph.iter(DRAWINGML + "t")).strip()
                 for paragraph in root.iter(DRAWINGML + "p"))
        return "".join(f"<p>{html.escape(line, quote=False)}</p>" for line in lines if line)

    def write_table(self, table, part):
        marks_have_meaning = _has_ticks_and_crosses(table.iter(DRAWINGML + "p"), _inherit_no_styles)
        rows = ""
        for row in table.findall(DRAWINGML + "tr"):
            cells = ""
            for cell in row.findall(DRAWINGML + "tc"):
                is_covered_by_merged_cell = _is_true(cell.get("hMerge")) or _is_true(cell.get("vMerge"))
                if not is_covered_by_merged_cell:
                    cells += self.write_table_cell(cell, part, marks_have_meaning)
            rows += f"<tr>{cells}</tr>"
        return f"<table>{rows}</table>"

    def write_table_cell(self, cell, part, marks_have_meaning):
        """A cell with a paragraph for each line; numbers, and ticks and crosses with a meaning, stand in the text."""
        spans = ""
        for html_name, name in (("colspan", "gridSpan"), ("rowspan", "rowSpan")):
            if to_integer(cell.get(name)) > 1:
                spans += f' {html_name}="{cell.get(name)}"'
        body = cell.find(DRAWINGML + "txBody")
        content, item_index, previous_bullet = "", 0, None
        for paragraph in () if body is None else body.findall(DRAWINGML + "p"):
            text = self.write_inline(paragraph, part)
            if not text.strip():
                continue
            _, bullet = _find_bullet(paragraph, _inherit_no_styles)
            if isinstance(bullet, AutomaticNumber):
                item_index = item_index + 1 if bullet == previous_bullet else 0
                text = list_number_text(bullet.kind, bullet.start + item_index) + text
            elif marks_have_meaning and bullet in {CHECK_MARK, CROSS_MARK}:
                text = f"{bullet} {text}"
            previous_bullet = bullet
            content += f"<p>{text}</p>"
        return f"<td{spans}>{content}</td>"

    # Charts, diagrams and embedded objects

    def write_graphic_frame(self, shape, part):
        """A table, chart, diagram or embedded object, or the bare text of anything else."""
        element = shape._element
        table = element.find(f".//{DRAWINGML}tbl")
        if table is not None:
            return self.write_table(table, part)
        modern_chart = element.find(f".//{MODERN_CHART}chart")
        if modern_chart is not None:
            return self.write_modern_chart(modern_chart, part)
        chart = element.find(f".//{CHART}chart")
        if chart is not None:
            return self.write_chart(chart, part)
        diagram = element.find(f".//{DIAGRAM}relIds")
        if diagram is not None:
            return self.write_diagram(diagram, part)
        embedded_object = element.find(f".//{PRESENTATIONML}oleObj")
        if embedded_object is not None:
            return self.write_embedded_object(embedded_object, shape, part)
        if any((node.text or "").strip() for node in element.iter(DRAWINGML + "t")):
            return "".join(f"<p>{self.write_inline(paragraph, part)}</p>"
                           for paragraph in element.iter(DRAWINGML + "p"))
        self.warn("Some slide graphics have no readable text and were left out.")
        return ""

    def is_written_before(self, graphic_part):
        """Whether an earlier slide has this chart or diagram already; it counts as written from here on."""
        if graphic_part is None:
            return False
        if graphic_part.partname in self.written_graphics:
            return True
        self.written_graphics.add(graphic_part.partname)
        return False

    def write_chart(self, reference, part):
        """The title of a chart, its values as a table, and the texts that were drawn on it."""
        chart_part = _find_internal_part(part, reference.get(RELATIONSHIP + "id"))
        if self.is_written_before(chart_part):
            return "<p>[Same chart as before]</p>"
        title, rows = ("", []) if chart_part is None else chart_rows(parse_part(chart_part.blob))
        if not rows:
            self.warn("A chart without stored values was left out.")
        values = _html_table(rows) if rows else "<p>[Chart data unavailable]</p>"
        return _chart_heading(title) + values + self.write_texts_on_chart(chart_part)

    @staticmethod
    def write_texts_on_chart(chart_part):
        """The text boxes that were drawn on a chart."""
        texts = []
        for relation in () if chart_part is None else chart_part.rels.values():
            if not relation.is_external and relation.reltype.endswith("/chartUserShapes"):
                drawing = parse_part(relation.target_part.blob)
                texts += [_single_line_text(shape) for shape in drawing.iter("{*}txBody")]
        return "".join(f"<p>{html.escape(text, quote=False)}</p>" for text in texts if text)

    def write_modern_chart(self, reference, part):
        """A waterfall, treemap, funnel or other chart of Office 2016."""
        chart_part = _find_internal_part(part, reference.get(RELATIONSHIP + "id"))
        root = None if chart_part is None else parse_part(chart_part.blob)
        rows = []
        with suppress(TypeError, ValueError):  # a point without its number
            rows = [] if root is None else modern_chart_rows(root)
        if not rows:
            self.warn("A chart without stored values was left out.")
            return ""
        titles = filter(None, map(_modern_chart_title, root.iter(MODERN_CHART + "title")))
        name_path = f".//{MODERN_CHART}series/{MODERN_CHART}tx//{MODERN_CHART}v"
        series_names = [name.text for name in root.iterfind(name_path) if name.text]
        column_count = max(map(len, rows))
        header = ["Category"] * (column_count - 1) + [", ".join(series_names) or "Value"]
        return _chart_heading("; ".join(titles)) + _html_table([header, *rows])

    def write_diagram(self, reference, part):
        """The texts of a SmartArt diagram as nested lists, and the addresses that it links to."""
        diagram_part = _find_internal_part(part, reference.get(RELATIONSHIP + "dm"))
        if self.is_written_before(diagram_part):
            return "<p>[Same diagram as before]</p>"
        root = None if diagram_part is None else parse_part(diagram_part.blob)
        items = [] if root is None else diagram_items(root)
        if not items:
            self.warn("A SmartArt diagram without readable text was left out.")
        addresses = () if root is None else dict.fromkeys(
            self.find_link_address(link.getparent(), diagram_part) for link in root.iter(DRAWINGML + "hlinkClick"))
        return _html_outline(items) + "".join(safe_web_address(address) for address in addresses if address)

    def write_embedded_object(self, node, shape, part):
        """An object of another program: its own content, else its preview picture, else its name."""
        program = node.get("progId") or ""
        picture, mime_type = self.find_preview_picture(node, shape, part)

        def write_preview():
            """Called only where the picture is shown: each call adds it to the pictures of the document."""
            return f"<p>{self.write_picture(shape, picture, mime_type)}</p>" if picture else ""

        relation = part.rels.get(node.get(RELATIONSHIP + "id") or "")
        has_external_file = relation is not None and relation.is_external
        if node.find(PRESENTATIONML + "link") is not None or has_external_file:
            file_name = linked_file_name(relation.target_ref) if has_external_file else "unknown"
            return write_preview() + f"<p>{html.escape(f'[Linked file: {file_name}]')}</p>"
        is_icon = _is_true(node.get("showAsIcon"))
        data = b"" if relation is None else relation.target_part.blob
        embedded_file = self.embedded_files.add(data, program, is_icon)
        if embedded_file is None:
            object_name = program or node.get("name") or "unknown"
            return write_preview() or f"<p>{html.escape(f'[Embedded object: {object_name}]')}</p>"
        label, token, is_converted = embedded_file
        output = f"<p><em>{label}</em></p><p>{token}</p>" if token else f"<p>{html.escape(label)}</p>"
        preview_shows_more = "Chart" in program or not (is_converted or is_icon)  # than the numbers or the name
        if preview_shows_more:
            return write_preview() + output
        if picture:
            self.embedded_files.replace_picture(picture)
        return output

    @staticmethod
    def find_preview_picture(node, shape, part):
        """(bytes, MIME type) of the picture that stands for an embedded object, or (None, None)."""
        from pptx.shapes.picture import Picture

        for picture in shape._element.iter(PRESENTATIONML + "pic"):
            data, mime_type = picture_data(Picture(picture, shape._parent))
            if data:
                return data, mime_type
        try:
            return _find_vml_picture(node.get("spid"), part)
        except Exception:  # a damaged drawing costs the picture, not the slide
            return None, None

    # Shapes

    def write_shape(self, shape, part):
        """The HTML of a shape, or its bare text when a damaged file lost what python-pptx needs to read it."""
        from pptx.exc import InvalidXmlError
        try:
            return self.write_intact_shape(shape, part)
        except (AttributeError, KeyError, TypeError, ValueError, InvalidXmlError):
            return self.write_plain_text(shape._element)

    def write_intact_shape(self, shape, part):
        tag = shape._element.tag
        if tag == PRESENTATIONML + "pic":
            return self.write_picture_shape(shape, part)
        if tag == PRESENTATIONML + "graphicFrame":
            content = self.write_graphic_frame(shape, part)
        elif tag == PRESENTATIONML + "grpSp":
            content = "".join(self.write_shape(child, part) for child in shapes_in_reading_order(shape.shapes))
        else:
            return self.write_text_shape(shape, part)
        return self.write_alternative_text(shape) + content + self.write_shape_link(shape, part)

    def write_picture_shape(self, shape, part):
        """A picture, or the picture that stands for a video or a sound, with what it links to."""
        url, content = self.find_shape_address(shape, part), self.write_picture(shape)
        for media in shape._element.iterfind(f".//{PRESENTATIONML}nvPr/*[@{RELATIONSHIP}link]"):
            relation = part.rels.get(media.get(RELATIONSHIP + "link"))
            if relation is None or not relation.is_external:
                self.warn("Embedded audio and video were left out.")
            elif relation.target_ref.lower().startswith(("http://", "https://")):
                url = url or relation.target_ref
            else:
                content += html.escape(f" [Linked file: {linked_file_name(relation.target_ref)}]")
        return f'<p><a href="{html.escape(url)}">{content}</a></p>' if url else f"<p>{content}</p>"

    def write_text_shape(self, shape, part):
        """A shape that can hold text; headers and footers are only collected."""
        body = shape._element.find(PRESENTATIONML + "txBody")
        has_text = body is not None and any((node.text or "").strip()
                                            for node in body.iter(DRAWINGML + "t", MATH + "t"))
        if not has_text:  # such as a button
            return (self.write_fill_picture(shape, part) + self.write_alternative_text(shape)
                    + self.write_shape_link(shape, part))
        placeholder_type = shape._element.ph.get("type") if _is_placeholder(shape) else None
        if placeholder_type == "sldNum":
            text = "".join(node.text or "" for node in body.iter(DRAWINGML + "t"))
            if re.fullmatch(r"\W*\d*\W*", text):
                return ""  # the comment before each slide has the number already
        if placeholder_type in {"ftr", "dt", "hdr"}:  # a footer, a date or a header
            self.collect_header_footer_text(body)
            return ""
        self.shape_address = self.find_shape_address(shape, part)
        try:
            return self.write_fill_picture(shape, part) + self.write_text_body(body, shape, part)
        finally:
            self.shape_address = None

    def collect_header_footer_text(self, element):
        text = _single_line_text(element)
        if text:
            self.header_footer_texts.append(text)

    def find_shape_address(self, shape, part):
        """The address that a click on the whole shape opens, or None."""
        properties = shape._element.find(f"*/{PRESENTATIONML}cNvPr")
        return None if properties is None else self.find_link_address(properties, part)

    @staticmethod
    def find_link_address(properties, part):
        """The address that opens with a click on this text or shape, or with the mouse over it; None without one."""
        for kind in ("hlinkClick", "hlinkMouseOver", "hlinkHover"):
            link = properties.find(DRAWINGML + kind)
            relation = None if link is None else part.rels.get(link.get(RELATIONSHIP + "id") or "")
            if relation is not None and relation.is_external:
                return relation.target_ref
        return None

    def write_shape_link(self, shape, part):
        """A paragraph with the address that a click on the shape opens, for shapes whose content cannot be a link."""
        url = self.find_shape_address(shape, part)
        return safe_web_address(url) if url else ""

    @staticmethod
    def write_alternative_text(shape):
        """The alternative text that a person wrote for a drawing."""
        properties = shape._element.find(f"*/{PRESENTATIONML}cNvPr")
        description = "" if properties is None else description_without_path(properties.get("descr") or "")
        text = " ".join(description.split())
        is_embedded_object = shape._element.find(f".//{PRESENTATIONML}oleObj") is not None
        if not text or "automatically generated" in text or is_embedded_object:
            return ""
        return f"<p>{html.escape(f'[Alternative text: {text}]', quote=False)}</p>"

    def write_fill_picture(self, shape, part):
        """The picture that fills a shape; a tiled one is only a pattern."""
        fill = shape._element.find(f"{PRESENTATIONML}spPr/{DRAWINGML}blipFill")
        if fill is None or fill.find(DRAWINGML + "tile") is not None:
            return ""
        picture = fill.find(DRAWINGML + "blip")
        picture_part = None if picture is None else _find_internal_part(part, picture.get(RELATIONSHIP + "embed"))
        if picture_part is None:
            return ""
        return f"<p>{self.write_picture(shape, picture_part.blob, picture_part.content_type)}</p>"

    # Slides

    def write_slide(self, slide):
        """The HTML of a slide, or its bare text when a damaged file lost what python-pptx needs to place shapes."""
        from pptx.exc import InvalidXmlError
        try:
            return self.write_intact_slide(slide)
        except (AttributeError, KeyError, TypeError, ValueError, InvalidXmlError):
            notes = ""
            with suppress(KeyError, InvalidXmlError):
                if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
                    notes = self.write_plain_text(slide.notes_slide.notes_text_frame._txBody)
            return self.write_plain_text(slide._element) + ("<h3>Notes:</h3>" + notes if notes else "")

    def write_intact_slide(self, slide):
        """The titles of a slide, then its other shapes in reading order, then its notes."""
        self.collect_layout_texts(slide)
        shapes = shapes_in_reading_order(slide.shapes)
        titles = [shape for shape in shapes if _is_placeholder(shape)
                  and shape._element.ph.get("type") in {"title", "ctrTitle"} and shape.has_text_frame]
        layout = self.find_layout(slide)
        if layout is not None and layout._element.get("type") == "twoTxTwoObj":
            # A comparison of two columns: each heading is read with its content, not both headings first.
            placeholders = iter(slide.placeholders)
            shapes = [next(placeholders) if _is_placeholder(shape) else shape for shape in shapes]
        output = "".join(self.write_title(title, slide.part) for title in titles)
        output += "".join(self.write_shape(shape, slide.part) for shape in shapes if shape not in titles)
        return output + self.write_notes(slide)

    def write_title(self, title, part):
        """The title of a slide as a heading of one line."""
        self.shape_address = self.find_shape_address(title, part)
        try:
            lines = [self.write_inline(paragraph, part, plain=True).replace("<br>", " ")
                     for paragraph in title._element.iter(DRAWINGML + "p")]
        finally:
            self.shape_address = None
        heading = " ".join(lines).strip()
        return f"<h1>{heading}</h1>" if heading else ""

    def write_notes(self, slide):
        """The speaker notes of a slide, with the shapes that stand on the page of the notes."""
        if not slide.has_notes_slide:
            return ""
        notes_slide = slide.notes_slide
        part = notes_slide.part
        for shape in notes_slide.placeholders:
            if shape._element.ph.get("type") in {"hdr", "ftr", "dt"}:
                self.write_shape(shape, part)  # this only collects the text
        text_frame = notes_slide.notes_text_frame
        notes = ""
        if text_frame is not None:
            notes = self.write_text_body(text_frame._txBody, notes_slide.notes_placeholder, part)
        notes += "".join(self.write_shape(shape, part) for shape in shapes_in_reading_order(notes_slide.shapes)
                         if not shape.is_placeholder)
        return "<h3>Notes:</h3>" + notes if notes else ""

    @staticmethod
    def find_layout(slide):
        try:
            return slide.slide_layout
        except KeyError:  # a damaged file lost the link to it
            return None

    def collect_layout_texts(self, slide):
        """Collect the text that the layout and the master put on every slide, such as "Confidential"."""
        layout = self.find_layout(slide)
        if layout is None or not _is_true(slide._element.get("showMasterSp", "1")):
            return
        sources = [layout]
        if _is_true(layout._element.get("showMasterSp", "1")):
            with suppress(KeyError):
                sources.append(layout.slide_master)
        for source in sources:
            if source.part.partname in self.read_layouts:
                continue
            self.read_layouts.add(source.part.partname)
            for shape in source._element.iter(PRESENTATIONML + "sp", PRESENTATIONML + "graphicFrame"):
                is_placeholder = shape.find(f".//{PRESENTATIONML}nvPr/{PRESENTATIONML}ph") is not None
                if not is_placeholder and not _is_hidden(shape):
                    self.collect_header_footer_text(shape)

    # The whole presentation

    def read_section_names(self):
        """{number of a slide: name of the section that starts there}, without the names that PowerPoint gives."""
        number_by_id = {str(slide.slide_id): number for number, slide in enumerate(self.deck.slides, 1)}
        name_by_number = {}
        for section in self.deck.part._element.iter(POWERPOINT_2010 + "section"):
            slide_ids = (node.get("id") for node in section.iter(POWERPOINT_2010 + "sldId"))
            first_number = next((number_by_id[slide_id] for slide_id in slide_ids if slide_id in number_by_id), None)
            name = section.get("name")
            is_named_by_author = (name or "").strip() not in {"", "Default Section", "Untitled Section"}
            if first_number and is_named_by_author:
                name_by_number[first_number] = name
        return name_by_number

    def collect_comments(self, slide, number):
        """Collect the comments on a slide and the replies to them, with their authors."""
        author_by_id = self.read_comment_authors()
        for relation in slide.part.rels.values():
            if relation.is_external or not relation.reltype.lower().endswith("/comments"):
                continue
            for node in parse_part(relation.target_part.blob).iter():
                name = etree.QName(node).localname if isinstance(node.tag, str) else ""
                if name not in {"cm", "reply"}:
                    continue
                text = " ".join(_single_line_text(child) or child.text or "" for child in node
                                if etree.QName(child).localname in {"text", "txBody"})
                author = author_by_id.get(node.get("authorId"))
                if text.strip():
                    self.comments.append(f"Slide {number}" + (f" ({escape_inline_text(author)})" if author else "")
                                         + ": " + escape_inline_text(text))

    def read_comment_authors(self):
        """{id: name} of the people who wrote comments."""
        name_by_id = {}
        for relation in self.deck.part.rels.values():
            if not relation.is_external and relation.reltype.lower().endswith(("/commentauthors", "/authors")):
                name_by_id = {node.get("id"): node.get("name") for node in parse_part(relation.target_part.blob)
                              if node.get("name")}
        return name_by_id


def _find_vml_picture(shape_id, part):
    """(bytes, MIME type) of the picture with this shape id in the VML drawings of a slide, or (None, None).

    PowerPoint 2007 keeps the preview pictures of embedded objects there.
    """
    for relation in part.rels.values():
        if relation.is_external or not relation.reltype.endswith("/vmlDrawing"):
            continue
        drawing_part = relation.target_part
        for outline in parse_part(drawing_part.blob).iter(VML + "shape"):
            picture = outline.find(VML + "imagedata")
            if picture is not None and shape_id in {outline.get("id"), outline.get(OFFICE + "spid")}:
                picture_part = drawing_part.rels[picture.get(OFFICE + "relid")].target_part
                return picture_part.blob, picture_part.content_type
    return None, None


def shapes_in_reading_order(shapes):
    """Top to bottom, then left to right among shapes that start at about the same height."""
    shapes = sorted(shapes, key=lambda shape: (shape.top is not None, shape.top or 0))  # those without a place first
    position_by_id, row_number, row_top = {}, 0, None
    for shape in shapes:
        top = shape.top or 0
        if row_top is None or top - row_top > ROW_TOLERANCE_EMU:
            row_number, row_top = row_number + 1, top
        position_by_id[id(shape)] = (row_number, shape.left or 0)
    return sorted(shapes, key=lambda shape: position_by_id[id(shape)])
