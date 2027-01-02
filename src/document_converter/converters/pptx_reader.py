"""Read a presentation as semantic HTML: headings, nested lists, tables, charts and diagrams."""
import html
import re
from contextlib import suppress
from functools import lru_cache, partial
from io import BytesIO
from itertools import groupby

from lxml import etree

from ..core.markdown_escaping import escape_inline_text, description_without_path
from .docx_structure import CODE_FONTS, SYMBOL_FONTS, VML, format_list_number, to_integer, letter_number, parse_part, roman_number, chart_rows, diagram_items, symbol_text
from .embedded_files import linked_file_name
from .office_structure import modern_chart_rows

HIDDEN_SLIDES_WARNING = "Hidden slides were skipped: {}"
DRAWINGML = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
D = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
RELATIONSHIPS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
O = "{urn:schemas-microsoft-com:office:office}"
CX = "{http://schemas.microsoft.com/office/drawing/2014/chartex}"
P14 = "{http://schemas.microsoft.com/office/powerpoint/2010/main}"
SHAPES = {P + "sp", P + "pic", P + "grpSp", P + "cxnSp"}
SVG = "{http://schemas.microsoft.com/office/drawing/2016/SVG/main}"
JUDGES = {sign: plain for plain, signs in {
    "\u2713": "\u2713\u2714\u2611\U0001f5f8\U0001f5f9", "\u2717": "\u2715\u2716\u2717\u2718\u2612\U0001f5f4\U0001f5f5\U0001f5f6\U0001f5f7"}.items() for sign in signs}
ROW_TOLERANCE = 100_000  # EMU, about 3 mm: shapes meant to sit side by side


def _on(value):
    return value in {"1", "true", "on"}


def prepare_presentation(data: bytes, include_hidden: bool):
    """Unwrap compatibility copies and empty hidden slides (slide numbers stay)."""
    from pptx import Presentation  # here: Word and old PowerPoint files use this module without it

    deck = Presentation(BytesIO(data))
    hidden, hidden_shapes, ink = [], False, False
    for number, slide in enumerate(deck.slides, 1):
        for root in [slide._element] + ([slide.notes_slide._element] if slide.has_notes_slide else []):
            ink = _unwrap(root) or ink
        if include_hidden:
            continue
        if slide._element.get("show") in {"0", "false"}:
            hidden.append(number)
            for shape in list(slide.shapes) + (list(slide.notes_slide.shapes) if slide.has_notes_slide else []):
                shape._element.getparent().remove(shape._element)
            continue
        for properties in list(slide._element.iter(P + "cNvPr")):
            if _on(properties.get("hidden")):
                shape = properties.getparent().getparent()
                shape.getparent().remove(shape)
                hidden_shapes = True
    warnings = (HIDDEN_SLIDES_WARNING.format(", ".join(map(str, hidden))),) if hidden else ()
    if hidden_shapes:
        warnings += ("Hidden slide objects were skipped.",)
    if ink:
        warnings += ("Ink drawings without a picture of them were left out.",)
    return deck, warnings


def _unwrap(root):
    """Put the readable copy of each wrapped shape in its place; True if ink was left out."""
    for node in list(root.iter(MC + "AlternateContent")):
        if not (node.getparent().tag.startswith(P) or node.getparent().tag == DRAWINGML + "p"):
            continue
        # python-pptx skips wrapped shapes: equations, ink, newer pictures.
        choice, fallback = node.find(MC + "Choice"), node.find(MC + "Fallback")
        readable = choice is not None and (any(child.tag in SHAPES for child in choice)
                                           or next(choice.iter(DRAWINGML + "tbl", CX + "chart", M + "oMath"), None) is not None)
        kept = list(choice if readable or fallback is None else fallback) if choice is not None or fallback is not None else []
        if readable and fallback is not None and next(choice.iter(CX + "chart"), None) is not None:
            kept += fallback.findall(P + "pic")  # how the chart looks
        for child in kept:
            node.addprevious(child)
        node.getparent().remove(node)
    ink = list(root.iter(P + "contentPart"))
    for node in ink:  # python-pptx fails on it
        node.getparent().remove(node)
    return bool(ink)


def picture_data(shape):
    """(bytes, MIME type) of a picture, or (None, None). An SVG may come without a raster copy."""
    try:
        return shape.image.blob, shape.image.content_type
    except Exception:  # python-pptx: no r:embed, a missing part, an image type it does not know
        pass
    for picture in (*shape._element.iter(SVG + "svgBlip"), *shape._element.iter(DRAWINGML + "blip")):  # a film has the second only
        try:
            part = shape.part.related_part(picture.get(RELATIONSHIPS + "embed"))
            return part.blob, "image/svg+xml" if picture.tag == SVG + "svgBlip" else part.content_type
        except (KeyError, AttributeError):
            continue
    return None, None


def _level_styles(shape, master, level):
    """Where a paragraph of this level looks for its bullet: the shape, its layout and master, nearest first."""
    wanted = f"{DRAWINGML}lvl{level + 1}pPr"
    sources = []
    holder = shape
    while holder is not None:
        styles = holder._element.find(f"{P}txBody/{DRAWINGML}lstStyle")
        sources.append(None if styles is None else styles.find(wanted))
        holder = getattr(holder, "_base_placeholder", None)
    if getattr(shape, "is_placeholder", False) and master is not None:
        kind = str(shape._element.ph.get("type", "obj"))
        style = {"title": "titleStyle", "ctrTitle": "titleStyle", "body": "bodyStyle", "subTitle": "bodyStyle",
                 "obj": "bodyStyle"}.get(kind, "otherStyle")
        sources.append(master.find(f"{P}txStyles/{P}{style}/{wanted}"))
    return sources


def _bullet(paragraph, inherited):
    """None, "bullet", a tick or cross, or ("ordered", type, start); ``inherited`` gives the styles of a level."""
    level = to_integer(paragraph.find(DRAWINGML + "pPr").get("lvl")) if paragraph.find(DRAWINGML + "pPr") is not None else 0
    for source in [paragraph.find(DRAWINGML + "pPr"), *inherited(level)]:
        for node in source if source is not None else ():
            if node.tag == DRAWINGML + "buNone":
                return level, None
            if node.tag in {DRAWINGML + "buChar", DRAWINGML + "buBlip"}:
                font, sign = source.find(DRAWINGML + "buFont"), node.get("char", "")
                return level, JUDGES.get(_sign(sign, "" if font is None else font.get("typeface", "")), "bullet")
            if node.tag == DRAWINGML + "buAutoNum":
                return level, ("ordered", node.get("type", "arabicPeriod"), to_integer(node.get("startAt"), 1))
    return level, None


def _judged(paragraphs, inherited):
    """True for a list that has both ticks and crosses: there the signs say something."""
    return set(JUDGES.values()) <= {_bullet(paragraph, inherited)[1] for paragraph in paragraphs}


def _sign(text, font):
    """A sign that is kept as a letter of a symbol font; other fonts mean the letter itself."""
    if font.title() in SYMBOL_FONTS and re.fullmatch("[!-~\xa1-\xff]", text.strip()):
        return symbol_text(chr(0xF000 + ord(text.strip())), font)
    return text


def list_number_text(kind, value):
    """The number of a list item as the slide shows it, such as "a) " or "IV. "."""
    if kind.startswith("circle"):
        return format_list_number(value, "decimalEnclosedCircle") + " "
    number = str(value)
    if kind.startswith(("alpha", "roman")):
        number = (roman_number if kind.startswith("roman") else letter_number)(value)
        number = number.upper() if "Uc" in kind else number
    return number + (". " if "Period" in kind else ") ")


def _plain(body):
    """The words of a text on one line, without the number of the slide."""
    lines = ("".join(" " if t.tag == DRAWINGML + "br" else t.text or "" for t in line.iter(DRAWINGML + "t", DRAWINGML + "br")
                     if t.getparent().get("type") != "slidenum") for line in body.iter(DRAWINGML + "p"))
    return " ".join(" ".join(lines).split())


def join_inline_pieces(pieces):
    """Join (tags, address, HTML) pieces; neighbours share a tag, so a raised or italic letter stays inside its bold phrase."""
    def nested(pieces, order):
        output, start = "", 0
        while start < len(pieces):
            ends = {tag: next((end for end in range(start, len(pieces)) if tag not in pieces[end][0]), len(pieces))
                    for tag in order if tag in pieces[start][0]}
            tag = max(ends, key=ends.get, default=None)  # the tag that goes on longest is around the others
            end = ends.get(tag, start + 1)
            output += f"<{tag}>{nested(pieces[start:end], [other for other in order if other != tag])}</{tag}>" if tag else pieces[start][2]
            start = end
        return output

    output = ""
    for url, group in groupby(pieces, lambda piece: piece[1]):
        text = nested(list(group), ["strong", "em", "s", "sup", "sub"])
        output += f'<a href="{html.escape(url)}">{text}</a>' if url and text.strip() else text
    return output


class SlideWriter:
    """Write one deck; `picture` turns a picture shape into its placeholder token."""

    def __init__(self, deck, picture, latex, objects):
        self.deck, self.picture, self.latex, self.objects = deck, picture, latex, objects
        self.edges, self.comments, self.warnings, self.drawn, self.backdrops, self.clicked = [], [], [], set(), set(), None

    def warn(self, message):
        if message not in self.warnings:
            self.warnings.append(message)

    def runs(self, paragraph, part, plain=False):
        """Inline HTML of one paragraph; `plain` drops emphasis, for titles."""
        pieces = []
        for node in paragraph.iter(DRAWINGML + "r", DRAWINGML + "br", DRAWINGML + "fld", M + "oMathPara", M + "oMath"):
            if node.tag == DRAWINGML + "br":
                pieces.append(((), None, "<br>"))
                continue
            if node.tag in {M + "oMathPara", M + "oMath"}:
                if node.tag == M + "oMath" and node.getparent().tag == M + "oMathPara":
                    continue
                pieces.append(((), None, html.escape(self.latex(node), quote=False)))
                continue
            text = node.findtext(DRAWINGML + "t") or ""
            properties = node.find(DRAWINGML + "rPr")
            tags, url = [], None
            if properties is not None:
                fonts = [font.get("typeface", "") for font in properties.iter(DRAWINGML + "sym", DRAWINGML + "latin")]
                if properties.find(DRAWINGML + "sym") is not None and not text.isascii():
                    text = _sign(text, properties.find(DRAWINGML + "sym").get("typeface", ""))  # an arrow kept as a letter
                text = symbol_text(text, *fonts)
                offset = int(re.match(r"-?\d+|", properties.get("baseline", "")).group() or 0)
                if offset and text.strip():
                    tags.append("sup" if offset > 0 else "sub")
                if not plain:
                    tags += [tag for tag, on in (("strong", _on(properties.get("b"))), ("em", _on(properties.get("i"))),
                                                 ("s", properties.get("strike", "noStrike") != "noStrike")) if on]
                url = self.address(properties, part)
            url = url or self.clicked
            pieces.append((tuple(tags), url, html.escape(text, quote=False).replace("\v", "<br>")))
        return join_inline_pieces(pieces)

    def text(self, body, shape, part):
        """Paragraphs and nested lists of one text body."""
        master = None
        with suppress(KeyError):
            master = getattr(getattr(part, "slide_layout", None), "slide_master", None)
        inherited = lru_cache(None)(partial(_level_styles, shape, None if master is None else master._element))
        output, stack, counters, kinds = [], [], {}, {}  # stack: (level, list tag)

        def close(level=-1):
            while stack and stack[-1][0] > level:
                output.append(f"</li></{stack.pop()[1]}>")

        judged = _judged(body.findall(DRAWINGML + "p"), inherited)
        for paragraph in body.findall(DRAWINGML + "p"):
            content = self.runs(paragraph, part)
            if not re.sub(r"<br>|\s", "", content):
                continue
            level, bullet = _bullet(paragraph, inherited)
            if isinstance(bullet, str):
                content, bullet = f"{bullet} {content}" if judged and bullet != "bullet" else content, "bullet"
            fonts = [run.find(f"{DRAWINGML}rPr/{DRAWINGML}latin") for run in paragraph.findall(DRAWINGML + "r") if (run.findtext(DRAWINGML + "t") or "").strip()]
            if bullet is None and fonts and all(
                    font is not None and font.get("typeface", "").lower() in CODE_FONTS for font in fonts):
                close()
                if output and output[-1] == "</pre>":
                    output[-1] = "\n"
                else:
                    output.append("<pre>")
                output += [self.runs(paragraph, part, plain=True), "</pre>"]
                continue
            if bullet is None:
                close()
                output.append(f"<p>{content}</p>")
                continue
            number, kind = "", "ul"
            if bullet != "bullet":
                kind = "ul" if bullet[1].startswith(("alpha", "roman", "circle")) else "ol"
            close(level)
            if stack and stack[-1][0] == level:
                output.append("</li>")
                if kinds[level] != bullet:  # another kind of number, or another start
                    output.append(f"</{stack.pop()[1]}>")
            if not stack or stack[-1][0] < level:
                output.append(f'<ol start="{bullet[2]}">' if kind == "ol" else "<ul>")
                stack.append((level, kind))
                counters[level] = 0
            kinds[level] = bullet
            if kind == "ul" and bullet != "bullet":
                number = list_number_text(bullet[1], counters[level] + bullet[2])
                counters[level] += 1
            output.append(f"<li>{number}{content}")
        close()
        return "".join(output)

    def table(self, node, part):
        rows, judged = [], _judged(node.iter(DRAWINGML + "p"), lambda level: ())
        for row in node.findall(DRAWINGML + "tr"):
            cells = ""
            for cell in row.findall(DRAWINGML + "tc"):
                if _on(cell.get("hMerge")) or _on(cell.get("vMerge")):
                    continue
                spans = "".join(f' {name}="{cell.get(source)}"' for name, source in (("colspan", "gridSpan"), ("rowspan", "rowSpan"))
                                if to_integer(cell.get(source)) > 1)
                body = cell.find(DRAWINGML + "txBody")
                paragraphs, counted, last = [], 0, None
                for paragraph in [] if body is None else body.findall(DRAWINGML + "p"):
                    text, (_, bullet) = self.runs(paragraph, part), _bullet(paragraph, lambda level: ())
                    if text.strip() and isinstance(bullet, tuple):
                        counted = counted + 1 if bullet == last else 0
                        text = list_number_text(bullet[1], bullet[2] + counted) + text
                    elif text.strip() and judged and bullet not in (None, "bullet"):
                        text = f"{bullet} {text}"
                    last = bullet if text.strip() else last
                    paragraphs.append(text)
                cells += f"<td{spans}>" + "".join(f"<p>{text}</p>" for text in paragraphs if text.strip()) + "</td>"
            rows.append(f"<tr>{cells}</tr>")
        return f"<table>{''.join(rows)}</table>"

    def graphic(self, shape, part):
        element = shape._element
        table = element.find(f".//{DRAWINGML}tbl")
        if table is not None:
            return self.table(table, part)
        if element.find(f".//{CX}chart") is not None:
            return self.newer_chart(element.find(f".//{CX}chart"), part)
        for tag, attribute in ((C + "chart", "id"), (D + "relIds", "dm")):
            node = element.find(f".//{tag}")
            if node is None:
                continue
            relation = part.rels.get(node.get(RELATIONSHIPS + attribute) or "")
            if relation is not None and not relation.is_external:
                if relation.target_part.partname in self.drawn:
                    return f"<p>[Same {'chart' if tag == C + 'chart' else 'diagram'} as before]</p>"
                self.drawn.add(relation.target_part.partname)
            source = None if relation is None or relation.is_external else parse_part(relation.target_part.blob)
            if tag == D + "relIds":
                items = [] if source is None else diagram_items(source)
                if not items:
                    self.warn("A SmartArt diagram without readable text was left out.")
                output, depth = "", -1
                for level, text in items:
                    level = min(level, depth + 1)
                    output += "</li></ul>" * max(depth - level, 0) + ("</li>" if level <= depth else "<ul>")
                    output += "<li>" + html.escape(text, quote=False)
                    depth = level
                links = () if source is None else dict.fromkeys(filter(None, (
                    self.address(node.getparent(), relation.target_part) for node in source.iter(DRAWINGML + "hlinkClick"))))
                return output + "</li></ul>" * (depth + 1) + "".join(map(safe_web_address, links))
            title, rows = ("", []) if source is None else chart_rows(source)
            if not rows:
                self.warn("A chart without stored values was left out.")
            return "<h3>Chart" + (": " + html.escape(title, quote=False) if title else "") + "</h3>" + (
                "<table>" + "".join("<tr>" + "".join(f"<td>{html.escape(value, quote=False)}</td>" for value in row) + "</tr>"
                                    for row in rows) + "</table>" if rows else "<p>[Chart data unavailable]</p>") + self.chart_texts(relation)
        embedded = element.find(f".//{P}oleObj")
        if embedded is not None:
            return self.embedded(embedded, shape, part)
        if any((t.text or "").strip() for t in element.iter(DRAWINGML + "t")):
            return "".join(f"<p>{self.runs(paragraph, part)}</p>" for paragraph in element.iter(DRAWINGML + "p"))
        self.warn("Some slide graphics have no readable text and were left out.")
        return ""

    @staticmethod
    def chart_texts(relation):
        """The text boxes that were drawn on a chart."""
        parts = [] if relation is None or relation.is_external else relation.target_part.rels.values()
        texts = [_plain(shape) for drawing in parts if not drawing.is_external and drawing.reltype.endswith("/chartUserShapes")
                 for shape in parse_part(drawing.target_part.blob).iter("{*}txBody")]
        return "".join(f"<p>{html.escape(text, quote=False)}</p>" for text in texts if text)

    def newer_chart(self, node, part):
        """A waterfall, treemap, funnel or other chart of Office 2016."""
        relation = part.rels.get(node.get(RELATIONSHIPS + "id") or "")
        source = None if relation is None or relation.is_external else parse_part(relation.target_part.blob)
        rows = []
        with suppress(TypeError, ValueError):  # a point without its number
            rows = [] if source is None else modern_chart_rows(source)
        if not rows:
            self.warn("A chart without stored values was left out.")
            return ""
        titles = [" ".join("".join(t.text or "" for t in title.iter(DRAWINGML + "t")).split() or (title.findtext(f".//{CX}v") or "").split())
                  for title in source.iter(CX + "title")]
        names = [name.text or "" for name in source.iterfind(f".//{CX}series/{CX}tx//{CX}v")]
        head = ["Category"] * (max(map(len, rows)) - 1) + [", ".join(filter(None, names)) or "Value"]
        titles = "; ".join(filter(None, titles))
        return "<h3>Chart" + (": " + html.escape(titles, quote=False) if titles else "") + "</h3><table>" + "".join(
            "<tr>" + "".join(f"<td>{html.escape(value, quote=False)}</td>" for value in row) + "</tr>" for row in [head, *rows]) + "</table>"

    def embedded(self, node, shape, part):
        """An object of another program: its own content, else its preview picture, else its name."""
        program = node.get("progId") or ""
        data, mime = self.preview(node, shape, part)

        def shown():
            return f"<p>{self.picture(shape, data, mime)}</p>" if data else ""

        relation = part.rels.get(node.get(RELATIONSHIPS + "id") or "")
        if node.find(P + "link") is not None or relation is not None and relation.is_external:
            name = linked_file_name(relation.target_ref) if relation is not None and relation.is_external else "unknown"
            return shown() + f"<p>{html.escape(f'[Linked file: {name}]')}</p>"
        icon = _on(node.get("showAsIcon"))
        found = self.objects.add(b"" if relation is None else relation.target_part.blob, program, icon)
        if found is None:
            return shown() or f"<p>{html.escape('[Embedded object: ' + (program or node.get('name') or 'unknown') + ']')}</p>"
        label, token, converted = found
        output = f"<p><em>{label}</em></p><p>{token}</p>" if token else f"<p>{html.escape(label)}</p>"
        if "Chart" in program or not (converted or icon):  # the picture shows more than its numbers or its name
            return shown() + output
        if data:
            self.objects.replace_picture(data)
        return output

    @staticmethod
    def preview(node, shape, part):
        """(bytes, MIME type) of the picture that stands for an object; PowerPoint 2007 keeps it in a VML drawing."""
        from pptx.shapes.picture import Picture

        for picture in shape._element.iter(P + "pic"):
            found = picture_data(Picture(picture, shape._parent))
            if found[0]:
                return found
        try:
            for relation in part.rels.values():
                if not relation.is_external and relation.reltype.endswith("/vmlDrawing"):
                    drawing = relation.target_part
                    for outline in parse_part(drawing.blob).iter(VML + "shape"):
                        picture = outline.find(VML + "imagedata")
                        if picture is not None and node.get("spid") in {outline.get("id"), outline.get(O + "spid")}:
                            image = drawing.rels[picture.get(O + "relid")].target_part
                            return image.blob, image.content_type
        except Exception:  # a damaged drawing costs the picture, not the slide
            pass
        return None, None

    def shape(self, shape, part):
        from pptx.exc import InvalidXmlError
        try:
            return self.whole_shape(shape, part)
        except (AttributeError, KeyError, TypeError, ValueError, InvalidXmlError):
            return self.bare(shape._element)

    def bare(self, root):
        """The text of a damaged slide or shape, without its layout."""
        self.warn("Parts of this presentation are damaged; the text of some slides stands without its layout.")
        lines = ("".join(node.text or "" for node in line.iter(DRAWINGML + "t")).strip() for line in root.iter(DRAWINGML + "p"))
        return "".join(f"<p>{html.escape(line, quote=False)}</p>" for line in lines if line)

    def whole_shape(self, shape, part):
        tag = shape._element.tag
        if tag in {P + "grpSp", P + "graphicFrame"}:
            content = (self.graphic(shape, part) if tag == P + "graphicFrame"
                       else "".join(self.shape(child, part) for child in shapes_in_reading_order(shape.shapes)))
            url = self.click(shape, part)
            return self.description(shape) + content + (safe_web_address(url) if url else "")
        if tag == P + "pic":
            url, shown = self.click(shape, part), self.picture(shape)
            for media in shape._element.iterfind(f".//{P}nvPr/*[@{RELATIONSHIPS}link]"):
                relation = part.rels.get(media.get(RELATIONSHIPS + "link"))
                if relation is None or not relation.is_external:
                    self.warn("Embedded audio and video were left out.")
                elif relation.target_ref.lower().startswith(("http://", "https://")):
                    url = url or relation.target_ref
                else:
                    shown += html.escape(f" [Linked file: {linked_file_name(relation.target_ref)}]")
            return f'<p><a href="{html.escape(url)}">{shown}</a></p>' if url else f"<p>{shown}</p>"
        body, url = shape._element.find(P + "txBody"), self.click(shape, part)
        if not "".join(() if body is None else (t.text or "" for t in body.iter(DRAWINGML + "t", M + "t"))).strip():
            return self.filled(shape, part) + self.description(shape) + (safe_web_address(url) if url else "")  # a button without text
        kind = shape._element.ph.get("type") if getattr(shape, "is_placeholder", False) else None
        if kind == "sldNum" and re.fullmatch(r"\W*\d*\W*", "".join(t.text or "" for t in body.iter(DRAWINGML + "t"))):
            return ""  # the slide marker already carries the number
        if kind in {"ftr", "dt", "hdr"}:
            text = _plain(body)
            self.edges += [text] if text else []
            return ""
        self.clicked = url
        try:
            return self.filled(shape, part) + self.text(body, shape, part)
        finally:
            self.clicked = None

    def click(self, shape, part):
        """The address that a click on the whole shape opens."""
        properties = shape._element.find(f"*/{P}cNvPr")
        return None if properties is None else self.address(properties, part)

    @staticmethod
    def address(properties, part):
        """The address that a click on this text or shape opens, or the mouse passing over it."""
        for kind in ("hlinkClick", "hlinkMouseOver", "hlinkHover"):
            link = properties.find(DRAWINGML + kind)
            relation = None if link is None else part.rels.get(link.get(RELATIONSHIPS + "id") or "")
            if relation is not None and relation.is_external:
                return relation.target_ref
        return None

    @staticmethod
    def description(shape):
        """The alternative text that a person wrote for a drawing."""
        properties = shape._element.find(f"*/{P}cNvPr")
        text = "" if properties is None else " ".join(description_without_path(properties.get("descr") or "").split())
        if not text or "automatically generated" in text or shape._element.find(f".//{P}oleObj") is not None:
            return ""
        return f"<p>{html.escape(f'[Alternative text: {text}]', quote=False)}</p>"

    def filled(self, shape, part):
        """The picture that fills a shape."""
        fill = shape._element.find(f"{P}spPr/{DRAWINGML}blipFill")
        blip = None if fill is None or fill.find(DRAWINGML + "tile") is not None else fill.find(DRAWINGML + "blip")
        relation = None if blip is None else part.rels.get(blip.get(RELATIONSHIPS + "embed") or "")
        if relation is None or relation.is_external:
            return ""
        return f"<p>{self.picture(shape, relation.target_part.blob, relation.target_part.content_type)}</p>"

    @staticmethod
    def layout(slide):
        try:
            return slide.slide_layout
        except KeyError:  # a damaged file lost the link to it
            return None

    def backdrop(self, slide):
        """Text that the layout and the master put on every slide, such as "Confidential"."""
        layout = self.layout(slide)
        if layout is None:
            return
        parts = [layout] if _on(slide._element.get("showMasterSp", "1")) else []
        if parts and _on(layout._element.get("showMasterSp", "1")):
            with suppress(KeyError):
                parts.append(layout.slide_master)
        for part in parts:
            if part.part.partname in self.backdrops:
                continue
            self.backdrops.add(part.part.partname)
            for shape in part._element.iter(P + "sp", P + "graphicFrame"):
                named = [node.find(f"*/{P}cNvPr") for node in (shape, *shape.iterancestors(P + "grpSp"))]
                if shape.find(f".//{P}nvPr/{P}ph") is None and not any(node is not None and _on(node.get("hidden")) for node in named):
                    text = _plain(shape)
                    self.edges += [text] if text else []

    def slide(self, slide):
        """The HTML of a slide; its bare text when a damaged file lost what python-pptx needs to place the shapes."""
        from pptx.exc import InvalidXmlError
        try:
            return self.whole_slide(slide)
        except (AttributeError, KeyError, TypeError, ValueError, InvalidXmlError):
            notes = ""
            with suppress(KeyError, InvalidXmlError):
                if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
                    notes = self.bare(slide.notes_slide.notes_text_frame._txBody)
            return self.bare(slide._element) + ("<h3>Notes:</h3>" + notes if notes else "")

    def whole_slide(self, slide):
        self.backdrop(slide)
        shapes = shapes_in_reading_order(slide.shapes)
        titles = [shape for shape in shapes if getattr(shape, "is_placeholder", False)
                  and shape._element.ph.get("type") in {"title", "ctrTitle"} and shape.has_text_frame]
        layout = self.layout(slide)
        if layout is not None and layout._element.get("type") == "twoTxTwoObj":
            # Comparison: read each column's heading with its content, not both headings first.
            boxes = iter(slide.placeholders)
            shapes = [next(boxes) if getattr(shape, "is_placeholder", False) else shape for shape in shapes]
        output = ""
        for title in titles:
            self.clicked = self.click(title, slide.part)
            heading = " ".join(self.runs(paragraph, slide.part, plain=True).replace("<br>", " ")
                               for paragraph in title._element.iter(DRAWINGML + "p")).strip()
            output += f"<h1>{heading}</h1>" if heading else ""
        self.clicked = None
        output += "".join(self.shape(shape, slide.part) for shape in shapes if shape not in titles)
        if not slide.has_notes_slide:
            return output
        for shape in slide.notes_slide.placeholders:
            if shape._element.ph.get("type") in {"hdr", "ftr", "dt"}:
                self.shape(shape, slide.notes_slide.part)
        notes, part = slide.notes_slide.notes_text_frame, slide.notes_slide.part
        found = "" if notes is None else self.text(notes._txBody, slide.notes_slide.notes_placeholder, part)
        found += "".join(self.shape(shape, part) for shape in shapes_in_reading_order(slide.notes_slide.shapes) if not shape.is_placeholder)
        return output + ("<h3>Notes:</h3>" + found if found else "")

    def sections(self):
        """{number of a slide: name of the section that starts there}."""
        numbers, names = {str(slide.slide_id): number for number, slide in enumerate(self.deck.slides, 1)}, {}
        for section in self.deck.part._element.iter(P14 + "section"):
            first = next((numbers[node.get("id")] for node in section.iter(P14 + "sldId") if node.get("id") in numbers), None)
            if first and (section.get("name") or "").strip() not in {"", "Default Section", "Untitled Section"}:  # names that PowerPoint gives
                names[first] = section.get("name")
        return names

    def slide_comments(self, slide, number):
        authors = {}
        for relation in self.deck.part.rels.values():
            if not relation.is_external and relation.reltype.lower().endswith(("/commentauthors", "/authors")):
                authors = {node.get("id"): node.get("name") for node in parse_part(relation.target_part.blob) if node.get("name")}
        for relation in slide.part.rels.values():
            if relation.is_external or not relation.reltype.lower().endswith("/comments"):
                continue
            for node in parse_part(relation.target_part.blob).iter():
                name = etree.QName(node).localname if isinstance(node.tag, str) else ""
                if name not in {"cm", "reply"}:
                    continue
                text = " ".join(_plain(child) or child.text or "" for child in node if etree.QName(child).localname in {"text", "txBody"})
                author = authors.get(node.get("authorId"))
                if text.strip():
                    self.comments.append(f"Slide {number}" + (f" ({escape_inline_text(author)})" if author else "")
                                         + ": " + escape_inline_text(text))


def safe_web_address(url):
    if description_without_path(url) != url:
        return f"<p>{html.escape(f'[Linked file: {linked_file_name(url)}]', quote=False)}</p>"
    return f'<p><a href="{html.escape(url)}">{html.escape(url, quote=False)}</a></p>'


def shapes_in_reading_order(shapes):
    """Top to bottom, then left to right among shapes that start at about the same height."""
    shapes = sorted(shapes, key=lambda shape: (shape.top is not None, shape.top or 0))
    keys, row, start = {}, 0, None
    for shape in shapes:
        if start is None or (shape.top or 0) - start > ROW_TOLERANCE:
            row, start = row + 1, shape.top or 0
        keys[id(shape)] = (row, shape.left or 0)
    return sorted(shapes, key=lambda shape: keys[id(shape)])
