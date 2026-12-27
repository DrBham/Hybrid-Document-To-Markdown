"""Read a presentation as semantic HTML: headings, nested lists, tables, charts and diagrams."""
import html
import re
from contextlib import suppress
from functools import lru_cache, partial
from io import BytesIO
from itertools import groupby

from lxml import etree

from ..core.serialization import escape_inline
from .docx_structure import CODE_FONTS, V, _format, _letters, _parse, _roman, chart_rows, diagram_items, symbol_text
from .embedded import linked_name

HIDDEN_WARNING = "Hidden slides were skipped: {}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
D = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
O = "{urn:schemas-microsoft-com:office:office}"
SHAPES = {P + "sp", P + "pic", P + "grpSp", P + "cxnSp"}
SVG = "{http://schemas.microsoft.com/office/drawing/2016/SVG/main}"
ROW_TOLERANCE = 100_000  # EMU, about 3 mm: shapes meant to sit side by side


def _on(value):
    return value in {"1", "true", "on"}


def prepare_pptx(data: bytes, include_hidden: bool):
    """Unwrap compatibility copies and empty hidden slides (slide numbers stay)."""
    from pptx import Presentation  # here: Word, OpenDocument and old PowerPoint files use this module without it

    deck = Presentation(BytesIO(data))
    hidden, hidden_shapes = [], False
    for number, slide in enumerate(deck.slides, 1):
        for node in list(slide._element.iter(MC + "AlternateContent")):
            if not node.getparent().tag.startswith(P):
                continue
            # python-pptx skips wrapped shapes: equations, ink, newer pictures.
            choice, fallback = node.find(MC + "Choice"), node.find(MC + "Fallback")
            readable = choice is not None and any(child.tag in SHAPES for child in choice)
            kept = choice if readable or fallback is None else fallback
            for child in [] if kept is None else list(kept):
                node.addprevious(child)
            node.getparent().remove(node)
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
    warnings = (HIDDEN_WARNING.format(", ".join(map(str, hidden))),) if hidden else ()
    if hidden_shapes:
        warnings += ("Hidden slide objects were skipped.",)
    return deck, warnings


def picture_data(shape):
    """(bytes, MIME type) of a picture, or (None, None). An SVG may come without a raster copy."""
    try:
        return shape.image.blob, shape.image.content_type
    except Exception:  # python-pptx: no r:embed, a missing part, an image type it does not know
        pass
    for picture in shape._element.iter(SVG + "svgBlip"):
        try:
            return shape.part.related_part(picture.get(R + "embed")).blob, "image/svg+xml"
        except (KeyError, AttributeError):
            continue
    return None, None


def _level_styles(shape, master, level):
    """Where a paragraph of this level looks for its bullet: the shape, its layout and master, nearest first."""
    wanted = f"{A}lvl{level + 1}pPr"
    sources = []
    holder = shape
    while holder is not None:
        styles = holder._element.find(f"{P}txBody/{A}lstStyle")
        sources.append(None if styles is None else styles.find(wanted))
        holder = getattr(holder, "_base_placeholder", None)
    if getattr(shape, "is_placeholder", False) and master is not None:
        kind = str(shape._element.ph.get("type", "obj"))
        style = {"title": "titleStyle", "ctrTitle": "titleStyle", "body": "bodyStyle", "subTitle": "bodyStyle",
                 "obj": "bodyStyle"}.get(kind, "otherStyle")
        sources.append(master.find(f"{P}txStyles/{P}{style}/{wanted}"))
    return sources


def _bullet(paragraph, inherited):
    """None, "bullet" or ("ordered", type, start); ``inherited`` gives the styles of a level."""
    level = int(paragraph.find(A + "pPr").get("lvl", "0")) if paragraph.find(A + "pPr") is not None else 0
    for source in [paragraph.find(A + "pPr"), *inherited(level)]:
        for node in source if source is not None else ():
            if node.tag == A + "buNone":
                return level, None
            if node.tag in {A + "buChar", A + "buBlip"}:
                return level, "bullet"
            if node.tag == A + "buAutoNum":
                return level, ("ordered", node.get("type", "arabicPeriod"), int(node.get("startAt", "1")))
    return level, None


def inline_html(pieces):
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
        for node in paragraph.iter(A + "r", A + "br", A + "fld", M + "oMathPara", M + "oMath"):
            if node.tag == A + "br":
                pieces.append(((), None, "<br>"))
                continue
            if node.tag in {M + "oMathPara", M + "oMath"}:
                if node.tag == M + "oMath" and node.getparent().tag == M + "oMathPara":
                    continue
                pieces.append(((), None, html.escape(self.latex(node), quote=False)))
                continue
            text = node.findtext(A + "t") or ""
            properties = node.find(A + "rPr")
            tags, url = [], None
            if properties is not None:
                text = symbol_text(text, *(font.get("typeface", "") for font in properties.iter(A + "sym", A + "latin")))
                offset = int(re.match(r"-?\d+|", properties.get("baseline", "")).group() or 0)
                if offset and text.strip():
                    tags.append("sup" if offset > 0 else "sub")
                if not plain:
                    tags += [tag for tag, on in (("strong", _on(properties.get("b"))), ("em", _on(properties.get("i"))),
                                                 ("s", properties.get("strike", "noStrike") != "noStrike")) if on]
                link = properties.find(A + "hlinkClick")
                relation = None if link is None else part.rels.get(link.get(R + "id") or "")
                if relation is not None and relation.is_external:
                    url = relation.target_ref
            url = url or self.clicked
            pieces.append((tuple(tags), url, html.escape(text, quote=False).replace("\v", "<br>")))
        return inline_html(pieces)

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

        for paragraph in body.findall(A + "p"):
            content = self.runs(paragraph, part)
            if not re.sub(r"<br>|\s", "", content):
                continue
            level, bullet = _bullet(paragraph, inherited)
            fonts = [run.find(f"{A}rPr/{A}latin") for run in paragraph.findall(A + "r") if (run.findtext(A + "t") or "").strip()]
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
                kind = "ol" if bullet[1].startswith("arabic") else "ul"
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
                value = counters[level] + bullet[2]
                counters[level] += 1
                if bullet[1].startswith("circle"):
                    number = _format(value, "decimalEnclosedCircle") + " "
                else:
                    number = (_roman if bullet[1].startswith("roman") else _letters)(value)
                    number = (number.upper() if "Uc" in bullet[1] else number) + (". " if "Period" in bullet[1] else ") ")
            output.append(f"<li>{number}{content}")
        close()
        return "".join(output)

    def table(self, node, part):
        rows = []
        for row in node.findall(A + "tr"):
            cells = ""
            for cell in row.findall(A + "tc"):
                if _on(cell.get("hMerge")) or _on(cell.get("vMerge")):
                    continue
                spans = "".join(f' {name}="{cell.get(source)}"' for name, source in (("colspan", "gridSpan"), ("rowspan", "rowSpan"))
                                if int(cell.get(source, "1")) > 1)
                body = cell.find(A + "txBody")
                paragraphs = [] if body is None else [self.runs(p, part) for p in body.findall(A + "p")]
                cells += f"<td{spans}>" + "".join(f"<p>{text}</p>" for text in paragraphs if text.strip()) + "</td>"
            rows.append(f"<tr>{cells}</tr>")
        return f"<table>{''.join(rows)}</table>"

    def graphic(self, shape, part):
        element = shape._element
        table = element.find(f".//{A}tbl")
        if table is not None:
            return self.table(table, part)
        for tag, attribute in ((C + "chart", "id"), (D + "relIds", "dm")):
            node = element.find(f".//{tag}")
            if node is None:
                continue
            relation = part.rels.get(node.get(R + attribute) or "")
            if relation is not None and not relation.is_external:
                if relation.target_part.partname in self.drawn:
                    return f"<p>[Same {'chart' if tag == C + 'chart' else 'diagram'} as before]</p>"
                self.drawn.add(relation.target_part.partname)
            source = None if relation is None or relation.is_external else _parse(relation.target_part.blob)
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
                return output + "</li></ul>" * (depth + 1)
            title, rows = ("", []) if source is None else chart_rows(source)
            if not rows:
                self.warn("A chart without stored values was left out.")
            return "<h3>Chart" + (": " + html.escape(title, quote=False) if title else "") + "</h3>" + (
                "<table>" + "".join("<tr>" + "".join(f"<td>{html.escape(value, quote=False)}</td>" for value in row) + "</tr>"
                                    for row in rows) + "</table>" if rows else "<p>[Chart data unavailable]</p>")
        embedded = element.find(f".//{P}oleObj")
        if embedded is not None:
            return self.embedded(embedded, shape, part)
        self.warn("Some slide graphics have no readable text and were left out.")
        return ""

    def embedded(self, node, shape, part):
        """An object of another program: its own content, else its preview picture, else its name."""
        program = node.get("progId") or ""
        data, mime = self.preview(node, shape, part)

        def shown():
            return f"<p>{self.picture(shape, data, mime)}</p>" if data else ""

        relation = part.rels.get(node.get(R + "id") or "")
        if node.find(P + "link") is not None or relation is not None and relation.is_external:
            name = linked_name(relation.target_ref) if relation is not None and relation.is_external else "unknown"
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
                    for outline in _parse(drawing.blob).iter(V + "shape"):
                        picture = outline.find(V + "imagedata")
                        if picture is not None and node.get("spid") in {outline.get("id"), outline.get(O + "spid")}:
                            image = drawing.rels[picture.get(O + "relid")].target_part
                            return image.blob, image.content_type
        except Exception:  # a damaged drawing costs the picture, not the slide
            pass
        return None, None

    def shape(self, shape, part):
        tag = shape._element.tag
        if tag == P + "grpSp":
            return "".join(self.shape(child, part) for child in in_reading_order(shape.shapes))
        if tag == P + "pic":
            if shape._element.find(f".//{P}nvPr/{A}videoFile") is not None or shape._element.find(f".//{P}nvPr/{A}audioFile") is not None:
                self.warn("Embedded audio and video were left out.")
            url = self.click(shape, part)
            shown = self.picture(shape)
            return f'<p><a href="{html.escape(url)}">{shown}</a></p>' if url else f"<p>{shown}</p>"
        if tag == P + "graphicFrame":
            return self.graphic(shape, part)
        body, url = shape._element.find(P + "txBody"), self.click(shape, part)
        if url and not "".join(() if body is None else (t.text or "" for t in body.iter(A + "t", M + "t"))).strip():  # a button without text
            return f'<p><a href="{html.escape(url)}">{html.escape(url, quote=False)}</a></p>'
        if body is None:
            return ""
        kind = shape._element.ph.get("type") if getattr(shape, "is_placeholder", False) else None
        if kind == "sldNum" and re.fullmatch(r"\W*\d*\W*", "".join(t.text or "" for t in body.iter(A + "t"))):
            return ""  # the slide marker already carries the number
        if kind in {"ftr", "dt", "hdr"}:
            text = " ".join(t.text or "" for t in body.iter(A + "t")).strip()
            self.edges += [text] if text else []
            return ""
        self.clicked = url
        try:
            return self.text(body, shape, part)
        finally:
            self.clicked = None

    @staticmethod
    def click(shape, part):
        """The address that a click on the whole shape opens."""
        link = shape._element.find(f".//{P}cNvPr/{A}hlinkClick")
        relation = None if link is None else part.rels.get(link.get(R + "id") or "")
        return relation.target_ref if relation is not None and relation.is_external else None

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
            for shape in part._element.iter(P + "sp"):
                named = [node.find(f"*/{P}cNvPr") for node in (shape, *shape.iterancestors(P + "grpSp"))]
                if shape.find(f".//{P}nvPr/{P}ph") is None and not any(node is not None and _on(node.get("hidden")) for node in named):
                    text = " ".join(filter(None, ("".join(t.text or "" for t in line.iter(A + "t") if t.getparent().get("type") != "slidenum").strip()
                                                  for line in shape.iter(A + "p"))))
                    self.edges += [text] if text else []

    def slide(self, slide):
        """The HTML of a slide; its bare text when a damaged file lost what python-pptx needs to place the shapes."""
        from pptx.exc import InvalidXmlError
        try:
            return self.whole_slide(slide)
        except (KeyError, InvalidXmlError):
            self.warn("Parts of this presentation are damaged; the text of some slides stands without its layout.")

            def bare(root):
                lines = ("".join(node.text or "" for node in line.iter(A + "t")).strip() for line in root.iter(A + "p"))
                return "".join(f"<p>{html.escape(line, quote=False)}</p>" for line in lines if line)

            notes = ""
            with suppress(KeyError, InvalidXmlError):
                if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
                    notes = bare(slide.notes_slide.notes_text_frame._txBody)
            return bare(slide._element) + ("<h3>Notes:</h3>" + notes if notes else "")

    def whole_slide(self, slide):
        self.backdrop(slide)
        shapes = in_reading_order(slide.shapes)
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
                               for paragraph in title._element.iter(A + "p")).strip()
            output += f"<h1>{heading}</h1>" if heading else ""
        self.clicked = None
        output += "".join(self.shape(shape, slide.part) for shape in shapes if shape not in titles)
        if not slide.has_notes_slide:
            return output
        for shape in slide.notes_slide.placeholders:
            if shape._element.ph.get("type") in {"hdr", "ftr", "dt"}:
                self.shape(shape, slide.notes_slide.part)
        notes = slide.notes_slide.notes_text_frame
        if notes is not None and notes.text.strip():
            output += "<h3>Notes:</h3>" + self.text(notes._txBody, slide.notes_slide.notes_placeholder, slide.notes_slide.part)
        return output

    def slide_comments(self, slide, number):
        authors = {}
        for relation in self.deck.part.rels.values():
            if not relation.is_external and relation.reltype.lower().endswith(("/commentauthors", "/authors")):
                authors = {node.get("id"): node.get("name") for node in _parse(relation.target_part.blob) if node.get("name")}
        for relation in slide.part.rels.values():
            if relation.is_external or not relation.reltype.lower().endswith("/comments"):
                continue
            for node in _parse(relation.target_part.blob).iter():
                name = etree.QName(node).localname if isinstance(node.tag, str) else ""
                if name not in {"cm", "reply"}:
                    continue
                text = " ".join(t.text or "" for child in node if etree.QName(child).localname in {"text", "txBody"}
                                for t in child.iter() if etree.QName(t).localname in {"text", "t"})
                author = authors.get(node.get("authorId"))
                if text.strip():
                    self.comments.append(f"Slide {number}" + (f" ({escape_inline(author)})" if author else "")
                                         + ": " + escape_inline(text))


def in_reading_order(shapes):
    """Top to bottom, then left to right among shapes that start at about the same height."""
    shapes = sorted(shapes, key=lambda shape: (shape.top is not None, shape.top or 0))
    keys, row, start = {}, 0, None
    for shape in shapes:
        if start is None or (shape.top or 0) - start > ROW_TOLERANCE:
            row, start = row + 1, shape.top or 0
        keys[id(shape)] = (row, shape.left or 0)
    return sorted(shapes, key=lambda shape: keys[id(shape)])
