"""What Excel and PowerPoint files hold beside cells and text: drawings, charts, diagrams and the order of shapes.

worksheets asks drawing_objects for the drawings of a sheet, and office_converter puts the result of
presentation_structure behind a presentation. parse_xml and relationship_targets serve all readers of Office packages.
"""
import json
import posixpath
import re
from uuid import uuid4
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from ..core.models import UnsupportedSource
from ..core.markdown_escaping import escape_inline_text, code_fence, description_without_path


_RELATIONSHIP = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_SHEET_DRAWING = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
_DRAWINGML = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_COMPATIBILITY = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
_MODERN_CHART = "{http://schemas.microsoft.com/office/drawing/2014/chartex}"  # the kinds that Office 2016 added
_CHART = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
_DIAGRAM = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}"
_CHART_DRAWING = "{http://schemas.openxmlformats.org/drawingml/2006/chartDrawing}"  # what is drawn on a chart
_EQUATION_TAG = "{http://schemas.microsoft.com/office/drawing/2010/main}m"
_LAST_ROW, _LAST_COLUMN = 1048575, 16383  # of a worksheet, counted from 0


# Parts of a package -----------------------------------------------------------------------------------------

def parse_xml(data):
    """The root element of an XML part. It refuses entities, which a hostile file uses to grow in memory."""
    upper_data = data.replace(b"\x00", b"").upper()  # without the zeros of UTF-16
    if b"<!DOCTYPE" in upper_data or b"<!ENTITY" in upper_data:
        raise ValueError("DTD/entity declarations are unsupported in Office XML")
    return ET.fromstring(data)


def relationship_targets(archive, owner, external=False):
    """{relationship id: part inside the package} of one part; with ``external`` the links that leave it instead."""
    folder, file_name = posixpath.split(owner)
    relationships_part = posixpath.join(folder, "_rels", file_name + ".rels")
    if relationships_part not in archive.namelist():
        return {}
    targets = {entry.get("Id"): entry.get("Target", "") for entry in parse_xml(archive.read(relationships_part))
               if (entry.get("TargetMode") == "External") == external}
    if external:
        return targets
    return {key: _resolve_target(folder, target) for key, target in targets.items()}


def _resolve_target(folder, target):
    """The name of the part that a relationship points to; without a slash in front it starts in the given folder."""
    return target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))


# Texts of shapes, charts and diagrams -----------------------------------------------------------------------

def _shape_text(node):
    """The text of a shape or a title; a break and a new paragraph start a line."""
    text_tag, break_tag = _DRAWINGML + "t", _DRAWINGML + "br"
    lines = []
    for paragraph in node.iter(_DRAWINGML + "p"):
        pieces = ("\n" if part.tag == break_tag else part.text or "" for part in paragraph.iter()
                  if part.tag in {text_tag, break_tag})
        lines.append("".join(pieces))
    return "\n".join(lines)


def _alternative_text(node):
    """The title and the description of a shape, a picture or a chart."""
    properties = node.find(f".//{_SHEET_DRAWING}cNvPr")
    if properties is None:
        return ""
    title, description = (description_without_path(properties.get(key) or "") for key in ("title", "descr"))
    if title in {"Chart", "Drawing", "Image"}:  # Google Sheets gives every drawing such a title
        title = ""
    return ": ".join(filter(None, (title, description)))


def _written_alternative_text(node):
    """The alternative text that a person wrote for a shape or a chart."""
    from .docx_drawings import meaningful_alt_text
    text = _alternative_text(node)
    return text if meaningful_alt_text(text) and "automatically generated" not in text else ""


def _chart_texts(data):
    """What stands in a chart: its titles, series, labels, trend lines and units."""
    texts = []
    for node in parse_xml(data).iter():
        if node.tag in {_CHART + "tx", _MODERN_CHART + "tx"}:
            texts.append(_chart_title(node))
        elif node.tag == _CHART + "trendline":
            texts.append(node.findtext(_CHART + "name"))
        elif node.tag == _CHART + "dispUnits":
            shows_unit = node.find(_CHART + "dispUnitsLbl") is not None
            if shows_unit and node.find(f".//{_CHART}tx") is None:  # without a text that somebody typed for it
                unit = node.find(_CHART + "builtInUnit")
                texts.append("" if unit is None else re.sub("(?=[A-Z])", " ", unit.get("val", "")).capitalize())
    return texts


def _chart_title(node):
    """The text of a c:tx element: the stored value of a cell, or what was typed."""
    fields = [text for field in node.iter(_DRAWINGML + "fld") for text in field.iter(_DRAWINGML + "t")
              if re.fullmatch(r"\[.*\]", text.text or "")]
    for field in fields:  # "[CELLRANGE]" stands for what the chart shows there
        field.text = ""
    value_tag = node.tag.removesuffix("tx") + "v"
    title = " ".join(value.text or "" for value in node.iter(value_tag)).strip() or _shape_text(node)
    return title if not fields or re.search(r"\w", title) else ""


def _texts_drawn_on_chart(archive, part, data):
    """The texts of the shapes that somebody drew on a chart."""
    reference = parse_xml(data).find(_CHART + "userShapes") if b"userShapes" in data else None
    if reference is None:
        return []
    drawing_part = relationship_targets(archive, part).get(reference.get(_RELATIONSHIP + "id"))
    if drawing_part not in archive.namelist():
        return []
    return [_shape_text(shape) for shape in parse_xml(archive.read(drawing_part)).iter(_CHART_DRAWING + "sp")]


def _diagram_texts(data):
    """The texts of a SmartArt graphic in the order of its outline."""
    from .office_charts import diagram_items
    from lxml import etree
    parse_xml(data)  # only to refuse entities
    root = etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True))
    return [text for _, text in diagram_items(root)]


def _replace_equations(anchor, equations):
    """Put a token in the place of every equation; ``equations`` gets {token: Markdown}."""
    for node in anchor.iter(_EQUATION_TAG):
        if len(node):
            from lxml import etree
            from .docx_structure import equation_markdown
            token = "HDMMATH" + uuid4().hex.upper()
            try:
                equations[token], _ = equation_markdown(etree.fromstring(ET.tostring(node[0])))
            except Exception:  # such as thousands of elements inside each other
                equations[token] = "[Equation unavailable]"
            node.clear()
            ET.SubElement(node, _DRAWINGML + "t").text = token


# Drawings of a worksheet ------------------------------------------------------------------------------------

def drawing_objects(archive, drawing_part, states=None, equations=None, count_text=len):
    """What one worksheet drawing holds, from top to bottom, with the cell where it starts.

    The result is a list of tuples with four values:
    - picture: (media part, location, description, bytes); "" in place of the bytes for one that cannot be read
    - picture outside the file: ("", location, description, address)
    - chart: (chart part, location, title and series names, None)
    - text box, shape or diagram: (None, location, text, None)
    - what a click on one of them opens: (None, location, address, "link")
    - part that cannot be read: (None, "", "", "damaged")

    ``states`` has a mark for every form control, by the id of its shape; ``equations`` gets {token in a text:
    Markdown}. ``count_text`` is called with the text of every chart and diagram: a small file can show the same one
    many times, and the caller stops when that becomes too much.
    """
    reader = _DrawingReader(archive, drawing_part, states, equations, count_text)
    anchors = _iterate_anchors(parse_xml(archive.read(drawing_part)))
    for anchor in sorted(anchors, key=_first_cell):  # the file has them in the order in which they overlap
        reader.attempt(reader.read_anchor, anchor)
    return reader.entries


def _iterate_anchors(root):
    """The anchors of a drawing; Excel wraps those of form controls in a choice between versions."""
    for node in root:
        if node.tag == _COMPATIBILITY + "AlternateContent":
            yield from next((version for version in node if len(version)), ())
        else:
            yield node


def _first_cell(anchor):
    """[row, column] of the cell where an anchor starts, counted from 0."""
    row, column = (anchor.findtext(f"{_SHEET_DRAWING}from/{_SHEET_DRAWING}{name}", "").strip()[:9]
                   for name in ("row", "col"))
    return [min(int(row), _LAST_ROW) if row.isdecimal() else 0,
            min(int(column), _LAST_COLUMN) if column.isdecimal() else 0]


def _remove_fallbacks(anchor):
    """Take out the older version of equations, newer charts and slicers, which only says that there is one.

    The picture of a newer chart stays.
    """
    fallback_tag = _COMPATIBILITY + "Fallback"
    for parent in [node for node in anchor.iter() if any(child.tag == fallback_tag for child in node)]:
        has_graphic = next(parent.iter(_SHEET_DRAWING + "graphicFrame"), None) is not None
        if not has_graphic and next(parent.iter(_EQUATION_TAG), None) is None:
            continue
        for fallback in [child for child in parent if child.tag == fallback_tag]:
            is_picture_of_graphic = has_graphic and next(fallback.iter(_DRAWINGML + "blip"), None) is not None
            if not is_picture_of_graphic:
                parent.remove(fallback)


class _DrawingReader:
    """Collects the entries that drawing_objects describes."""

    def __init__(self, archive, drawing_part, states, equations, count_text):
        self.archive, self.states, self.equations, self.count_text = archive, states or {}, equations, count_text
        self.targets = relationship_targets(archive, drawing_part)
        self.external_targets = relationship_targets(archive, drawing_part, external=True)
        self.entries = []
        self.picture_data = {}  # {media part: its bytes, or "" for an unreadable one}; one may stand in many places
        self.text_by_graphic = {}  # {part of a chart or diagram: its texts}

    def attempt(self, read, *arguments):
        """The result of ``read``; where a damaged part makes it fail, an empty list, and an entry that says so."""
        try:
            return read(*arguments)
        except UnsupportedSource:
            raise
        except Exception:
            self.entries.append((None, "", "", "damaged"))
            return []

    def read_anchor(self, anchor):
        """Add what stands at one anchor."""
        _remove_fallbacks(anchor)
        if self.equations is not None:
            _replace_equations(anchor, self.equations)
        location = "absolute drawing anchor"
        if anchor.find(_SHEET_DRAWING + "from") is not None:
            from openpyxl.utils import get_column_letter
            row, column = _first_cell(anchor)
            location = f"{get_column_letter(column + 1)}{row + 1}"
        for picture in anchor.iter(_SHEET_DRAWING + "pic"):
            self._add_pictures(picture, location, _alternative_text(picture))
        for kind in ("sp", "cxnSp", "grpSp"):  # shapes, connectors and groups
            for shape in anchor.iter(_SHEET_DRAWING + kind):
                self._add_shape(shape, kind, location)
        for link in anchor.iter(_DRAWINGML + "hlinkClick"):
            key = link.get(_RELATIONSHIP + "id")
            _, _, place_in_workbook = self.targets.get(key, "").partition("#")
            address = self.external_targets.get(key) or place_in_workbook
            if address:
                self.entries.append((None, location, address, "link"))
        for frame in anchor.iter(_SHEET_DRAWING + "graphicFrame"):
            self._add_charts_and_diagrams(frame, location)

    def _add_pictures(self, parent, location, alt_text):
        """Add the pictures in a part of the drawing, stored in the file or linked from elsewhere."""
        for blip in parent.iter(_DRAWINGML + "blip"):
            key = blip.get(_RELATIONSHIP + "embed") or blip.get(_RELATIONSHIP + "link")
            media_part = self.targets.get(key)
            if media_part is None:
                if key in self.external_targets:
                    self.entries.append(("", location, alt_text, self.external_targets[key]))
                continue
            if media_part not in self.picture_data:
                try:
                    self.picture_data[media_part] = self.archive.read(media_part)
                except Exception:  # missing or damaged: the document names it, like a picture outside the file
                    self.picture_data[media_part] = ""
            self.entries.append((media_part, location, alt_text, self.picture_data[media_part]))

    def _add_shape(self, shape, kind, location):
        """Add the text of a shape (with the state of a form control), and its alternative text or its picture."""
        properties_name = f"nv{kind[0].upper()}{kind[1:]}Pr"  # such as nvSpPr
        properties = shape.find(f"{_SHEET_DRAWING}{properties_name}/{_SHEET_DRAWING}cNvPr")
        text = alt_text = ""
        if kind == "sp":  # a group holds the texts of its shapes
            text = _shape_text(shape).strip()
        if properties is not None:
            alt_text = _written_alternative_text(shape)
            if kind == "sp":
                text = (self.states.get(properties.get("id"), "") + text).strip()
        picture_fill = shape.find(f"{_SHEET_DRAWING}spPr/{_DRAWINGML}blipFill")
        if picture_fill is not None and picture_fill.find(_DRAWINGML + "tile") is None:  # a tiled one is a pattern
            self._add_pictures(picture_fill, location, _alternative_text(shape))
        elif alt_text and alt_text.strip() != text:
            text = f"{text} (alternative text: {alt_text})" if text else f"Shape: {alt_text}"
        if text:
            self.entries.append((None, location, text, None))

    def _add_charts_and_diagrams(self, frame, location):
        """Add what a graphic frame shows, with the alternative text that a person wrote for it."""
        alt_text = _written_alternative_text(frame)
        note = f"alternative text: {alt_text}" if alt_text else ""
        reference_tags = {_DIAGRAM + "relIds", _CHART + "chart", _MODERN_CHART + "chart"}
        for reference in [node for node in frame.iter() if node.tag in reference_tags]:
            is_diagram = reference.tag == _DIAGRAM + "relIds"
            part = self.targets.get(reference.get(_RELATIONSHIP + ("dm" if is_diagram else "id")))
            if part not in self.archive.namelist():
                continue
            if part not in self.text_by_graphic:
                self.text_by_graphic[part] = self._read_graphic(part, is_diagram)
            text = "; ".join(filter(None, (self.text_by_graphic[part], note)))
            self.count_text(text)
            if is_diagram:
                self.entries.append((None, location, "Diagram: " + text, None))
            else:
                self.entries.append((part, location, text, None))

    def _read_graphic(self, part, is_diagram):
        """The texts of a chart, each once, or all those of a diagram, in one line."""
        data = self.attempt(self.archive.read, part) or b""
        if is_diagram:
            texts = self.attempt(_diagram_texts, data)
        else:
            texts = self.attempt(_chart_texts, data) + self.attempt(_texts_drawn_on_chart, self.archive, part, data)
        texts = [text for text in texts if text and text.strip()]
        return "; ".join(texts if is_diagram else dict.fromkeys(texts))


# Presentations ----------------------------------------------------------------------------------------------

_PRESENTATION_PREFIXES = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
                          "a": "http://schemas.openxmlformats.org/drawingml/2006/main"}


def presentation_structure(source):
    """The shapes of each slide with their connectors as JSON, and the source of the charts and diagrams, as Markdown.

    The ids tell what a connector joins. Nothing is concluded from shapes that stand near each other, and
    this is no interpretation of what a diagram shows.
    """
    with ZipFile(source) as archive:
        presentation = parse_xml(archive.read("ppt/presentation.xml"))
        relationships = parse_xml(archive.read("ppt/_rels/presentation.xml.rels"))
        targets = {entry.get("Id"): entry.get("Target") for entry in relationships
                   if entry.get("TargetMode") != "External"}
        slides = []
        for number, slide in enumerate(presentation.findall("p:sldIdLst/p:sldId", _PRESENTATION_PREFIXES), 1):
            part = _resolve_target("ppt", targets[slide.get(_RELATIONSHIP + "id")])
            root = parse_xml(archive.read(part))
            slides.append({"slide": number, "part": part, "shapes": _describe_shapes(root)})
        slides_json = json.dumps(slides, ensure_ascii=False, indent=2)
        sections = ["## Presentation source structure\n\n" + code_fence(slides_json, "json")]
        for name in sorted(archive.namelist()):
            if name.startswith(("ppt/charts/chart", "ppt/diagrams/data")) and name.endswith(".xml"):
                data = archive.read(name)
                parse_xml(data)  # only to refuse entities
                source_code = code_fence(data.decode("utf-8-sig"), "xml")
                sections.append("### " + escape_inline_text(name) + "\n\n" + source_code)
        return "\n".join(sections)


def _describe_shapes(slide_root):
    """The id, name, kind, texts and connections of each shape of a slide."""
    connection_tags = {_DRAWINGML + "stCxn", _DRAWINGML + "endCxn"}
    shapes = []
    for shape in slide_root.findall(".//p:spTree/*", _PRESENTATION_PREFIXES):
        properties = shape.find(".//p:cNvPr", _PRESENTATION_PREFIXES)
        if properties is None:
            continue
        shapes.append({
            "id": properties.get("id"),
            "name": properties.get("name"),
            "kind": shape.tag.rsplit("}", 1)[-1],
            "text": [node.text or "" for node in shape.findall(".//a:t", _PRESENTATION_PREFIXES)],
            "connections": [{"endpoint": node.tag.rsplit("}", 1)[-1], **node.attrib}
                            for node in shape.iter() if node.tag in connection_tags],
        })
    return shapes
