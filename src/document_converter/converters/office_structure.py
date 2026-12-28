"""Preserve source structure that cannot be represented by flat Markdown."""
import json
import posixpath
import re
from uuid import uuid4
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from ..core.serialization import escape_inline, fenced


_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_DRAWING = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
_ART = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_COMPATIBILITY = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
_CHART_EX = "{http://schemas.microsoft.com/office/drawing/2014/chartex}"
_CHART = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
_DIAGRAM = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}"
_ON_CHART = "{http://schemas.openxmlformats.org/drawingml/2006/chartDrawing}"
_EQUATION = "{http://schemas.microsoft.com/office/drawing/2010/main}m"


def part_targets(archive, owner, external=False):
    """{relationship id: part inside the package} of one part; with ``external`` the links that leave it instead."""
    directory, name = posixpath.split(owner)
    rel_path = posixpath.join(directory, "_rels", name + ".rels")
    if rel_path not in archive.namelist():
        return {}
    entries = {entry.get("Id"): entry.get("Target", "") for entry in parse_xml(archive.read(rel_path))
               if (entry.get("TargetMode") == "External") == external}
    return entries if external else {
        name: target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(directory, target))
        for name, target in entries.items()}


def _words(node):
    """The text of a shape or a title; a break and a new paragraph start a line."""
    return "\n".join("".join("\n" if run.tag == _ART + "br" else run.text or "" for run in paragraph.iter() if run.tag in {_ART + "t", _ART + "br"})
                     for paragraph in node.iter(_ART + "p"))


def _anchors(root):
    """The anchors of a drawing; Excel wraps those of form controls in a choice between versions."""
    for node in root:
        if node.tag == _COMPATIBILITY + "AlternateContent":
            yield from next((version for version in node if len(version)), ())
        else:
            yield node


def _alternative(node):
    """The alternative text of a shape, a picture or a chart."""
    properties = node.find(f".//{_DRAWING}cNvPr")
    return "" if properties is None else ": ".join(filter(None, (properties.get("title"), properties.get("descr"))))


def _chart_names(archive, part, root):
    """What stands in a chart: its titles, series, labels, trend lines, units and the texts drawn on it."""
    names = []
    for node in root.iter():
        if node.tag in {_CHART + "tx", _CHART_EX + "tx"}:
            names.append(" ".join(value.text or "" for value in node.iter(node.tag[:-2] + "v")).strip() or _words(node))
        elif node.tag == _CHART + "trendline":
            names.append(node.findtext(_CHART + "name"))
        elif node.tag == _CHART + "dispUnits" and node.find(_CHART + "dispUnitsLbl") is not None and node.find(f".//{_CHART}tx") is None:
            unit = node.find(_CHART + "builtInUnit")
            names.append("" if unit is None else re.sub("(?=[A-Z])", " ", unit.get("val", "")).capitalize())
        elif node.tag == _CHART + "userShapes":
            drawn = part_targets(archive, part).get(node.get(_REL + "id"))
            if drawn in archive.namelist():
                names += [_words(shape) for shape in parse_xml(archive.read(drawn)).iter(_ON_CHART + "sp")]
    return list(dict.fromkeys(name for name in names if name and name.strip()))


def _diagram_texts(data):
    """The texts of a SmartArt graphic in the order of its outline, then those on its arrows."""
    from .docx_structure import diagram_items
    from lxml import etree
    parse_xml(data)  # it refuses entities
    texts = [text for _, text in diagram_items(etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True)))]
    others = [" ".join(_words(point).split()) for point in parse_xml(data).iter(_DIAGRAM + "pt") if point.get("type") in {"parTrans", "sibTrans"}]
    return texts + list(filter(None, others))


def _set_equations(anchor, equations):
    """Put a token in the place of every equation; ``equations`` gets its Markdown."""
    for node in anchor.iter(_EQUATION):
        if len(node):
            from lxml import etree
            from .docx_structure import equation_markdown
            token = "HDMMATH" + uuid4().hex.upper()
            equations[token] = equation_markdown(etree.fromstring(ET.tostring(node[0])))[0]
            node.clear()
            ET.SubElement(node, _ART + "t").text = token


def drawing_objects(archive, drawing_part, states=None, equations=None):
    """What one worksheet drawing holds, from top to bottom, with the cell where it starts.

    Pictures are (media part, location, description, bytes), or in place of the bytes the address of a
    picture from elsewhere (empty for a missing one), charts (chart part, location, title and
    series names, None), text boxes, shapes and diagrams (None, location, text, None), and what a
    click on one of them opens (None, location, address, "link").
    ``states`` has a mark for every form control, by the id of its shape; ``equations`` gets
    {token in a text: Markdown}.
    """
    from openpyxl.utils import get_column_letter
    from .docx_structure import _meaningful_alt
    entries, media, image_targets = [], {}, part_targets(archive, drawing_part)
    linked = part_targets(archive, drawing_part, external=True)

    def place(anchor):
        return [int(anchor.findtext(f"{_DRAWING}from/{_DRAWING}{part}", "0")) for part in ("row", "col")]

    def pictures(parent, location, alt):
        for blip in parent.iter(_ART + "blip"):
            key = blip.get(_REL + "embed") or blip.get(_REL + "link")
            media_part = image_targets.get(key)
            if media_part is None:
                if key in linked:
                    entries.append(("", location, alt, linked[key]))
                continue
            if media_part not in media:  # one picture may stand in thousands of places
                try:
                    media[media_part] = archive.read(media_part)
                except Exception:  # missing or damaged: it is named, like one on a disk
                    media[media_part] = ""
            entries.append((media_part, location, alt, media[media_part]))

    for anchor in sorted(_anchors(parse_xml(archive.read(drawing_part))), key=place):  # the file has them in the order they overlap
        for parent in [node for node in anchor.iter() if any(child.tag == _COMPATIBILITY + "Fallback" for child in node)]:
            newer = next(parent.iter(_DRAWING + "graphicFrame"), None) is not None  # a newer chart or a slicer; the fallback only says that it is one
            if newer or next(parent.iter(_EQUATION), None) is not None:
                for child in [child for child in parent if child.tag == _COMPATIBILITY + "Fallback"
                              and not (newer and next(child.iter(_ART + "blip"), None) is not None)]:
                    parent.remove(child)
        if equations is not None:
            _set_equations(anchor, equations)
        start = anchor.find(_DRAWING + "from")
        location = "absolute drawing anchor"
        if start is not None:
            location = get_column_letter(int(start.findtext(_DRAWING + "col")) + 1) + str(int(start.findtext(_DRAWING + "row")) + 1)
        for picture in anchor.iter(_DRAWING + "pic"):
            pictures(picture, location, _alternative(picture))
        for kind in ("sp", "cxnSp", "grpSp"):
            for shape in anchor.iter(_DRAWING + kind):
                own = shape.find(f"{_DRAWING}nv{kind[0].upper()}{kind[1:]}Pr/{_DRAWING}cNvPr")
                text = _words(shape) if kind == "sp" else ""
                state = (states or {}).get(own.get("id"), "") if own is not None and kind == "sp" else ""
                alt = _alternative(shape) if own is not None else ""
                filling = shape.find(f"{_DRAWING}spPr/{_ART}blipFill")
                if filling is not None and filling.find(_ART + "tile") is None:  # a tiled one is a pattern
                    pictures(filling, location, alt)
                elif _meaningful_alt(alt) and alt.strip() != text.strip():
                    text = f"{text.strip()} (alternative text: {alt})" if text.strip() else f"Shape: {alt}"
                if (state + text).strip():
                    entries.append((None, location, (state + text).strip(), None))
        for link in anchor.iter(_ART + "hlinkClick"):
            key = link.get(_REL + "id")
            target = linked.get(key) or image_targets.get(key, "").partition("#")[2]
            if target:
                entries.append((None, location, target, "link"))
        for frame in anchor.iter(_DRAWING + "graphicFrame"):
            alt = _alternative(frame)
            described = [f"alternative text: {alt}"] if _meaningful_alt(alt) else []
            for reference in frame.iter(_DIAGRAM + "relIds"):
                data_part = image_targets.get(reference.get(_REL + "dm"))
                if data_part in archive.namelist():
                    entries.append((None, location, "Diagram: " + "; ".join(_diagram_texts(archive.read(data_part)) + described), None))
            for reference in frame.iter():
                chart_part = image_targets.get(reference.get(_REL + "id")) if reference.tag in {_CHART + "chart", _CHART_EX + "chart"} else None
                if chart_part in archive.namelist():
                    names = _chart_names(archive, chart_part, parse_xml(archive.read(chart_part)))
                    entries.append((chart_part, location, "; ".join(names + described), None))
    return entries


def newer_chart_rows(root):
    """The stored points of a waterfall, treemap, funnel or other chart of Excel 2016."""
    rows = []
    for data in root.iter("{*}data"):
        levels = [{int(point.get("idx")): point.text or "" for point in level.iter("{*}pt")} for level in data.iter("{*}lvl")]
        rows += [[level.get(index, "") for level in levels] for index in sorted(set().union(*levels))]
    return rows


def parse_xml(data):
    probe = data.replace(b"\x00", b"").upper()
    if b"<!DOCTYPE" in probe or b"<!ENTITY" in probe:
        raise ValueError("DTD/entity declarations are unsupported in Office XML")
    return ET.fromstring(data)


def presentation_structure(source):
    """Expose actual shape/connector IDs and chart/diagram source parts.

    IDs express topology when present. We never infer a relationship from
    proximity or claim that this is a visual interpretation of the diagram.
    """
    with ZipFile(source) as archive:
        presentation = parse_xml(archive.read("ppt/presentation.xml"))
        rels = parse_xml(archive.read("ppt/_rels/presentation.xml.rels"))
        lookup = {r.get("Id"): r.get("Target") for r in rels if r.get("TargetMode") != "External"}
        ns = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
              "a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        relation = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
        records = []
        for index, slide in enumerate(presentation.findall("p:sldIdLst/p:sldId", ns), 1):
            target = lookup[slide.get(relation)]
            part = target.lstrip("/") if target.startswith("/") else posixpath.normpath("ppt/" + target)
            root = parse_xml(archive.read(part))
            shapes = []
            for shape in root.findall(".//p:spTree/*", ns):
                ids = shape.findall(".//p:cNvPr", ns)
                if not ids:
                    continue
                shapes.append({"id": ids[0].get("id"), "name": ids[0].get("name"),
                               "kind": shape.tag.rsplit("}", 1)[-1],
                               "text": [n.text or "" for n in shape.findall(".//a:t", ns)],
                               "connections": [{"endpoint": n.tag.rsplit("}", 1)[-1], **n.attrib}
                                               for n in shape.iter() if n.tag in {"{" + ns["a"] + "}stCxn", "{" + ns["a"] + "}endCxn"}]})
            records.append({"slide": index, "part": part, "shapes": shapes})
        sections = ["## Presentation source structure\n\n" + fenced(json.dumps(records, ensure_ascii=False, indent=2), "json")]
        for name in sorted(archive.namelist()):
            if name.startswith(("ppt/charts/chart", "ppt/diagrams/data")) and name.endswith(".xml"):
                data = archive.read(name)
                parse_xml(data)
                sections.append("### " + escape_inline(name) + "\n\n" + fenced(data.decode("utf-8-sig"), "xml"))
        return "\n".join(sections)
