"""Preserve source structure that cannot be represented by flat Markdown."""
import json
import posixpath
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


def drawing_objects(archive, drawing_part, states=None):
    """What one worksheet drawing holds, from top to bottom, with the cell where it starts.

    Pictures are (media part, location, description, bytes), or in place of the bytes the address of a
    picture from elsewhere (empty for a missing one), charts (chart part, location, title and
    series names, None), text boxes, shapes and diagrams (None, location, text, None).
    ``states`` has a mark for every check box, by the id of its shape.
    """
    from openpyxl.utils import get_column_letter
    entries, media, image_targets = [], {}, part_targets(archive, drawing_part)
    linked = part_targets(archive, drawing_part, external=True)

    def place(anchor):
        return [int(anchor.findtext(f"{_DRAWING}from/{_DRAWING}{part}", "0")) for part in ("row", "col")]

    for anchor in sorted(parse_xml(archive.read(drawing_part)), key=place):  # the file has them in the order they overlap
        for parent in [node for node in anchor.iter() if any(child.tag == _COMPATIBILITY + "Fallback" for child in node)]:
            if next(parent.iter(_DRAWING + "graphicFrame"), None) is not None:  # a newer chart or a slicer; the fallback only says that it is one
                for child in [child for child in parent if child.tag == _COMPATIBILITY + "Fallback" and next(child.iter(_ART + "blip"), None) is None]:
                    parent.remove(child)
        start = anchor.find(_DRAWING + "from")
        location = "absolute drawing anchor"
        if start is not None:
            location = get_column_letter(int(start.findtext(_DRAWING + "col")) + 1) + str(int(start.findtext(_DRAWING + "row")) + 1)
        for picture in anchor.iter(_DRAWING + "pic"):
            description = picture.find(".//" + _DRAWING + "cNvPr")
            alt = description.get("descr") if description is not None else None
            for blip in picture.iter(_ART + "blip"):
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
        for shape in anchor.iter(_DRAWING + "sp"):
            text = "\n".join("".join(run.text or "" for run in paragraph.iter(_ART + "t"))
                             for paragraph in shape.iter(_ART + "p"))
            properties = shape.find(".//" + _DRAWING + "cNvPr")
            state = (states or {}).get(properties.get("id"), "") if properties is not None else ""
            if (state + text).strip():
                entries.append((None, location, (state + text).strip(), None))
        for reference in anchor.iter(_DIAGRAM + "relIds"):
            data_part = image_targets.get(reference.get(_REL + "dm"))
            if data_part in archive.namelist():
                texts = [run.text or "" for run in parse_xml(archive.read(data_part)).iter(_ART + "t")]
                entries.append((None, location, "Diagram: " + "; ".join(filter(None, texts)), None))
        for reference in anchor.iter(_CHART + "chart"):
            chart_part = image_targets.get(reference.get(_REL + "id"))
            if chart_part is None or chart_part not in archive.namelist():
                continue
            chart_xml = parse_xml(archive.read(chart_part))
            # Chart, axis and series titles all sit in c:tx, as rich text or a cached value.
            names = [label.findtext(f".//{_CHART}v") or "".join(t.text or "" for t in label.iter(_ART + "t"))
                     for label in chart_xml.iter(_CHART + "tx")]
            entries.append((chart_part, location, "; ".join(dict.fromkeys(n for n in names if n)), None))
        for reference in anchor.iter(_CHART_EX + "chart"):
            chart_part = image_targets.get(reference.get(_REL + "id"))
            if chart_part in archive.namelist():
                names = [label.findtext(f".//{_CHART_EX}v") or "".join(t.text or "" for t in label.iter(_ART + "t"))
                         for label in parse_xml(archive.read(chart_part)).iter(_CHART_EX + "tx")]
                entries.append((chart_part, location, "; ".join(dict.fromkeys(n for n in names if n)), None))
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
