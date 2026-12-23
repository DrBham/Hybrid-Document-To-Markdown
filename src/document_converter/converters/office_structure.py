"""Preserve source structure that cannot be represented by flat Markdown."""
import json
import posixpath
import re
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from lxml import etree
from openpyxl.packaging.relationship import RelationshipList

from ..core.models import UnsupportedSource
from ..core.serialization import escape_inline, fenced


_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_DRAWING = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
_ART = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_CHART = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"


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


def worksheet_images(source, selected=()):
    """Resolve drawing anchors to original media bytes without Pillow re-encoding.

    Charts come back as (chart part, location, title and series names, None):
    openpyxl drops charts when it loads a workbook. Text boxes and shapes come back
    as (None, location, text, None) for the same reason. A picture that Excel loads from
    elsewhere comes with its address in place of the bytes.
    """
    with ZipFile(source) as archive:
        workbook = parse_xml(archive.read("xl/workbook.xml"))
        sheet_targets = part_targets(archive, "xl/workbook.xml")
        result = {}
        for sheet in workbook.findall(f"{_MAIN}sheets/{_MAIN}sheet"):
            title = sheet.get("name")
            if selected and title not in selected:
                continue
            entries = result.setdefault(title, [])
            part = sheet_targets[sheet.get(_REL + "id")]
            sheet_xml = parse_xml(archive.read(part))
            drawing_targets = part_targets(archive, part)
            for reference in sheet_xml.findall(_MAIN + "drawing"):
                drawing_part = drawing_targets.get(reference.get(_REL + "id"))
                if drawing_part is not None:
                    entries += drawing_objects(archive, drawing_part)
        return result


def worksheet_objects(source, selected=()):
    """{sheet: [(location, program, shown as an icon, address of a linked file, bytes, (bytes, name) of the preview)]}"""
    from openpyxl.utils import get_column_letter
    with ZipFile(source) as archive:
        names = set(archive.namelist())
        sheet_targets, result = part_targets(archive, "xl/workbook.xml"), {}

        def read(part):
            try:
                return archive.read(part) if part in names else b""
            except BadZipFile:
                return b""

        for sheet in parse_xml(archive.read("xl/workbook.xml")).findall(f"{_MAIN}sheets/{_MAIN}sheet"):
            title, part = sheet.get("name"), sheet_targets.get(sheet.get(_REL + "id"))
            if part not in names or selected and title not in selected:
                continue
            directory, name = posixpath.split(part)
            if not re.search(rb"/(?:oleObject|package)[\"']", read(f"{directory}/_rels/{name}.rels")):
                continue  # reading a large sheet again takes seconds
            targets, links = part_targets(archive, part), part_targets(archive, part, external=True)
            outlines = {}
            for drawing in targets.values():
                if drawing.endswith(".vml") and drawing in names:
                    pictures = part_targets(archive, drawing)
                    # Old Excel versions wrote VML that is not XML.
                    shapes = etree.fromstring(read(drawing), etree.XMLParser(recover=True, resolve_entities=False, no_network=True))
                    for shape in [] if shapes is None else shapes.iter("{urn:schemas-microsoft-com:vml}shape"):
                        image = shape.find("{urn:schemas-microsoft-com:vml}imagedata")
                        key = "" if image is None else image.get("{urn:schemas-microsoft-com:office:office}relid", "")
                        place = re.findall(r"\d+", shape.findtext(".//{urn:schemas-microsoft-com:office:excel}Anchor") or "")
                        outlines[(shape.get("id") or "").rpartition("s")[2]] = (place[0:3:2], pictures.get(key, ""))
            seen, entries = set(), []
            for node in parse_xml(archive.read(part)).iter(_MAIN + "oleObject"):
                number = node.get("shapeId")
                if number in seen:  # the copy for older versions
                    continue
                seen.add(number)
                place, picture = outlines.get(number, ([], ""))
                properties, start = node.find(_MAIN + "objectPr"), node.find(f"{_MAIN}objectPr/{_MAIN}anchor/{_MAIN}from")
                if start is not None:
                    place = [start.findtext(_DRAWING + "col", "0"), start.findtext(_DRAWING + "row", "0")]
                    picture = targets.get(properties.get(_REL + "id"), picture)
                key = node.get(_REL + "id")
                entries.append((get_column_letter(int(place[0]) + 1) + str(int(place[1]) + 1) if len(place) == 2 else "",
                                node.get("progId") or "", node.get("dvAspect") == "DVASPECT_ICON", links.get(key) or node.get("link") or "",
                                read(targets.get(key, "")), (read(picture), picture)))
            if entries:
                result[title] = entries
        return result


def drawing_objects(archive, drawing_part):
    """The pictures, text boxes and charts of one drawing from top to bottom, as worksheet_images returns them."""
    from openpyxl.utils import get_column_letter
    entries, media, image_targets = [], {}, part_targets(archive, drawing_part)
    linked = part_targets(archive, drawing_part, external=True)

    def place(anchor):
        return [int(anchor.findtext(f"{_DRAWING}from/{_DRAWING}{part}", "0")) for part in ("row", "col")]

    for anchor in sorted(parse_xml(archive.read(drawing_part)), key=place):  # the file has them in the order they overlap
        start = anchor.find(_DRAWING + "from")
        location = "absolute drawing anchor"
        if start is not None:
            location = get_column_letter(int(start.findtext(_DRAWING + "col")) + 1) + str(int(start.findtext(_DRAWING + "row")) + 1)
        for picture in anchor.iter(_DRAWING + "pic"):
            description = picture.find(".//" + _DRAWING + "cNvPr")
            alt = description.get("descr") if description is not None else None
            for blip in picture.iter(_ART + "blip"):
                if not blip.get(_REL + "embed") and blip.get(_REL + "link") in linked:
                    entries.append(("", location, alt, linked[blip.get(_REL + "link")]))
                    continue
                media_part = image_targets.get(blip.get(_REL + "embed"))
                if media_part is not None:
                    if media_part not in media:  # one picture may stand in thousands of places
                        media[media_part] = archive.read(media_part)
                    entries.append((media_part, location, alt, media[media_part]))
        for shape in anchor.iter(_DRAWING + "txBody"):
            text = "\n".join("".join(run.text or "" for run in paragraph.iter(_ART + "t"))
                             for paragraph in shape.iter(_ART + "p")).strip()
            if text:
                entries.append((None, location, text, None))
        for reference in anchor.iter(_CHART + "chart"):
            chart_part = image_targets.get(reference.get(_REL + "id"))
            if chart_part is None or chart_part not in archive.namelist():
                continue
            chart_xml = parse_xml(archive.read(chart_part))
            # Chart, axis and series titles all sit in c:tx, as rich text or a cached value.
            names = [label.findtext(f".//{_CHART}v") or "".join(t.text or "" for t in label.iter(_ART + "t"))
                     for label in chart_xml.iter(_CHART + "tx")]
            entries.append((chart_part, location, "; ".join(dict.fromkeys(n for n in names if n)), None))
    return entries


def _relationship(self, key):
    """openpyxl searches all relationships again for every link: minutes for a long list of addresses."""
    if getattr(self, "_known", None) != len(self):
        self._known, self._by_id = len(self), {entry.Id: entry for entry in reversed(self)}
    return self._by_id[key]


RelationshipList.get = _relationship

_FORMAT_TOKEN = re.compile(r'"([^"]*)"|\\(.)|\[\$([^\]-]*)[^\]]*\]|\[[^\]]*\]|[_*].|([$€£¥ ])|([0#?][0#?,./]*)|.')


def number_text(raw, number_format):
    """A stored number as Excel presents its meaning: 15 digits, percent, currency or unit, zero padding.

    Decimals are never rounded to the display format, so no stored precision is lost.
    """
    raw = str(raw)
    try:
        value = float(raw)
    except ValueError:
        return raw
    # Excel shows 15 significant digits. Digits 16 and 17 of a fraction are binary noise such as
    # 0.23019999999999999; any other length was written on purpose and stays as it is.
    fraction = re.fullmatch(r"-?0*\.?0*(\d+\.?\d*)", raw)
    noisy = fraction is None or "." in raw and len(fraction[1].replace(".", "")) in (16, 17)
    text = format(value, ".15g") if noisy or raw.endswith(".0") else raw
    section = str(number_format or "General").split(";")[0]
    if section == "General":
        return text
    if re.fullmatch("0+", section) and text.isdigit():
        return text.zfill(len(section))  # codes such as 00123
    prefix, suffix, digits, percent = "", "", "", False
    for token in _FORMAT_TOKEN.finditer(section):
        percent = percent or token[0] == "%"  # a quoted one is only text
        literal = token[1] or token[2] or token[3] or token[4] or ("%" if token[0] == "%" else "")
        if token[5]:
            digits += token[5]
        elif digits:
            suffix += literal
        else:
            prefix += literal
    if not digits or digits.endswith(","):  # text-only, or scaled to thousands or millions
        return text
    if percent:
        text = format(value * 100, ".15g")
    sign, text = ("-", text[1:]) if text.startswith("-") else ("", text)
    return sign + prefix.lstrip() + text + suffix.rstrip()


def parse_xml(data):
    probe = data.replace(b"\x00", b"").upper()
    if b"<!DOCTYPE" in probe or b"<!ENTITY" in probe:
        raise ValueError("DTD/entity declarations are unsupported in Office XML")
    return ET.fromstring(data)


def remember_merges(reader):
    """Stands in for openpyxl's own step, which makes a cell for every place of a merged range, a million for one column."""
    from openpyxl.worksheet.cell_range import CellRange, MultiCellRange
    if not reader.parser.merged_cells:
        return
    cells, ranges, work = reader.ws._cells, [], 0
    for merged in reader.parser.merged_cells.mergeCell:
        area = CellRange(merged.ref)
        ranges.append(area)
        size = (area.max_row - area.min_row + 1) * (area.max_col - area.min_col + 1)
        work += min(size, len(cells))
        if work > 5_000_000:
            continue  # only a hostile file merges that much
        covered = area.cells if size <= len(cells) else [
            place for place in cells if area.min_row <= place[0] <= area.max_row and area.min_col <= place[1] <= area.max_col]
        for place in covered:
            if place != (area.min_row, area.min_col) and place in cells:
                cells[place].value = None  # Excel does not show it
    reader.ws.merged_cells = MultiCellRange(ranges)


def worksheet_values(source, max_cells, selected=()):
    """Read literal <v> text before numeric coercion by openpyxl."""
    main = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    relation = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    with ZipFile(source) as archive:
        workbook = parse_xml(archive.read("xl/workbook.xml"))
        rels = parse_xml(archive.read("xl/_rels/workbook.xml.rels"))
        targets = {r.get("Id"): r.get("Target") for r in rels if r.get("TargetMode") != "External"}
        values, count = {}, 0
        for sheet in workbook.findall(f"{main}sheets/{main}sheet"):
            target = targets[sheet.get(relation)]
            part = target.lstrip("/") if target.startswith("/") else posixpath.normpath("xl/" + target)
            data = archive.read(part)
            count += data.count(b"<c ") if not selected or sheet.get("name") in selected else 0
            if count > max_cells:  # building the trees would take most of the memory
                raise UnsupportedSource(f"This workbook has more than {max_cells:,} cells. Split it, or delete unused rows and columns.")
            root = parse_xml(data)
            values[sheet.get("name")] = {
                cell.get("r"): {"xml_value": cell.findtext(main + "v"),
                                "xml_type": cell.get("t", "n"),
                                "xml_formula": cell.findtext(main + "f")}
                for cell in root.iter(main + "c")
            }
        return values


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
