"""Preserve source structure that cannot be represented by flat Markdown."""
import json
import posixpath
import re
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from ..core.serialization import fenced


def worksheet_images(source, selected=()):
    """Resolve drawing anchors to original media bytes without Pillow re-encoding.

    Charts come back as (chart part, location, title and series names, None):
    openpyxl drops charts when it loads a workbook. Text boxes and shapes come back
    as (None, location, text, None) for the same reason.
    """
    from openpyxl.utils import get_column_letter
    main = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    rel = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    drawing = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
    art = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    chart = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
    with ZipFile(source) as archive:
        def targets(owner):
            directory, name = posixpath.split(owner)
            rel_path = posixpath.join(directory, "_rels", name + ".rels")
            if rel_path not in archive.namelist():
                return {}
            return {entry.get("Id"): (entry.get("Target").lstrip("/") if entry.get("Target").startswith("/") else posixpath.normpath(posixpath.join(directory, entry.get("Target"))))
                    for entry in parse_xml(archive.read(rel_path)) if entry.get("TargetMode") != "External"}
        workbook = parse_xml(archive.read("xl/workbook.xml"))
        sheet_targets = targets("xl/workbook.xml")
        result = {}
        for sheet in workbook.findall(f"{main}sheets/{main}sheet"):
            title = sheet.get("name")
            if selected and title not in selected:
                continue
            entries = result.setdefault(title, [])
            part = sheet_targets[sheet.get(rel + "id")]
            sheet_xml = parse_xml(archive.read(part))
            drawing_targets = targets(part)
            for reference in sheet_xml.findall(main + "drawing"):
                drawing_part = drawing_targets.get(reference.get(rel + "id"))
                if drawing_part is None:
                    continue
                image_targets = targets(drawing_part)
                for anchor in parse_xml(archive.read(drawing_part)):
                    start = anchor.find(drawing + "from")
                    location = "absolute drawing anchor"
                    if start is not None:
                        location = get_column_letter(int(start.findtext(drawing + "col")) + 1) + str(int(start.findtext(drawing + "row")) + 1)
                    for picture in anchor.iter(drawing + "pic"):
                        description = picture.find(".//" + drawing + "cNvPr")
                        alt = description.get("descr") if description is not None else None
                        for blip in picture.iter(art + "blip"):
                            media_part = image_targets.get(blip.get(rel + "embed"))
                            if media_part is not None:
                                entries.append((media_part, location, alt, archive.read(media_part)))
                    for shape in anchor.iter(drawing + "txBody"):
                        text = "\n".join("".join(run.text or "" for run in paragraph.iter(art + "t"))
                                         for paragraph in shape.iter(art + "p")).strip()
                        if text:
                            entries.append((None, location, text, None))
                    for reference in anchor.iter(chart + "chart"):
                        chart_part = image_targets.get(reference.get(rel + "id"))
                        if chart_part is None or chart_part not in archive.namelist():
                            continue
                        chart_xml = parse_xml(archive.read(chart_part))
                        # Chart, axis and series titles all sit in c:tx, as rich text or a cached value.
                        names = [label.findtext(f".//{chart}v") or "".join(t.text or "" for t in label.iter(art + "t"))
                                 for label in chart_xml.iter(chart + "tx")]
                        entries.append((chart_part, location, "; ".join(dict.fromkeys(n for n in names if n)), None))
        return result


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
    prefix, suffix, digits = "", "", ""
    for token in _FORMAT_TOKEN.finditer(section):
        literal = token[1] or token[2] or token[3] or token[4] or ("%" if token[0] == "%" else "")
        if token[5]:
            digits += token[5]
        elif digits:
            suffix += literal
        else:
            prefix += literal
    if not digits or digits.endswith(","):  # text-only, or scaled to thousands or millions
        return text
    if "%" in prefix + suffix:
        text = format(value * 100, ".15g")
    sign, text = ("-", text[1:]) if text.startswith("-") else ("", text)
    return sign + prefix.lstrip() + text + suffix.rstrip()


def parse_xml(data):
    probe = data.replace(b"\x00", b"").upper()
    if b"<!DOCTYPE" in probe or b"<!ENTITY" in probe:
        raise ValueError("DTD/entity declarations are unsupported in Office XML")
    return ET.fromstring(data)


def worksheet_values(source):
    """Read literal <v> text before numeric coercion by openpyxl."""
    main = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    relation = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    with ZipFile(source) as archive:
        workbook = parse_xml(archive.read("xl/workbook.xml"))
        rels = parse_xml(archive.read("xl/_rels/workbook.xml.rels"))
        targets = {r.get("Id"): r.get("Target") for r in rels if r.get("TargetMode") != "External"}
        values = {}
        for sheet in workbook.findall(f"{main}sheets/{main}sheet"):
            target = targets[sheet.get(relation)]
            part = target.lstrip("/") if target.startswith("/") else posixpath.normpath("xl/" + target)
            root = parse_xml(archive.read(part))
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
                sections.append("### " + name + "\n\n" + fenced(data.decode("utf-8-sig"), "xml"))
        return "\n".join(sections)
