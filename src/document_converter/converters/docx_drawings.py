"""The drawings of Word files: shapes, text boxes, pictures, charts, diagrams and embedded files.

Mammoth shows only pictures and the text boxes of older files. The functions change the tree of a part, so that mammoth
finds the rest as text, tables or links beside the drawing. docx_structure calls them in its order of steps; legacy_word
and office_structure use the rules for captions and alternative texts.
"""
import posixpath
import re
import unicodedata
from itertools import islice
from urllib.parse import quote
from zipfile import BadZipFile

from lxml import etree

from ..core.markdown_escaping import description_without_path
from .docx_fields import SIMPLE_LINK_PATTERN, simplify_link_fields
from .docx_numbering import ListLabel, new_list_token
from .docx_xml import (COMPATIBILITY, MODERN_CHART_TAG, OLE_OBJECT, PICTURE, RELATIONSHIP, VML, WORD_DRAWING,
                       append_table_row, build_paragraph, build_run, chart_tag, diagram_tag, drawing_tag,
                       external_targets, find_ancestor, paragraph_style_id, paragraph_text, parse_part,
                       relationships_part, replace_node, resolve_target, word_tag)
from .embedded_files import NOT_CONVERTED_WARNING, linked_file_name
from .html_converter import REMOTE_PICTURE_WARNING, url_scheme
from .office_charts import chart_rows, diagram_items, modern_chart

# "Figure 3:", "Tabel 2.1." and the like at the start of a caption.
CAPTION_PATTERN = re.compile(r"^\s*[^\W\d_]{2,20}\.?\s+(?:\d+|[IVXLC]+)(?:[.\-–]\d+)*\s*[.:\-–]", re.I)


# Shapes and text boxes --------------------------------------------------------------------------------------

def resolve_drawing_versions(root, relationships, as_list=False):
    """Keep one version of each drawing, and move the texts of its shapes to where mammoth reads them.

    ``as_list`` is for headers, footers and comments, of which only the text is listed.
    """
    for node in list(root.iter(COMPATIBILITY + "AlternateContent")):
        if node.getparent() is not None:
            replace_node(node, _choose_drawing_version(node))
    _show_shape_links(root, relationships, as_list)
    for word_art in list(root.iter(VML + "textpath")):  # WordArt of older files
        run, text = find_ancestor(word_art, "r"), " ".join((word_art.get("string") or "").split())
        if run is not None and text:
            # In the same run, so that it is hidden with it; the spaces part it from its neighbours.
            run.extend(build_run(f" {text} "))
    for body in list(root.iter(drawing_tag("txBody"))):  # a drawing pasted from another program
        body.tag = word_tag("txbxContent")
        for line in list(body):
            text = "".join((node.text or "") if node.tag == drawing_tag("t") else " "
                           for node in line.iter(drawing_tag("t"), drawing_tag("br")))
            body.remove(line)
            if text.strip():
                body.append(build_paragraph(build_run(text)))
    for box in list(root.iter(word_tag("txbxContent"))):
        _expose_text_box(box)


def _choose_drawing_version(alternate):
    """The elements of the version of a drawing that says most; files have one for newer and one for older programs."""
    fallback, choice = alternate.find(COMPATIBILITY + "Fallback"), alternate.find(COMPATIBILITY + "Choice")
    kept = [] if fallback is None else list(fallback)  # mammoth reads this older one
    if choice is None:
        return kept
    if not kept or _has_lost_text_boxes(fallback, choice):
        return list(choice)
    if next(choice.iter(MODERN_CHART_TAG), None) is not None:
        return kept + list(choice)  # the picture of a chart, and the chart for its numbers
    return kept


def _has_lost_text_boxes(fallback, choice):
    """Whether only the newer version has text boxes, with words or in place of no picture at all."""
    if next(fallback.iter(word_tag("txbxContent")), None) is not None:
        return False
    has_picture = next(fallback.iter(VML + "imagedata"), None) is not None
    return any(not has_picture or "".join(box.itertext(word_tag("t"))).strip()
               for box in choice.iter(word_tag("txbxContent")))


def _expose_text_box(box):
    """Put a text box of a newer drawing into an old one, which mammoth reads, and name its shape as mammoth does."""
    drawing = find_ancestor(box, "drawing")
    if drawing is not None:
        old_drawing = etree.Element(word_tag("pict"))
        old_drawing.append(box)
        drawing.addprevious(old_drawing)
        for description in drawing.iter(WORD_DRAWING + "docPr"):  # the words of the box say it better
            description.attrib.pop("descr", None)
    for parent in box.iterancestors():
        if parent.tag in {word_tag("pict"), word_tag("p")}:
            break
        if parent.tag.startswith(VML):
            known_shapes = {"shape", "rect", "roundrect", "group", "textbox"}  # not v:oval, v:line...
            if parent.tag.removeprefix(VML) not in known_shapes:
                parent.tag = VML + "shape"


def _show_shape_links(root, relationships, as_list):
    """Write the address of a link on a text box or another shape after its words.

    Mammoth reads such links only on the pictures of newer files.
    """
    addresses = external_targets(relationships)
    simplify_link_fields(root)
    outer_links = _find_links_around_drawings(root, addresses)
    for drawing in reversed(list(outer_links)):  # what stands in a box first
        outer_link = outer_links[drawing]
        found = [shape.attrib.pop("href") for shape in drawing.iter()
                 if isinstance(shape.tag, str) and shape.tag.startswith(VML) and shape.get("href")]
        is_picture = drawing.find(f".//{drawing_tag('graphicData')}/{PICTURE}pic") is not None
        if as_list or not is_picture:
            for link in list(drawing.iter(drawing_tag("hlinkClick"))):
                found.append(addresses.get(link.get(RELATIONSHIP + "id")) or "")
                link.getparent().remove(link)
        if as_list and next(drawing.iter(drawing_tag("blip"), VML + "imagedata"), None) is not None:
            is_picture = True
        box = next(drawing.iter(word_tag("txbxContent")), None)
        stands_in_link = bool(outer_link) and box is None
        if stands_in_link:
            found = [] if is_picture else [outer_link]  # mammoth keeps the link on a picture, but no other drawing
        run = find_ancestor(drawing, "r")
        for address in dict.fromkeys(quote(address.strip(), safe=":/?#@!$&*+,;=%~'()") for address in found):
            if run is None or url_scheme(address) not in {"http", "https", "mailto"}:
                continue
            if stands_in_link:
                run.addnext(build_run(f" {address} " if as_list else address))
            elif box is not None:
                box.append(_build_link(address))
            else:
                for part in (build_run(" "), *reversed(_build_link(address)), build_run(" ")):
                    run.addnext(part)


def _find_links_around_drawings(root, addresses):
    """{drawing: address of the link in the text that it stands in, or None}"""
    outer_links = {}
    open_codes = []  # the codes of the open fields
    for node in root.iter(word_tag("fldChar"), word_tag("instrText"), word_tag("drawing"), word_tag("pict")):
        kind = node.get(word_tag("fldCharType"))
        if kind == "begin":
            open_codes.append("")
        elif open_codes and kind == "end":
            open_codes.pop()
        elif open_codes and node.tag == word_tag("instrText"):
            open_codes[-1] += node.text or ""
        elif node.tag in {word_tag("drawing"), word_tag("pict")}:
            holder = find_ancestor(node, "hyperlink", "txbxContent")
            link_field = SIMPLE_LINK_PATTERN.fullmatch(open_codes[-1]) if open_codes else None
            if holder is not None and holder.tag == word_tag("hyperlink"):
                outer_links[node] = addresses.get(holder.get(RELATIONSHIP + "id"))
            else:
                outer_links[node] = link_field and link_field[1]
    return outer_links


def _build_link(address):
    """A paragraph with an address as a link, in the form of a HYPERLINK field."""
    line = build_paragraph()
    for part in ("begin", "code", "separate", "result", "end"):
        run = build_run(address if part == "result" else "")
        content = run[0]
        if part == "code":
            content.tag, content.text = word_tag("instrText"), f' HYPERLINK "{address}" '
        elif part != "result":
            content.tag = word_tag("fldChar")
            content.set(word_tag("fldCharType"), part)
        line.append(run)
    return line


# Pictures and their descriptions ----------------------------------------------------------------------------

def meaningful_alt_text(text):
    """Whether an alternative text says something: two letters of one script, and no noise from a wrong encoding."""
    count_by_script = {}
    for character in (text or "").strip():
        if unicodedata.category(character) in {"Cn", "Co", "Cs"}:
            return False
        if character.isalnum():
            try:
                script = unicodedata.name(character).split()[0]
            except ValueError:
                return False
            count_by_script[script] = count_by_script.get(script, 0) + 1
    return max(count_by_script.values(), default=0) >= 2


def _clean_description(text):
    """A description in one line, without the path of the picture that some programs write into it."""
    return " ".join(description_without_path(text or "").split())


def picture_description(picture):
    """The alternative text of a picture, or an empty text."""
    drawing = find_ancestor(picture, "drawing", "pict")
    described = next((picture if drawing is None else drawing).iter(WORD_DRAWING + "docPr"), None)
    if described is None:
        text = picture.getparent().get("alt")
    else:
        text = described.get("descr") or described.get("title")
    text = _clean_description(text)
    return text if meaningful_alt_text(text) else ""


def describe_drawings(root):
    """Write the alternative text of each drawing of which nothing else can be shown, such as an arrow."""
    shown_tags = (drawing_tag("blip"), VML + "imagedata", VML + "textpath", word_tag("txbxContent"), chart_tag("chart"),
                  MODERN_CHART_TAG, diagram_tag("relIds"))
    for drawing in list(root.iter(word_tag("drawing"), word_tag("pict"))):
        described = next(drawing.iter(WORD_DRAWING + "docPr"), None)
        if described is None:
            texts = (shape.get("alt") for shape in drawing.iter()
                     if isinstance(shape.tag, str) and shape.tag.startswith(VML))
            text = next(filter(None, texts), None)
        else:
            text = described.get("descr")
        run = find_ancestor(drawing, "r")
        if run is not None and meaningful_alt_text(text) and next(drawing.iter(*shown_tags), None) is None:
            run.append(build_run(f"[Drawing not included: {_clean_description(text)}]")[0])


def describe_old_pictures(root):
    """Put the pictures of older files into the form of newer ones, where mammoth reads their description."""
    for picture in list(root.iter(VML + "imagedata")):
        text, key = _clean_description(picture.getparent().get("alt")), picture.get(RELATIONSHIP + "id")
        if not key or not meaningful_alt_text(text):
            continue
        new_picture = etree.Element(WORD_DRAWING + "inline")
        etree.SubElement(new_picture, WORD_DRAWING + "docPr", descr=text)
        parent = new_picture
        for tag in (drawing_tag("graphic"), drawing_tag("graphicData"), PICTURE + "pic", PICTURE + "blipFill"):
            parent = etree.SubElement(parent, tag)
        etree.SubElement(parent, drawing_tag("blip")).set(RELATIONSHIP + "embed", key)
        picture.getparent().replace(picture, new_picture)


def fill_alt_text(root, styles):
    """Describe a picture without a useful alternative text by its caption."""
    for description in root.iter(WORD_DRAWING + "docPr"):
        if meaningful_alt_text(description.get("descr")):
            continue
        paragraph = find_ancestor(description, "p")
        caption = None if paragraph is None else _nearby_caption(paragraph, styles)
        if caption:
            description.set("descr", caption)
        elif "descr" in description.attrib:
            del description.attrib["descr"]


def _nearby_caption(paragraph, styles):
    """The nearest caption: in the paragraph of the picture, in the two with text after it, or in the two before it."""
    candidates = [paragraph]
    for is_before in (False, True):
        found_count = 0
        for sibling in islice(paragraph.itersiblings(preceding=is_before), 20):
            if sibling.tag != word_tag("p"):
                break
            if paragraph_text(sibling):
                candidates.append(sibling)
                found_count += 1
                if found_count == 2:
                    break
    for candidate in candidates:
        text = paragraph_text(candidate)
        if text and _is_caption(candidate, styles):
            return text[:250]
    return None


def _is_caption(paragraph, styles):
    """Whether a paragraph is a caption: by its style, by a field that counts figures, or by words like "Figure 3:"."""
    style = paragraph_style_id(paragraph.find(word_tag("pPr")))
    if "caption" in styles.name(style) or "caption" in (style or "").lower():
        return True
    field_codes = [node.text or "" for node in paragraph.iter(word_tag("instrText"))]
    field_codes += [node.get(word_tag("instr"), "") for node in paragraph.iter(word_tag("fldSimple"))]
    has_figure_number = any(re.match(r"\s*SEQ\b", code) for code in field_codes)
    return has_figure_number or bool(CAPTION_PATTERN.match(paragraph_text(paragraph)))


def name_linked_pictures(root, part_name, word_file):
    """Write a link or a note for each picture that Word loads from an address or a path; mammoth would leave it out.

    Returns the warnings for it.
    """
    relationships_name = relationships_part(part_name)
    if relationships_name not in word_file.names:
        return ()
    addresses = {entry.get("Id"): entry.get("Target") or ""
                 for entry in parse_part(word_file.archive.read(relationships_name))
                 if entry.get("TargetMode") == "External"}
    if not addresses:
        return ()
    warnings = ()
    for picture in list(root.iter(drawing_tag("blip"), VML + "imagedata")):
        keys = (picture.get(RELATIONSHIP + name) for name in ("embed", "id", "link"))
        key = next(filter(None, keys), None)
        run = find_ancestor(picture, "r")
        if key not in addresses or run is None or run.getparent() is None:
            continue
        description = picture_description(picture)
        if url_scheme(addresses[key]) in {"http", "https"}:
            note = etree.Element(word_tag("hyperlink"))
            note.set(RELATIONSHIP + "id", key)
            note.append(build_run(f"Picture: {description}" if description else "Picture"))
            warnings = (REMOTE_PICTURE_WARNING,)
        else:
            note = build_run(f"[Picture not included: {description or 'no description'}]")
        run.addnext(note)
        picture.getparent().remove(picture)
    return warnings


# Charts and diagrams ----------------------------------------------------------------------------------------

def place_graphics(root, part_name, word_file):
    """Write the numbers of charts and the texts of diagrams after the paragraph that shows them.

    Returns whether one of them has nothing that can be read.
    """
    graphics = list(root.iter(chart_tag("chart"), MODERN_CHART_TAG, diagram_tag("relIds")))
    if not graphics:
        return False
    targets = {entry.id: entry.target for entry in word_file.relationships(part_name)}
    has_unread, written_parts = False, set()
    for node in graphics:
        is_diagram = node.tag == diagram_tag("relIds")
        target = targets.get(node.get(RELATIONSHIP + ("dm" if is_diagram else "id")))
        paragraph = find_ancestor(node, "p")
        if paragraph is None or target not in word_file.names:
            has_unread = True
            continue
        if target in written_parts:
            paragraph.addnext(build_paragraph(build_run(f"[Same {'diagram' if is_diagram else 'chart'} as before]")))
            continue
        written_parts.add(target)
        source = word_file.read(target)
        if source is None:
            has_unread = True
            continue
        if is_diagram:
            blocks = _build_diagram_list(source, word_file.structure)
        else:
            title, rows = chart_rows(source) if node.tag == chart_tag("chart") else modern_chart(source)
            has_unread = has_unread or not rows
            blocks = _build_chart_table(title, rows) + _build_chart_texts(target, word_file)
        for block in reversed(blocks):
            paragraph.addnext(block)
    return has_unread


def _build_chart_table(title, rows):
    """A paragraph with the title of a chart and a table with its numbers."""
    blocks = [build_paragraph(build_run("Chart" + (": " + title if title else "")))]
    if rows:
        table = etree.Element(word_tag("tbl"))
        for row in rows:
            append_table_row(table, [[build_run(value)] for value in row])
        blocks.append(table)
    return blocks


def _build_chart_texts(chart_part, word_file):
    """Paragraphs with the text boxes that somebody drew on a chart."""
    paragraphs = []
    for entry in word_file.relationships(chart_part):
        drawing = word_file.read(entry.target) if entry.kind == "chartUserShapes" else None
        if drawing is None:
            continue
        for line in drawing.iter(drawing_tag("p")):
            text = "".join(node.text or "" for node in line.iter(drawing_tag("t")))
            if text.strip():
                paragraphs.append(build_paragraph(build_run(text)))
    return paragraphs


def _build_diagram_list(source, structure):
    """List items with the texts of a diagram."""
    paragraphs = []
    for level, text in diagram_items(source):
        token = new_list_token()
        structure.lists[token] = ListLabel("bullet", "", level)
        paragraphs.append(build_paragraph(build_run(token), build_run(text)))
    return paragraphs


# Embedded files ---------------------------------------------------------------------------------------------

def place_objects(parts, items, word_file, objects):
    """Convert the files inside the document; what cannot be converted keeps its preview picture."""
    object_nodes = (node for root in parts.values() for node in root.iter(word_tag("object")))
    if any(next(node.iter(OLE_OBJECT), None) is None for node in object_nodes):  # it does not name its file
        objects.warn(NOT_CONVERTED_WARNING)
    for part_name, root in parts.items():
        nodes = list(root.iter(OLE_OBJECT, word_tag("altChunk")))
        if not nodes:
            continue
        if relationships_part(part_name) not in word_file.names:
            objects.warn(NOT_CONVERTED_WARNING)
            continue
        placer = _ObjectPlacer(part_name, items, word_file, objects)
        for node in nodes:
            if node.tag == word_tag("altChunk"):
                placer.place_whole_file(node)
            else:
                placer.place_object(node)


class _ObjectPlacer:
    """Puts what embedded files hold into one part of the document."""

    def __init__(self, part_name, items, word_file, objects):
        self.is_main_part = part_name == "word/document.xml"
        self.items, self.word_file, self.objects = items, word_file, objects
        try:
            entries = parse_part(word_file.archive.read(relationships_part(part_name)))
        except (SyntaxError, BadZipFile):
            entries = ()
        # {relationship id: (target, whether it lies outside the package)}
        self.targets = {entry.get("Id"): (entry.get("Target") or "", entry.get("TargetMode") == "External")
                        for entry in entries}

    def _target(self, key):
        return self.targets.get(key, ("", False))

    def _read(self, key):
        """The bytes of an embedded file, or none when it is missing or damaged."""
        name = resolve_target("word", self._target(key)[0])
        try:
            return self.word_file.archive.read(name) if name in self.word_file.names else b""
        except BadZipFile:
            return b""

    def place_whole_file(self, node):
        """A w:altChunk: a file that Word shows as part of the text."""
        key = node.get(RELATIONSHIP + "id")
        name = posixpath.basename(self._target(key)[0])
        if not name:
            self.objects.warn(NOT_CONVERTED_WARNING)
            return
        token = self.objects.chunk(self._read(key), name)
        if token:
            node.addnext(build_paragraph(build_run(token)))

    def place_object(self, node):
        """An OLE object: a file with a preview picture or an icon."""
        shape = find_ancestor(node, "object", "pict")
        run = None if shape is None else find_ancestor(shape, "r")
        paragraph = None if run is None else find_ancestor(run, "p")
        if paragraph is None:
            self.objects.warn(NOT_CONVERTED_WARNING)
            return
        key, program = node.get(RELATIONSHIP + "id"), node.get("ProgID") or ""
        target, is_external = self._target(key)
        if node.get("Type") == "Link" or is_external:
            run.addnext(build_run(f" [Linked file: {linked_file_name(target)}]"))
            return
        can_hold_blocks = self.is_main_part and paragraph not in self.items and find_ancestor(paragraph, "tc") is None
        is_icon = node.get("DrawAspect") == "Icon"
        found = self.objects.add(self._read(key), program, is_icon or not can_hold_blocks)
        if found is None:
            if next(shape.iter(VML + "imagedata"), None) is None:
                run.addnext(build_run(f"[Embedded object: {program or 'unknown'}]"))
            return
        label, token, is_converted = found
        if token:
            paragraph.addnext(build_paragraph(build_run(token)))
            paragraph.addnext(build_paragraph(_build_italic_run(label)))
        else:
            run.addnext(build_run(label))
        if "Chart" in program or not (is_converted or is_icon):
            return  # the picture shows more than its numbers or its name
        for picture in shape.iter(VML + "imagedata"):
            self.objects.replace_picture(self._read(picture.get(RELATIONSHIP + "id")))
        shape.getparent().remove(shape)


def _build_italic_run(text):
    run = build_run(text)
    properties = etree.Element(word_tag("rPr"))
    etree.SubElement(properties, word_tag("i"))
    run.insert(0, properties)
    return run
