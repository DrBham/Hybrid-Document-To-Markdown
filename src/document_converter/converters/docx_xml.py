"""The XML of Word files: names of elements, reading of parts, and the small steps that the docx modules share.

docx_structure, docx_numbering and docx_fields build on it. office_charts and pptx_reader use what all Office files
have in common: the names of DrawingML and the safe reading of a part.
"""
import posixpath
import re
import zlib
from dataclasses import dataclass, field
from functools import cache
from io import BytesIO
from typing import NamedTuple
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile

from lxml import etree

WORD_NAMESPACE = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
MATH_NAMESPACE = "http://schemas.openxmlformats.org/officeDocument/2006/math"
CHART_NAMESPACE = "http://schemas.openxmlformats.org/drawingml/2006/chart"
DIAGRAM_NAMESPACE = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
DRAWING_NAMESPACE = "http://schemas.openxmlformats.org/drawingml/2006/main"
RELATIONSHIP_NAMESPACE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
RELATIONSHIPS_PART_NAMESPACE = "http://schemas.openxmlformats.org/package/2006/relationships"
# Namespaces in the form that stands before the name of an element or attribute: VML + "shape".
RELATIONSHIP = f"{{{RELATIONSHIP_NAMESPACE}}}"
COMPATIBILITY = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
WORD_DRAWING = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
PICTURE = "{http://schemas.openxmlformats.org/drawingml/2006/picture}"
VML = "{urn:schemas-microsoft-com:vml}"  # the drawings of Office 97-2003
ACTIVE_X = "{http://schemas.microsoft.com/office/2006/activeX}"
OLE_OBJECT = "{urn:schemas-microsoft-com:office:office}OLEObject"
# The kinds of charts that Office 2016 added, such as waterfall and treemap.
MODERN_CHART_TAG = "{http://schemas.microsoft.com/office/drawing/2014/chartex}chart"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# A word in the text that stands for a list label or an equation until the Markdown is finished.
TOKEN_PATTERN = re.compile(r"HDM(?:LIST|MATH)[0-9A-F]{32}")
# The names of styles for headings, titles and tables of contents.
HEADING_STYLE_NAME_PATTERN = re.compile(r"heading \d|title$|toc \d|table of figures")


@cache  # called a million times for a long document
def word_tag(name):
    return f"{{{WORD_NAMESPACE}}}{name}"


@cache
def word_path(*names):
    """The path from an element to a descendant: word_path("pPr", "pStyle") finds the style of a paragraph."""
    return "/".join(word_tag(name) for name in names)


def math_tag(name):
    return f"{{{MATH_NAMESPACE}}}{name}"


def chart_tag(name):
    return f"{{{CHART_NAMESPACE}}}{name}"


def diagram_tag(name):
    return f"{{{DIAGRAM_NAMESPACE}}}{name}"


def drawing_tag(name):
    return f"{{{DRAWING_NAMESPACE}}}{name}"


# Parts of a package -----------------------------------------------------------------------------------------

# What a damaged part of a package can raise.
DAMAGED_PART_ERRORS = (BadZipFile, zlib.error, EOFError, NotImplementedError, RuntimeError, OSError,
                       etree.XMLSyntaxError)


def parse_part(data, recover=False):
    """The root element of an XML part. With ``recover`` what is readable of a damaged one."""
    probe = data.replace(b"\x00", b"").upper()
    if b"<!DOCTYPE" in probe or b"<!ENTITY" in probe:
        raise ValueError("DTD/entity declarations are unsupported in Office XML")
    parser = etree.XMLParser(resolve_entities=False, no_network=True, remove_blank_text=False, recover=recover,
                             huge_tree=recover)
    return etree.fromstring(data, parser)


def read_part(archive, name, damaged):
    """The root element of a part. ``damaged`` gets a broken part by its name: what is left of it, or None."""
    try:
        return parse_part(archive.read(name))
    except DAMAGED_PART_ERRORS:
        readable = b""
    try:
        with archive.open(name) as stream:
            stream._expected_crc = None  # the text before the damage is still good
            while block := stream.read(1024):
                readable += block
    except DAMAGED_PART_ERRORS:
        pass
    try:
        damaged[name] = parse_part(readable, recover=True)
    except etree.XMLSyntaxError:
        damaged[name] = None
    return damaged[name]


class Relationship(NamedTuple):
    """What a part refers to: a picture, a chart, the target of a link..."""

    id: str | None
    kind: str  # the last word of its type, such as "image" or "hyperlink"
    target: str  # the name of a part, or an address outside the package
    is_internal: bool


def relationships_part(part_name):
    """The name of the part that holds the relationships of a part."""
    folder, file_name = posixpath.split(part_name)
    return posixpath.join(folder, "_rels", file_name + ".rels")


def read_relationships(archive, part_name, names, damaged):
    """A list of the relationships of a part; an empty part name stands for the package itself."""
    relationships_name = relationships_part(part_name)
    root = read_part(archive, relationships_name, damaged) if relationships_name in names else None
    if root is None:
        return []
    folder, relationships = posixpath.dirname(part_name), []
    for entry in root.iter("{*}Relationship"):
        target, is_internal = entry.get("Target") or "", entry.get("TargetMode") != "External"
        if is_internal:
            target = resolve_target(folder, target)
        kind = (entry.get("Type") or "").rpartition("/")[2]
        relationships.append(Relationship(entry.get("Id"), kind, target, is_internal))
    return relationships


def resolve_target(folder, target):
    """The name of the part that a relationship points to; without a slash in front it starts in the given folder."""
    return target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))


def external_targets(relationships):
    """{relationship id: address} of what lies outside the package."""
    return {entry.id: entry.target for entry in relationships if not entry.is_internal}


def use_standard_part_names(data):
    """The package with the part names that Word uses, which mammoth expects.

    Word on the web writes word/document2.xml, and other programs use any name.
    """
    with ZipFile(BytesIO(data)) as archive:
        names = set(archive.namelist())
        main_part = next((entry.target for entry in read_relationships(archive, "", names, {})
                          if entry.kind == "officeDocument" and entry.is_internal and entry.target in names), None)
        if main_part is None:
            return data
        new_names = _standard_part_names(main_part, read_relationships(archive, main_part, names, {}), names)
        if not new_names:
            return data
        return _rename_parts(archive, names, main_part, new_names) or data


def _standard_part_names(main_part, relationships, names):
    """{name of a part: name that Word gives it} for the parts that have another one."""
    new_names = {main_part: "word/document.xml"}
    for _, kind, target, is_internal in relationships:
        if not is_internal or target not in names or target in new_names:
            continue
        if kind in {"header", "footer"}:
            if not re.fullmatch(rf"word/{kind}\d*\.xml", target):
                new_names[target] = f"word/{kind}{1000 + len(new_names)}.xml"
        elif kind in {"footnotes", "endnotes", "comments", "styles", "numbering"}:
            new_names[target] = f"word/{kind}.xml"
    return {old: new for old, new in new_names.items() if old != new}


def _rename_parts(archive, names, main_part, new_names):
    """The bytes of a copy with other part names, or None when a part cannot be read."""
    output = BytesIO()
    # The relationships that may point to a renamed part, or stand beside one.
    owner_by_relationships = {relationships_part(part): part for part in ("", main_part, *new_names)}
    with ZipFile(output, "w", ZIP_DEFLATED) as package:
        for name in dict.fromkeys(archive.namelist()):
            owner = owner_by_relationships.get(name)
            if owner is not None:
                relationships = read_relationships(archive, owner, names, {})
                new_name = relationships_part(new_names.get(owner, owner))
                package.writestr(new_name, _write_relationships(relationships, new_names))
            elif name in new_names or name not in new_names.values():
                try:
                    package.writestr(new_names.get(name, name), archive.read(name))
                except DAMAGED_PART_ERRORS:
                    return None
    return output.getvalue()


def _write_relationships(relationships, new_names):
    """The XML of a relationships part with the new names of the parts."""
    root = etree.Element(f"{{{RELATIONSHIPS_PART_NAMESPACE}}}Relationships", nsmap={None: RELATIONSHIPS_PART_NAMESPACE})
    for key, kind, target, is_internal in relationships:
        attributes = {"Id": key or "", "Type": f"{RELATIONSHIP_NAMESPACE}/{kind}",
                      "Target": "/" + new_names.get(target, target) if is_internal else target}
        if not is_internal:
            attributes["TargetMode"] = "External"
        etree.SubElement(root, f"{{{RELATIONSHIPS_PART_NAMESPACE}}}Relationship", attributes)
    return etree.tostring(root)


# Values -----------------------------------------------------------------------------------------------------

def get_value(node, default=None):
    """The w:val attribute of an element, or the default when the element or the attribute is missing."""
    return default if node is None else node.get(word_tag("val"), default)


def is_on(node):
    """Whether an element such as w:b switches its property on; without a value it does."""
    return get_value(node, "1") not in {"0", "false", "off"}


def to_integer(value, default=0):
    """A number from the file, or the default for anything else."""
    return int(value) if re.fullmatch(r"[+-]?[0-9]{1,9}", value or "") else default


def paragraph_style_id(properties):
    """The id of the style that the properties of a paragraph (w:pPr or None) name, or None."""
    return None if properties is None else get_value(properties.find(word_tag("pStyle")))


def run_style_id(properties):
    """The id of the character style that the properties of a run (w:rPr or None) name, or None."""
    return None if properties is None else get_value(properties.find(word_tag("rStyle")))


def is_hidden(properties):
    """Whether the properties of a run (w:rPr or None) hide its text; None when they do not say."""
    vanish = None if properties is None else properties.find(word_tag("vanish"))
    return None if vanish is None else is_on(vanish)


# Steps in the tree ------------------------------------------------------------------------------------------

def find_ancestor(node, *names):
    """The nearest Word element with one of these names that the node stands in, or None."""
    return next(node.iterancestors(*map(word_tag, names)), None)


def own_text_nodes(paragraph):
    """The texts, tabs and breaks of a paragraph without those of text boxes anchored in it."""
    return [node for node in paragraph.iter(word_tag("t"), word_tag("tab"), word_tag("br"))
            if find_ancestor(node, "p", "tabs") is paragraph]


def own_text(paragraph):
    """The text of a paragraph without the text boxes anchored in it; a tab or a break is a space."""
    return "".join((node.text or "") if node.tag == word_tag("t") else " " for node in own_text_nodes(paragraph))


def text_nodes(paragraph):
    """The texts of a paragraph without the tokens for labels and equations."""
    return [node for node in paragraph.iter(word_tag("t")) if not TOKEN_PATTERN.fullmatch(node.text or "")]


def paragraph_text(paragraph):
    return re.sub(r"\s+", " ", "".join(node.text or "" for node in text_nodes(paragraph))).strip()


def build_run(text):
    """A new w:r element with one w:t in it."""
    run = etree.Element(word_tag("r"))
    node = etree.SubElement(run, word_tag("t"))
    node.set(XML_SPACE, "preserve")
    node.text = text
    return run


def build_paragraph(*runs):
    """A new w:p element."""
    paragraph = etree.Element(word_tag("p"))
    paragraph.extend(runs)
    return paragraph


def append_table_row(table, cells):
    """Add a row to a w:tbl element; each cell is a list of runs."""
    row = etree.SubElement(table, word_tag("tr"))
    for runs in cells:
        etree.SubElement(row, word_tag("tc")).append(build_paragraph(*runs))


def replace_node(node, replacements):
    """Put other elements in the place of one."""
    parent = node.getparent()
    index = parent.index(node)
    parent.remove(node)
    parent[index:index] = replacements


# Styles -----------------------------------------------------------------------------------------------------

class Styles:
    """The styles of a Word file. A style takes what it does not set itself from the style it is based on."""

    def __init__(self, root):
        self.style_by_key = {}  # {(type, style id): element}
        self.default_paragraph_style = None
        self._toggles = {}  # the answers of toggle(), which is asked for every run
        for style in ([] if root is None else root.findall(word_tag("style"))):
            kind, style_id = style.get(word_tag("type"), "paragraph"), style.get(word_tag("styleId"))
            self.style_by_key[kind, style_id] = style
            if kind == "paragraph" and style.get(word_tag("default")) in {"1", "true", "on"}:
                self.default_paragraph_style = style_id

    def chain(self, style_id, kind="paragraph"):
        """A style, the style it is based on, and so on."""
        style_id = style_id or (self.default_paragraph_style if kind == "paragraph" else None)
        for _ in range(20):  # in a damaged file a style can be based on itself
            style = self.style_by_key.get((kind, style_id))
            if style is None:
                return
            yield style
            style_id = get_value(style.find(word_tag("basedOn")))

    def name(self, style_id, kind="paragraph"):
        """The name of a style in lower case; the built-in styles have English names in every language of Word."""
        style = self.style_by_key.get((kind, style_id))
        return "" if style is None else (get_value(style.find(word_tag("name")), "") or "").lower()

    def is_heading(self, style_id):
        """Whether a style is for headings, titles or tables of contents, built-in or given by docx_structure."""
        return (style_id or "").startswith("HDMHeading") or bool(HEADING_STYLE_NAME_PATTERN.match(self.name(style_id)))

    def numbering(self, style_id, kind="paragraph"):
        """(list id, level) that a style sets, or (None, None)."""
        for style in self.chain(style_id, kind):
            numbering = style.find(word_path("pPr", "numPr"))
            if numbering is not None and numbering.find(word_tag("numId")) is not None:
                return get_value(numbering.find(word_tag("numId"))), get_value(numbering.find(word_tag("ilvl")))
        return None, None

    def font(self, style_id, kind="paragraph"):
        for style in self.chain(style_id, kind):
            fonts = style.find(word_path("rPr", "rFonts"))
            if fonts is not None and fonts.get(word_tag("ascii")):
                return fonts.get(word_tag("ascii")).lower()
        return None

    def outline_level(self, style_id):
        """The level in the outline of the document, 0 for the highest and 9 for body text; None when not set."""
        for style in self.chain(style_id):
            level = style.find(word_path("pPr", "outlineLvl"))
            if level is not None:
                return to_integer(get_value(level), 9)
        return None

    def is_centered(self, style_id):
        alignments = (style.find(word_path("pPr", "jc")) for style in self.chain(style_id))
        return next((get_value(alignment) == "center" for alignment in alignments if alignment is not None), False)

    def toggle(self, style_id, tag, kind="paragraph"):
        """Whether a style switches bold ("b"), hidden ("vanish")... on or off; None when it does not say."""
        key = kind, style_id, tag
        if key not in self._toggles:
            nodes = (style.find(word_path("rPr", tag)) for style in self.chain(style_id, kind))
            self._toggles[key] = next((is_on(node) for node in nodes if node is not None), None)
        return self._toggles[key]


@dataclass
class WordFile:
    """An open Word file, and what the steps of its rewriting share."""

    archive: ZipFile
    names: set  # of its parts
    include_hidden: bool
    structure: object  # the DocxStructure that gets the results
    damaged: dict = field(default_factory=dict)  # {name of a broken part: what is left of it, or None}
    styles: Styles | None = None
    numbering_root: object = None
    has_hidden_text: bool = False
    has_plain_equations: bool = False  # LaTeX was not possible for one of them

    def read(self, name):
        """The root element of a part, or None when it is missing or nothing of it can be read."""
        return read_part(self.archive, name, self.damaged) if name in self.names else None

    def relationships(self, part_name):
        return read_relationships(self.archive, part_name, self.names, self.damaged)
