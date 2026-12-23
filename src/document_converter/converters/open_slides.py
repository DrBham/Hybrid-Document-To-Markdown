"""Read OpenDocument presentations (.odp) into one local HTML page, written as for a .pptx file."""
from dataclasses import replace
from html import escape
import re
from types import SimpleNamespace

from ..core import progress
from .embedded import part_token
from .legacy_word import _STRONG, _NO_ALT
from .open_text import _PLAIN, MAX_DEPTH, OpenText, _Count, kind, q, words
from .pptx_source import HIDDEN_WARNING, in_reading_order

_UNITS = {"in": 914400, "cm": 360000, "mm": 36000, "pt": 12700, "pc": 152400, "px": 9525}  # EMU
_LENGTH = re.compile(r"(-?[\d.]+)(in|cm|mm|pt|pc|px)")
_MOVE = re.compile(r"translate\s*\(\s*(\S+?)[\s,]+(\S+?)\s*\)")
_FURNITURE = {"header", "footer", "date-time", "page-number"}
_FIELDS = {"presentation:header", "presentation:footer", "presentation:date-time", "text:page-number", "text:date", "text:time"}
_PLACEHOLDER = re.compile(r"(Header|Footer|Date|Slide Number) Placeholder \d+")  # PowerPoint gives them no class
_KINDS = {"Header": "header", "Footer": "footer", "Date": "date-time", "Slide Number": "page-number"}


def _length(text):
    match = _LENGTH.match(text or "")
    try:
        return float(match[1]) * _UNITS[match[2]] if match else None
    except ValueError:
        return None


def _place(node, depth=0):
    """(top, left) of a shape, of a group that of its members."""
    if kind(node) in {"draw:g", "draw:a"} and depth < MAX_DEPTH:
        places = [place for place in (_place(child, depth + 1) for child in node if kind(child).startswith("draw:")) if None not in place]
        return min((top for top, _ in places), default=None), min((left for _, left in places), default=None)
    left, top = (_length(node.get(q("svg:" + name)) or node.get(q(f"svg:{name}1"))) for name in "xy")
    move = _MOVE.search(node.get(q("draw:transform"), "")) if left is None or top is None else None
    return (_length(move[2]), _length(move[1])) if move else (top, left)


def _in_order(nodes):
    """Shapes as a reader meets them."""
    shapes = [SimpleNamespace(top=top, left=left, node=node) for node in nodes for top, left in [_place(node)]]
    return [shape.node for shape in in_reading_order(shapes)]


class OpenSlides(OpenText):
    slides = True

    def __init__(self, package, folder, options):
        super().__init__(package, folder, replace(options, spreadsheet_view="cached"))  # a slide shows results, never formulas
        self.edges, self.box = [], None

    def numbered(self, levels, level, start, state):
        """Slides count over the paragraphs of a box, whatever lists they are in; a list without a format is plain text."""
        if self.place == "cell" or level not in levels:
            return None
        sort, label = self.box.label(levels, level, start, together=True)
        return None if sort == "none" else ("bullet", label) if not re.fullmatch(r"\d+[.)]", label) else (sort, label)

    def image(self, name, props):
        return super().image(name, props).replace(_NO_ALT, f'alt="{escape(props.get("name") or "Picture")}"')

    def lines(self, node):
        """The paragraphs of a shape."""
        paragraph = self.new_paragraph("")
        self.box = _Count(0)
        self.shape(node, paragraph, _PLAIN)
        return ([paragraph] if paragraph.spans else []) + paragraph.after

    def drawn(self, node, depth=0):
        """The HTML of one shape that is not a title."""
        role = node.get(q("presentation:class"))
        if role is None and (match := _PLACEHOLDER.fullmatch(node.get(q("draw:name"), ""))):
            role = _KINDS[match[1]]
        if node.get(q("presentation:placeholder")) == "true" or role in {"page", "page-number", "handout"}:
            return ""
        if role in _FURNITURE:
            text = words(node)
            self.edges += [text] if text else []
            return ""
        if kind(node) == "draw:g" and depth < MAX_DEPTH:
            return "".join(self.drawn(child, depth + 1) for child in _in_order(node.iterchildren()) if kind(child).startswith("draw:"))
        self.place = "box"
        blocks = self.lines(node)
        self.mark_code(blocks)
        return "".join(self.write(blocks))

    def slide(self, page):
        output, notes, shapes = "", None, []
        for child in page:
            name = kind(child)
            if name == "presentation:notes":
                notes = child
            elif name.startswith(("draw:", "dr3d:")) and name != "draw:layer-set":
                shapes.append(child)
        shapes = _in_order(shapes)
        titles = [shape for shape in shapes if shape.get(q("presentation:class")) == "title" and shape.get(q("presentation:placeholder")) != "true"]
        self.place = "box"
        for shape in titles:
            lines = [_STRONG.sub("", self.html(block)).replace("<br>", " ").strip() for block in self.lines(shape) if not isinstance(block, str)]
            heading = " ".join(filter(None, lines))
            output += f"<h1>{heading}</h1>" if heading else ""
        output += "".join(self.drawn(shape) for shape in shapes if shape not in titles)
        if notes is not None:
            said = "".join(self.drawn(shape) for shape in notes if kind(shape).startswith("draw:"))
            output += "<h3>Notes:</h3>" + said if said else ""
        return output

    def furniture(self, page, declared, masters):
        """Header, footer, fixed date and the text of the master page."""
        style = page.get(q("draw:style-name"))
        shown = [name for name in ("header", "footer", "date-time")
                 if self.styles.value("drawing-page", style, "presentation:display-" + name) != "false"]
        self.edges += filter(None, (declared.get((name, page.get(q(f"presentation:use-{name}-name")))) for name in shown))
        master = masters.pop(page.get(q("draw:master-page-name")), None)
        for shape in () if master is None else master:
            if kind(shape).startswith("draw:") and shape.get(q("presentation:class")) in {None, *shown} \
                    and "Placeholder" not in shape.get(q("draw:name"), ""):
                self.edges += filter(None, (words(part) for part in shape.iter(q("text:p"))
                                            if not any(kind(field) in _FIELDS for field in part.iter())))

    def convert(self):
        body = next(child for child in self.body if kind(child) in {"office:presentation", "office:drawing"})
        declared = {(name, node.get(q("presentation:name"))): words(node) for name in ("header", "footer", "date-time")
                    for node in body.iterchildren(q(f"presentation:{name}-decl")) if node.get(q("presentation:source")) != "current-date"}
        masters = {} if self.pages is None else {page.get(q("style:name")): page for page in self.pages.iter(q("style:master-page"))}
        pages, output, hidden, comments = list(body.iterchildren(q("draw:page"))), [], [], []
        for number, page in enumerate(pages, 1):
            token = part_token()
            self.parts[token] = f"<!-- Slide number: {number} -->"
            output.append(f"<div>{token}</div>")
            if self.styles.value("drawing-page", page.get(q("draw:style-name")), "presentation:visibility") == "hidden" \
                    and not self.options.include_hidden:
                hidden.append(number)
                continue
            for remark in [child for child in page if kind(child).endswith(":annotation")]:
                self.remark(remark)
            output.append(self.slide(page))
            comments += [f"Slide {number}" + (f" ({author})" if author else "") + f": {text}" for _, author, text in self.remarks]
            self.remarks = []
            self.furniture(page, declared, masters)
            progress.report(number, len(pages))
        if hidden:
            self.warnings.insert(0, HIDDEN_WARNING.format(", ".join(map(str, hidden))))
        extras = ""
        for title, items, notice in (
            ("Headers and footers", self.edges, "Slide headers, footers and dates are listed at the end."),
            ("Comments", comments, "Slide comments are listed at the end."),
        ):
            if items:
                extras += f"<h2>{title}</h2><ul>" + "".join(f"<li>{escape(item, quote=False)}</li>" for item in dict.fromkeys(items)) + "</ul>"
                self.warn(notice)
        extras += "<h2>Embedded files</h2>" + "".join(self.files) if self.files else ""
        return output + (["<hr>", extras] if extras else [])
