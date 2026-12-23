"""Expose Word structure that Mammoth drops: OMML equations and list labels.

The source package is rewritten in memory only. Each equation and numbered
paragraph receives an opaque token; the Markdown pass replaces the tokens after
HTML-to-Markdown conversion so LaTeX and labels are never escaped.
"""
import posixpath
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from io import BytesIO
from itertools import islice
from uuid import uuid4
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile

from lxml import etree

from ..core.serialization import escape_inline, escape_text, put_back, without_path
from .local_html_converter import REMOTE_PICTURE, url_scheme

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart"
DIAGRAM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
RELATION = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V = "{urn:schemas-microsoft-com:vml}"
LINK_FIELD = re.compile(r"\s*HYPERLINK\b(.*)", re.I | re.S)
FIELD_ARGUMENT = re.compile(r'"([^"]*)"|([^\s"]+)')
PAGE_NUMBER = re.compile(r"\d+|[ivxlc]+", re.I)
CODE_FONTS = {"consolas", "courier", "courier new", "lucida console", "menlo", "monaco", "cascadia code",
              "cascadia mono", "source code pro", "fira code", "dejavu sans mono", "liberation mono", "jetbrains mono"}
COURIER = {"courier", "courier new"}
CODE_LINE = re.compile(r"^( {2,}|\t)\S|[;{}]\s*$|\(\)|[=!<>+-]=|[=-]>| = |^\s*(#|//|\$ |>>> |</?\w)")
CODE_STYLE = re.compile(r"(source ?|inline ?|html ?|program ?)?(code|listing)( ?(block|snippet|text|listing|example|char))?"
                        r"|(html )?preformatted( text)?( char)?|macro text|verbatim( char)?")
TOKEN = re.compile(r"HDM(?:LIST|MATH)[0-9A-F]{32}")
NATIVE_ORDERED = re.compile(r"\d{1,9}[.)]")


def w(tag):
    return f"{{{W}}}{tag}"


def m(tag):
    return f"{{{M}}}{tag}"


def c(tag):
    return f"{{{CHART}}}{tag}"


def dgm(tag):
    return f"{{{DIAGRAM}}}{tag}"


def a(tag):
    return f"{{http://schemas.openxmlformats.org/drawingml/2006/main}}{tag}"


def _parse(data):
    probe = data.replace(b"\x00", b"").upper()
    if b"<!DOCTYPE" in probe or b"<!ENTITY" in probe:
        raise ValueError("DTD/entity declarations are unsupported in Office XML")
    parser = etree.XMLParser(resolve_entities=False, no_network=True, remove_blank_text=False)
    return etree.fromstring(data, parser)


def _val(node, default=None):
    return default if node is None else node.get(w("val"), default)


@dataclass(frozen=True)
class _Level:
    start: int
    fmt: str
    text: str
    restart: int | None
    legal: bool


def _level(node):
    restart = node.find(w("lvlRestart"))
    return _Level(
        start=int(_val(node.find(w("start")), "0")),
        fmt=_val(node.find(w("numFmt")), "decimal"),
        text=_val(node.find(w("lvlText")), ""),
        restart=None if restart is None else int(_val(restart, "1")),
        legal=node.find(w("isLgl")) is not None and _val(node.find(w("isLgl")), "1") not in {"0", "false"},
    )


def _letters(value):
    if value < 1:
        return str(value)
    # Word repeats the letter after z: a..z, aa..zz, aaa.. up to 780, its last number in letters.
    return chr(ord("a") + (value - 1) % 26) * ((value - 1) // 26 + 1) if value <= 780 else str(value)


def _roman(value):
    if not 0 < value < 4000:
        return str(value)
    result = ""
    for number, numeral in ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"),
                            (50, "l"), (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
        count, value = divmod(value, number)
        result += numeral * count
    return result


def _format(value, fmt):
    if fmt == "lowerLetter":
        return _letters(value)
    if fmt == "upperLetter":
        return _letters(value).upper()
    if fmt == "lowerRoman":
        return _roman(value)
    if fmt == "upperRoman":
        return _roman(value).upper()
    if fmt == "decimalZero":
        return f"{value:02d}"
    if fmt == "ordinal":
        suffix = "th" if 10 <= value % 100 <= 20 else {1: "st", 2: "nd", 3: "rd"}.get(value % 10, "th")
        return f"{value}{suffix}"
    return str(value)


class _Numbering:
    """Simulate Word list counters in document order."""

    def __init__(self, root):
        abstract = {}
        if root is not None:
            for node in root.findall(w("abstractNum")):
                abstract[node.get(w("abstractNumId"))] = {int(level.get(w("ilvl"), "0")): _level(level)
                                                          for level in node.findall(w("lvl"))}
        self.nums = {}
        if root is not None:
            for node in root.findall(w("num")):
                abstract_id = _val(node.find(w("abstractNumId")))
                levels = dict(abstract.get(abstract_id, {}))
                starts = {}
                for override in node.findall(w("lvlOverride")):
                    index = int(override.get(w("ilvl"), "0"))
                    if override.find(w("lvl")) is not None:
                        levels[index] = _level(override.find(w("lvl")))
                    if override.find(w("startOverride")) is not None:
                        starts[index] = int(_val(override.find(w("startOverride")), "0"))
                self.nums[node.get(w("numId"))] = (abstract_id, levels, starts)
        self.counters = {}
        self.pending = {}
        self.seen = set()

    def next(self, num_id, ilvl):
        entry = self.nums.get(num_id)
        if entry is None or ilvl not in entry[1]:
            return None
        abstract_id, levels, starts = entry
        counters = self.counters.setdefault(abstract_id, {})
        pending = self.pending.setdefault(abstract_id, {})
        if num_id not in self.seen:
            # A new list instance with startOverride restarts the shared abstract list.
            self.seen.add(num_id)
            for index, start in starts.items():
                for level in [key for key in counters if key >= index]:
                    del counters[level]
                pending[index] = start
        level = levels[ilvl]
        if ilvl in counters:
            counters[ilvl] += 1
        else:
            counters[ilvl] = pending.pop(ilvl, level.start)
        for deeper in [key for key in counters if key > ilvl]:
            restart = levels[deeper].restart if deeper in levels else None
            if restart is None or (restart != 0 and ilvl < restart):
                del counters[deeper]
        if level.fmt == "bullet":
            return "bullet", ""
        if level.fmt == "none" or not level.text:
            return "none", ""

        def substitute(match):
            index = int(match.group(1)) - 1
            source = levels.get(index)
            value = counters.get(index, source.start if source else 1)
            return str(value) if level.legal or source is None else _format(value, source.fmt)

        return "ordered", re.sub(r"%([1-9])", substitute, level.text).strip()


@dataclass
class DocxStructure:
    """Rewritten package plus the token values to restore after Markdown conversion."""

    package: bytes | None = None
    lists: dict = field(default_factory=dict)
    math: dict = field(default_factory=dict)
    warnings: tuple = ()
    appendix: str = ""

    def label(self, token):
        """The visible text a token stands for."""
        return self.lists[token][1] + " " if token in self.lists else self.math.get(token, "")


class _Styles:
    """Style lookups that follow basedOn chains."""

    def __init__(self, root):
        self.nodes = {}
        for style in ([] if root is None else root.findall(w("style"))):
            self.nodes[(style.get(w("type"), "paragraph"), style.get(w("styleId")))] = style

    def chain(self, kind, style_id):
        for _ in range(20):
            style = self.nodes.get((kind, style_id))
            if style is None:
                return
            yield style
            style_id = _val(style.find(w("basedOn")))

    def name(self, style_id, kind="paragraph"):
        style = self.nodes.get((kind, style_id))
        return "" if style is None else (_val(style.find(w("name")), "") or "").lower()

    def numbering(self, style_id):
        for style in self.chain("paragraph", style_id):
            num = style.find(f"{w('pPr')}/{w('numPr')}")
            if num is not None and num.find(w("numId")) is not None:
                return _val(num.find(w("numId"))), _val(num.find(w("ilvl")))
        return None, None

    def font(self, kind, style_id):
        for style in self.chain(kind, style_id):
            node = style.find(f"{w('rPr')}/{w('rFonts')}")
            if node is not None and node.get(w("ascii")):
                return node.get(w("ascii")).lower()
        return None

    def outline(self, style_id):
        for style in self.chain("paragraph", style_id):
            node = style.find(f"{w('pPr')}/{w('outlineLvl')}")
            if node is not None:
                return int(_val(node, "9"))
        return None

    def bold(self, kind, style_id):
        for style in self.chain(kind, style_id):
            node = style.find(f"{w('rPr')}/{w('b')}")
            if node is not None:
                return _on(node)
        return None


def _on(node):
    return _val(node, "1") not in {"0", "false", "off"}


WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
CAPTION = re.compile(r"^\s*[^\W\d_]{2,20}\.?\s+(?:\d+|[IVXLC]+)(?:[.\-–]\d+)*\s*[.:\-–]", re.I)
NUMERIC_LABEL = re.compile(r"\d+(?:\.\d+)*\.?")


def _texts(paragraph):
    return [node for node in paragraph.iter(w("t")) if not TOKEN.fullmatch(node.text or "")]


def _paragraph_text(paragraph):
    return re.sub(r"\s+", " ", "".join(node.text or "" for node in _texts(paragraph))).strip()


def _run_bold(run, paragraph_style, styles):
    properties = run.find(w("rPr"))
    if properties is not None:
        if properties.find(w("b")) is not None:
            return _on(properties.find(w("b")))
        character = _val(properties.find(w("rStyle")))
        if character and styles.bold("character", character) is not None:
            return styles.bold("character", character)
    return bool(styles.bold("paragraph", paragraph_style))


def _fully_bold(paragraph, paragraph_style, styles):
    runs = [node.getparent() for node in _texts(paragraph) if (node.text or "").strip()]
    return bool(runs) and all(run.tag == w("r") and _run_bold(run, paragraph_style, styles) for run in runs)


def _meaningful_alt(text):
    """Reject empty alt text and short mixed-script noise from broken encoders."""
    counts = {}
    for character in (text or "").strip():
        if unicodedata.category(character) in {"Cn", "Co", "Cs"}:
            return False
        if character.isalnum():
            try:
                script = unicodedata.name(character).split()[0]
            except ValueError:
                return False
            counts[script] = counts.get(script, 0) + 1
    return max(counts.values(), default=0) >= 2


def _is_caption(paragraph, styles):
    properties = paragraph.find(w("pPr"))
    style = None if properties is None else _val(properties.find(w("pStyle")))
    if "caption" in styles.name(style) or "caption" in (style or "").lower():
        return True
    fields = [node.text or "" for node in paragraph.iter(w("instrText"))] + \
             [node.get(w("instr"), "") for node in paragraph.iter(w("fldSimple"))]
    return any(re.match(r"\s*SEQ\b", field) for field in fields) or bool(CAPTION.match(_paragraph_text(paragraph)))


def _nearby_caption(paragraph, styles):
    """Nearest caption: the image paragraph, then up to two text paragraphs after, then before."""
    candidates = [paragraph]
    for preceding in (False, True):
        found = 0
        for sibling in islice(paragraph.itersiblings(preceding=preceding), 20):
            if sibling.tag != w("p"):
                break
            if _paragraph_text(sibling):
                candidates.append(sibling)
                found += 1
                if found == 2:
                    break
    for candidate in candidates:
        text = _paragraph_text(candidate)
        if text and _is_caption(candidate, styles):
            return text[:250]
    return None


def _heading_level(paragraph, label, styles):
    """Infer Markdown heading levels for Word documents without heading styles."""
    properties = paragraph.find(w("pPr"))
    style = None if properties is None else _val(properties.find(w("pStyle")))
    name = styles.name(style)
    if re.fullmatch(r"heading [1-6]", name):
        return None  # Mammoth already maps built-in headings.
    text = _paragraph_text(paragraph)
    if not text:
        return None
    outline = None if properties is None else properties.find(w("outlineLvl"))
    outline = int(_val(outline, "9")) if outline is not None else styles.outline(style)
    if outline is not None and 0 <= outline <= 8:
        return min(outline + 1, 6)
    if len(text) > 120 or len(text.split()) > 12 or text.endswith((".", ":", ";", ",")):
        return None
    title = name == "title"
    emphasized = title or _fully_bold(paragraph, style, styles)
    if label and NUMERIC_LABEL.fullmatch(label) and emphasized:
        depth = len(label.rstrip(".").split("."))
        if depth > 1 or text.isupper() or title:
            return min(depth + 1, 6)
        return None
    if label:
        return None
    if title:
        return 1
    if emphasized and text.isupper() and len(text.split()) <= 8:
        return 2
    return None


def _strip_bold(paragraph, styles):
    for run in paragraph.iter(w("r")):
        properties = run.find(w("rPr"))
        if properties is None:
            continue
        for node in properties.findall(w("b")) + properties.findall(w("bCs")):
            properties.remove(node)
        character = properties.find(w("rStyle"))
        if character is not None and styles.bold("character", _val(character)):
            properties.remove(character)


def _in(node, tags):
    return any(parent.tag in tags for parent in node.iterancestors())


STYLE_MAP = "\n".join([f"p.HDMHeading{level} => h{level}:fresh" for level in range(1, 7)] + [
    "p.HDMCode => pre:separator('\\n')",
    "r.HDMCodeRun => code",
    "p[style-name='Quote'] => blockquote > p:fresh",
    "p[style-name='Intense Quote'] => blockquote > p:fresh",
])


def _equation_text(node):
    return "".join(node.itertext()).strip()


def _latex(node):
    from .omml import oMath2Latex
    # The bundled converter expects stdlib ElementTree nodes.
    element = ET.fromstring(etree.tostring(node))
    # OMML may omit property elements that carry only defaults; the converter
    # requires them to exist.
    for name in ("f", "d", "nary", "acc", "bar", "groupChr", "rad", "limLow", "limUpp", "m", "eqArr", "func", "box", "borderBox"):
        for owner in element.iter(m(name)):
            if owner.find(m(name + "Pr")) is None:
                owner.insert(0, ET.Element(m(name + "Pr")))
    for properties in element.iter(m("naryPr")):
        # The default n-ary operator is an integral (ECMA-376 22.1.2.20).
        if properties.find(m("chr")) is None:
            ET.SubElement(properties, m("chr"), {m("val"): "∫"})
    return oMath2Latex(element).latex.strip()


def equation_markdown(node):
    """(Markdown, True) for an equation, or (its plain text, False) when LaTeX is not possible."""
    display = node.tag == m("oMathPara")
    parts = node.findall(m("oMath")) if display else [node]
    try:
        latex = " \\\\ ".join(filter(None, (_latex(part) for part in parts)))
    except Exception:
        latex = ""
    if latex:
        latex = latex.replace("<", "\\lt ").replace("](", "]{}(")  # "a<b" could open an HTML tag, "[a](b)" be a link
        return ("$$" + latex + "$$") if display else ("$" + latex + "$"), True
    fallback = " ".join(_equation_text(node).replace("`", "'").split())
    return f"`{fallback}`" if fallback else "[Equation unavailable]", False


def _replace_with_token(node, token):
    parent = node.getparent()
    replacement = _run(token)
    # Math nested directly in a run only needs the text node.
    replacement = replacement[0] if parent.tag == w("r") else replacement
    replacement.tail = node.tail
    parent.replace(node, replacement)


def _replace_equations(root, result):
    """Swap OMML for tokens; return True when some equation fell back to text."""
    fell_back = False
    for node in list(root.iter(m("oMathPara"), m("oMath"))):
        if node.getparent() is None:
            continue
        if node.tag == m("oMath") and any(parent.tag == m("oMathPara") for parent in node.iterancestors()):
            continue
        token = "HDMMATH" + uuid4().hex.upper()
        result.math[token], converted = equation_markdown(node)
        fell_back = fell_back or not converted
        _replace_with_token(node, token)
    return fell_back


def _label_lists(root, numbering, styles, result):
    """Replace Word numbering with literal label tokens; return ordered labels per paragraph."""
    labels, joined = {}, None
    for paragraph in root.iter(w("p")):
        properties = paragraph.find(w("pPr"))
        if properties is not None and properties.find(f"{w('rPr')}/{w('del')}") is not None:
            # Its paragraph mark was deleted, so mammoth joins it to the next paragraph.
            joined = paragraph if joined is None else joined
            continue
        first, joined = (paragraph if joined is None else joined), None
        num = None if properties is None else properties.find(w("numPr"))
        if num is not None and num.find(w("numId")) is not None:
            num_id, ilvl = _val(num.find(w("numId"))), _val(num.find(w("ilvl")))
        else:
            style = None if properties is None else _val(properties.find(w("pStyle")))
            num_id, ilvl = styles.numbering(style)
            if num is not None and num.find(w("ilvl")) is not None:
                ilvl = _val(num.find(w("ilvl")))
        if not num_id or num_id == "0":
            continue
        level = int(ilvl or "0")
        label = numbering.next(num_id, level)
        if label is None:
            continue
        # "List Bullet 2" is its own one-level list; the depth is in the style name.
        depth = re.fullmatch(r"list (?:bullet|number) ([2-5])", styles.name(
            None if properties is None else _val(properties.find(w("pStyle")))))
        if depth and level == 0:
            level = int(depth.group(1)) - 1
        if properties is None:
            properties = etree.Element(w("pPr"))
            paragraph.insert(0, properties)
        if num is not None:
            properties.remove(num)
        # numId 0 explicitly disables both direct and style-linked numbering.
        disabled = etree.Element(w("numPr"))
        etree.SubElement(disabled, w("ilvl")).set(w("val"), "0")
        etree.SubElement(disabled, w("numId")).set(w("val"), "0")
        style_node = properties.find(w("pStyle"))
        properties.insert(0 if style_node is None else properties.index(style_node) + 1, disabled)
        token = "HDMLIST" + uuid4().hex.upper()
        result.lists[token] = (label[0], label[1], level, num_id)
        labels[paragraph] = label[1] if label[0] == "ordered" else ""
        (properties if first is paragraph else first.find(w("pPr"))).addnext(_run(token))
    return labels


def _apply_bold_overrides(root):
    """Direct w:b="0" overrides a bold character style such as Strong."""
    for run in root.iter(w("r")):
        properties = run.find(w("rPr"))
        bold = None if properties is None else properties.find(w("b"))
        character = None if properties is None else properties.find(w("rStyle"))
        if bold is not None and character is not None and not _on(bold):
            properties.remove(character)


def _mark_headings(root, labels, styles):
    for paragraph in root.iter(w("p")):
        if _in(paragraph, {w("tbl"), w("txbxContent"), w("footnote"), w("endnote")}):
            continue
        level = _heading_level(paragraph, labels.get(paragraph, ""), styles)
        if level is None:
            continue
        _set_style(paragraph, "pPr", "pStyle", f"HDMHeading{level}")
        _strip_bold(paragraph, styles)


def _fill_alt_text(root, styles):
    for description in root.iter(f"{{{WP}}}docPr"):
        if _meaningful_alt(description.get("descr")):
            continue
        paragraph = next((parent for parent in description.iterancestors() if parent.tag == w("p")), None)
        caption = None if paragraph is None else _nearby_caption(paragraph, styles)
        if caption:
            description.set("descr", caption)
        elif "descr" in description.attrib:
            del description.attrib["descr"]


def _remove_hidden_runs(root):
    """Drop w:vanish runs, which Word never shows or prints."""
    removed = False
    for run in list(root.iter(w("r"))):
        properties = run.find(w("rPr"))
        vanish = None if properties is None else properties.find(w("vanish"))
        if vanish is not None and _on(vanish):
            run.getparent().remove(run)
            removed = True
    return removed


def _splice(node, replacements):
    """Put replacements where node was."""
    parent = node.getparent()
    index = parent.index(node)
    parent.remove(node)
    parent[index:index] = replacements


def _run(text):
    run = etree.Element(w("r"))
    node = etree.SubElement(run, w("t"))
    node.set(XML_SPACE, "preserve")
    node.text = text
    return run


def _resolve_alternates(root):
    """Keep one copy of each drawing and expose text boxes that mammoth would not read."""
    for node in list(root.iter(f"{{{MC}}}AlternateContent")):
        # Mammoth reads the legacy fallback; without one the modern copy is all there is.
        kept = next((part for part in (node.find(f"{{{MC}}}Fallback"), node.find(f"{{{MC}}}Choice"))
                     if part is not None and len(part)), None)
        if node.getparent() is not None:
            _splice(node, [] if kept is None else list(kept))
    for box in list(root.iter(w("txbxContent"))):
        drawing = next((parent for parent in box.iterancestors() if parent.tag == w("drawing")), None)
        if drawing is not None:
            picture = etree.Element(w("pict"))
            picture.append(box)
            drawing.addprevious(picture)
        for parent in box.iterancestors():  # v:oval, v:line... are unknown to mammoth
            if parent.tag in {w("pict"), w("p")}:
                break
            if parent.tag.startswith(V) and parent.tag[len(V):] not in {"shape", "rect", "roundrect", "group", "textbox"}:
                parent.tag = V + "shape"


def _simplify_link_fields(root):
    """Reduce HYPERLINK fields to the target; mammoth copies switches such as \\o or \\t into it."""
    stack = []
    for node in root.iter(w("fldChar"), w("instrText")):
        if node.tag == w("instrText"):
            if stack:
                stack[-1].append(node)
            continue
        kind = node.get(w("fldCharType"))
        if kind == "begin":
            stack.append([])
        elif stack and kind in {"separate", "end"}:
            codes = stack.pop() if kind == "end" else stack[-1]
            field = LINK_FIELD.match("".join(code.text or "" for code in codes))
            if field:
                url, anchor, last = "", "", ""
                for quoted, word in FIELD_ARGUMENT.findall(field.group(1)):
                    if word.startswith("\\"):
                        last = word.lower()
                        continue
                    if last == "\\l":
                        anchor = quoted or word
                    elif not last or last not in {"\\o", "\\t"}:
                        url = url or quoted or word
                    last = ""
                target = f'"{url}{"#" + anchor if anchor else ""}"' if url else f'\\l "{anchor}"'
                for code in codes:
                    code.text = ""
                codes[0].text = f" HYPERLINK {target} "


def _unwrap_mammoth_gaps(root):
    """Expose text that mammoth would drop: field results, dropdown choices, ruby, bidi wrappers."""
    for node in list(root.iter(w("fldSimple"), w("bdo"), w("dir"))):
        _splice(node, [child for child in node if child.tag != w("fldData")])
    for ruby in list(root.iter(w("ruby"))):
        run, base, reading = ruby.getparent(), ruby.find(w("rubyBase")), ruby.find(w("rt"))
        if run is None or run.tag != w("r") or base is None:
            continue
        text = "" if reading is None else "".join(node.text or "" for node in reading.iter(w("t")))
        _splice(run, list(base) + ([_run(f"({text})")] if text else []))
    for choice in list(root.iter(w("ddList"))):
        entries = [_val(entry, "") for entry in choice.findall(w("listEntry"))]
        selected = choice.find(w("result"))
        index = int(_val(choice.find(w("default")) if selected is None else selected, "0"))
        run = next((parent for parent in choice.iterancestors() if parent.tag == w("r")), None)
        if run is not None and index < len(entries):
            run.addprevious(_run(entries[index]))
    for tag, replacement in (("cr", "br"), ("ptab", "tab")):
        for node in root.iter(w(tag)):
            node.tag = w(replacement)
    for node in list(root.iter(w("softHyphen"))):
        node.getparent().remove(node)


def _shorten_contents(root, styles, result):
    """List a table of contents by level; its page numbers mean nothing in Markdown."""
    dropped = False
    for paragraph in root.iter(w("p")):
        properties = paragraph.find(w("pPr"))
        name = "" if properties is None else styles.name(_val(properties.find(w("pStyle"))))
        level = re.fullmatch(r"toc ([1-9])|table of figures", name)
        if not level or not _paragraph_text(paragraph):
            continue
        nodes = [node for node in paragraph.iter(w("tab"), w("t")) if node.getparent().tag == w("r")]
        tab = max((index for index, node in enumerate(nodes) if node.tag == w("tab")), default=None)
        if tab is not None and PAGE_NUMBER.fullmatch("".join(node.text or "" for node in nodes[tab + 1:]).strip()):
            for node in nodes[tab:]:
                node.getparent().remove(node)
            dropped = True
        token = "HDMLIST" + uuid4().hex.upper()
        result.lists[token] = ("bullet", "", int(level.group(1) or 1) - 1, "contents")
        properties.addnext(_run(token))
    return dropped


def _set_style(node, properties_tag, style_tag, value):
    """Give a paragraph or run a synthetic style."""
    properties = node.find(w(properties_tag))
    if properties is None:
        properties = etree.Element(w(properties_tag))
        node.insert(0, properties)
    style = properties.find(w(style_tag))
    if style is None:
        style = etree.Element(w(style_tag))
        properties.insert(0, style)
    style.set(w("val"), value)


def _mark_code(root, labels, styles):
    """Turn code styles and monospaced text into fenced or inline code."""
    def font(run, inherited):
        properties = run.find(w("rPr"))
        if properties is None:
            return inherited
        fonts, style = properties.find(w("rFonts")), _val(properties.find(w("rStyle")))
        direct = None if fonts is None else fonts.get(w("ascii"))
        return (direct or styles.font("character", style) or inherited or "").lower()

    paragraphs = []
    for paragraph in root.iter(w("p")):
        runs = [run for run in paragraph.iter(w("r")) if "".join(t.text or "" for t in run.findall(w("t"))).strip()]
        if runs:
            properties = paragraph.find(w("pPr"))
            style = None if properties is None else _val(properties.find(w("pStyle")))
            fonts = [font(run, styles.font("paragraph", style)) for run in runs]
            paragraphs.append((paragraph, styles.name(style), runs, fonts))
    mono = [all(name in CODE_FONTS for name in fonts) for *_, fonts in paragraphs]
    by_font = sum(mono) * 2 <= len(mono)  # a document typed in Courier is not all code
    blocks = []
    for (paragraph, name, runs, fonts), coded in zip(paragraphs, mono):
        if paragraph in labels or _in(paragraph, {w("tbl"), w("txbxContent")}) or name.startswith(("heading", "title", "toc")):
            continue
        preformatted = "preformatted" in name
        if CODE_STYLE.fullmatch(name) and not preformatted:
            _set_style(paragraph, "pPr", "pStyle", "HDMCode")
        elif preformatted or by_font and coded:
            # Courier and pasted web text are also used for prose.
            doubtful = preformatted or bool(COURIER.intersection(fonts))
            if blocks and paragraph.getprevious() is blocks[-1][-1][0]:
                blocks[-1].append((paragraph, doubtful))
            else:
                blocks.append([(paragraph, doubtful)])
    for block in blocks:
        lines = [_own_text(paragraph) for paragraph, _ in block]
        # Doubtful text itself has to look like code.
        if not any(doubtful for _, doubtful in block) or (
                max(map(len, lines)) <= 120 and any(map(CODE_LINE.search, lines))):
            for paragraph, _ in block:
                _set_style(paragraph, "pPr", "pStyle", "HDMCode")
    for (paragraph, _, runs, fonts), coded in zip(paragraphs, mono):
        for run, name in zip(runs, fonts):
            named = CODE_STYLE.fullmatch(styles.name(_val(run.find(f"{w('rPr')}/{w('rStyle')}")), "character"))
            if named or (by_font and not coded and name in CODE_FONTS and len(run.findtext(w("t")) or "") <= 120):
                for child in list(run.find(w("rPr"))) if run.find(w("rPr")) is not None else ():
                    child.getparent().remove(child)
                _set_style(run, "rPr", "rStyle", "HDMCodeRun")


def _own_text(paragraph):
    """Text of one paragraph without the text boxes anchored in it."""
    return "".join((node.text or "") if node.tag == w("t") else " "
                   for node in paragraph.iter(w("t"), w("tab"), w("br"))
                   if next((p for p in node.iterancestors() if p.tag in {w("p"), w("tabs")}), None) is paragraph)


def _points(node):
    """Cached values by point index; multi-level categories are joined from the outer level in."""
    if node is None:
        return {}
    levels = node.findall(f".//{c('lvl')}") or [node]
    dates = "yy" in (node.findtext(f".//{c('formatCode')}") or "").lower()
    joined = {}
    for depth, level in enumerate(levels):
        values = {int(point.get("idx")): _number(point.findtext(c("v")) or "", dates) for point in level.iter(c("pt"))}
        if not depth:
            joined = values
            continue
        group = ""  # an outer label covers the points up to the next one
        for index in sorted(joined.keys() | values.keys()):
            group = values.get(index, group)
            joined[index] = " / ".join(filter(None, (group, joined.get(index))))
    return joined


def _number(value, dates=False):
    try:
        number = float(value)
        if dates:
            return (datetime(1899, 12, 30) + timedelta(days=number)).date().isoformat()
        return format(number, ".15g") if "." in value else value  # 0.30000000000000004 -> 0.3
    except (ValueError, OverflowError):
        return value


def _title(node):
    if node is None:
        return ""
    text = "".join((entry.text or "") if entry.tag == a("t") else " " for entry in node.iter(a("t"), a("p"), a("br")))
    return " ".join((text.strip() or node.findtext(f".//{c('v')}") or "").split())


def chart_rows(root):
    """(title, table rows) from the values a chart part caches; no rows when it caches none."""
    title = _title(root.find(f"{c('chart')}/{c('title')}"))
    axes = [text for text in (_title(axis.find(c("title"))) for axis in root.iter(
        c("catAx"), c("dateAx"), c("valAx"), c("serAx"))) if text]
    title += (" " if title else "") + f"({'; '.join(axes)})" if axes else ""
    series = []
    for node in root.iter(c("ser")):
        categories = _points(next((n for n in (node.find(c("cat")), node.find(c("xVal"))) if n is not None), None))
        values = _points(next((n for n in (node.find(c("val")), node.find(c("yVal"))) if n is not None), None))
        name = node.find(c("tx"))
        name = "" if name is None else " ".join(_points(name).values()) or name.findtext(c("v")) or ""
        if values or categories:
            series.append((name or f"Series {len(series) + 1}", categories, values, _points(node.find(c("bubbleSize")))))
    if not series:
        return title, []
    if root.find(f".//{c('xVal')}") is not None:  # scatter and bubble series each have their own x values
        sized = any(sizes for *_, sizes in series)
        return title, [["Series", "X", "Y"] + ["Size"] * sized] + [
            [name, x.get(index, ""), y.get(index, "")] + [sizes.get(index, "")] * sized
            for name, x, y, sizes in series for index in sorted(x.keys() | y.keys())]
    categories = max((entry[1] for entry in series), key=len)
    indexes = sorted(set(categories).union(*(values for _, _, values, _ in series)))
    return title, [["Category"] + [name for name, *_ in series]] + [
        [categories.get(index, str(index + 1))] + [values.get(index, "") for _, _, values, _ in series] for index in indexes]


def diagram_items(root):
    """(level, text) for each SmartArt node, in the order its outline shows them."""
    texts, order = {}, []
    for point in root.iter(dgm("pt")):
        if point.get("type", "node") in {"node", "asst"}:
            text = " ".join("".join((t.text or "") if t.tag == a("t") else " " for t in paragraph.iter(a("t"), a("br")))
                            for paragraph in point.iter(a("p")))
            texts[point.get("modelId")] = " ".join(text.split())
            order.append(point.get("modelId"))
    children = {}
    for link in root.iter(dgm("cxn")):
        if link.get("type", "parOf") == "parOf":
            children.setdefault(link.get("srcId"), []).append((int(link.get("srcOrd") or 0), link.get("destId")))
    items, seen = [], set()

    def visit(node, level):
        if node in seen or node not in texts:
            return
        seen.add(node)
        if texts[node]:
            items.append((level, texts[node]))
        for _, child in sorted(children.get(node, [])):
            visit(child, level + bool(texts[node]))

    for point in root.iter(dgm("pt")):
        if point.get("type") == "doc":
            for _, child in sorted(children.get(point.get("modelId"), [])):
                visit(child, 0)
    for node in order:
        visit(node, 0)
    return items


def _place_graphics(root, archive, names, result):
    """Write chart data and SmartArt text after the paragraph that shows them."""
    targets = {}
    if "word/_rels/document.xml.rels" in names:
        for entry in _parse(archive.read("word/_rels/document.xml.rels")):
            target = entry.get("Target") or ""
            targets[entry.get("Id")] = target.lstrip("/") if target.startswith("/") else posixpath.normpath("word/" + target)
    unread, done = False, set()
    for node in list(root.iter(c("chart"), dgm("relIds"))):
        chart = node.tag == c("chart")
        part = targets.get(node.get(f"{{{RELATION}}}" + ("id" if chart else "dm")))
        anchor = next((parent for parent in node.iterancestors() if parent.tag == w("p")), None)
        if anchor is None or part not in names:
            unread = True
            continue
        if part in done:
            continue  # shown before
        done.add(part)
        source = _parse(archive.read(part))
        blocks = []
        if chart:
            title, rows = chart_rows(source)
            blocks.append(etree.Element(w("p")))
            blocks[0].append(_run("Chart" + (": " + title if title else "")))
            if rows:
                blocks.append(etree.Element(w("tbl")))
                for row in rows:
                    line = etree.SubElement(blocks[1], w("tr"))
                    for value in row:
                        etree.SubElement(etree.SubElement(line, w("tc")), w("p")).append(_run(value))
            unread = unread or not rows
        else:
            for level, text in diagram_items(source):
                token = "HDMLIST" + uuid4().hex.upper()
                result.lists[token] = ("bullet", "", level, part)
                blocks.append(etree.Element(w("p")))
                blocks[-1].extend([_run(token), _run(text)])
        for block in reversed(blocks):
            anchor.addnext(block)
    return unread


def _name_linked_pictures(part, name, archive, names):
    """A picture that Word loads from an address or path: a link or a note, as mammoth would leave it out."""
    rels = posixpath.join(posixpath.dirname(name), "_rels", posixpath.basename(name) + ".rels")
    addresses = {entry.get("Id"): entry.get("Target") or "" for entry in _parse(archive.read(rels))
                 if entry.get("TargetMode") == "External"} if rels in names else {}
    found = ()
    for node in list(part.iter(a("blip"), V + "imagedata")) if addresses else ():
        ids = [node.get(f"{{{RELATION}}}{key}") for key in ("embed", "id", "link")]
        key = next(filter(None, ids), None)
        run = next((parent for parent in node.iterancestors() if parent.tag == w("r")), None)
        if key not in addresses or run is None or run.getparent() is None:
            continue
        drawing = next((parent for parent in node.iterancestors() if parent.tag in {w("drawing"), w("pict")}), node)
        described = next(drawing.iter(f"{{{WP}}}docPr"), None)
        alt = " ".join(without_path((node.getparent().get("alt") if described is None else described.get("descr")) or "").split())
        if url_scheme(addresses[key]) in {"http", "https"}:
            shown = etree.Element(w("hyperlink"))
            shown.set(f"{{{RELATION}}}id", key)
            shown.append(_run(f"Picture: {alt}" if alt else "Picture"))
            found = (REMOTE_PICTURE,)
        else:
            shown = _run(f"[Picture not included: {alt or 'no description'}]")
        run.addnext(shown)
        node.getparent().remove(node)
    return found


def _side_parts(archive, names, root, include_hidden):
    """Headers, footers and comments live outside document.xml; list them after the body."""
    sections, warnings = [], []
    edges = []
    for name in sorted((n for n in names if re.fullmatch(r"word/(header|footer)\d*\.xml", n)), key=lambda n: ("footer" in n, n)):
        part = _parse(archive.read(name))
        _resolve_alternates(part)
        if not include_hidden:
            _remove_hidden_runs(part)
        edges += [text for text in map(_own_text, part.iter(w("p"))) if text.strip()]
    if edges:
        sections.append("## Headers and footers\n\n" + "\n".join("- " + escape_inline(t) for t in dict.fromkeys(edges)))
        warnings.append("Word headers and footers are listed at the end.")
    if "word/comments.xml" in names:
        anchors, active = {}, set()
        for node in root.iter(w("commentRangeStart"), w("commentRangeEnd"), w("t")):
            key = node.get(w("id"))
            if node.tag == w("commentRangeStart"):
                active.add(key)
            elif node.tag == w("commentRangeEnd"):
                active.discard(key)
            else:
                for key in list(active):
                    anchors[key] = anchors.get(key, "") + (node.text or "")
                    if len(anchors[key]) > 500:  # enough to find the place; the text itself stands in the body
                        anchors[key] = anchors[key][:500] + "…"
                        active.discard(key)
        notes = []
        for comment in _parse(archive.read("word/comments.xml")).iter(w("comment")):
            text = " ".join(t for t in map(_own_text, comment.iter(w("p"))) if t.strip())
            if not text.strip():
                continue
            anchor = anchors.get(comment.get(w("id")), "").strip()
            author = comment.get(w("author"))
            notes.append((f'On "{escape_inline(anchor)}" ' if anchor else "")
                         + (f"({escape_inline(author)})" if author else "") + ": " + escape_inline(text))
        if notes:
            sections.append("## Comments\n\n" + "\n".join("- " + note.lstrip(": ") for note in notes))
            warnings.append("Word comments are listed at the end with the text they refer to.")
    if any((node.text or "").strip() for node in root.iter(w("delText"))):
        warnings.append("Tracked deletions were left out; the text is shown with all changes accepted.")
    return ("\n\n".join(sections), tuple(warnings))


def analyze_docx(data, include_hidden=False):
    """Return a rewritten DOCX package that exposes the Word structure mammoth drops."""
    with ZipFile(BytesIO(data)) as archive:
        names = set(archive.namelist())
        if "word/document.xml" not in names:
            return DocxStructure()
        parts = {name: _parse(archive.read(name)) for name in
                 ("word/document.xml", "word/footnotes.xml", "word/endnotes.xml", "word/styles.xml") if name in names}
        root, style_root = parts["word/document.xml"], parts.get("word/styles.xml")
        numbering = _Numbering(_parse(archive.read("word/numbering.xml")) if "word/numbering.xml" in names else None)
        styles = _Styles(style_root)
        for style in [] if style_root is None else list(style_root.iter(w("style"))):
            if style.get(w("type")) is None:  # optional in the standard, required by mammoth
                style.set(w("type"), "paragraph")
            if style.get(w("styleId")) is None:
                style.getparent().remove(style)  # nothing can refer to it
        appendix, warnings = _side_parts(archive, names, root, include_hidden)
        result = DocxStructure(appendix=appendix)

        hidden, fell_back, linked = False, False, ()
        for name, part in parts.items():
            if name == "word/styles.xml":
                continue
            _resolve_alternates(part)
            hidden = (not include_hidden and _remove_hidden_runs(part)) or hidden
            fell_back = _replace_equations(part, result) or fell_back
            _simplify_link_fields(part)
            linked += _name_linked_pictures(part, name, archive, names)
        labels = _label_lists(root, numbering, styles, result)
        contents = _shorten_contents(root, styles, result)
        _apply_bold_overrides(root)
        _mark_headings(root, labels, styles)
        _mark_code(root, labels, styles)
        _fill_alt_text(root, styles)
        unread = _place_graphics(root, archive, names, result)
        for name, part in parts.items():
            _unwrap_mammoth_gaps(part)  # after caption detection, which reads SEQ field instructions

        output = BytesIO()
        with ZipFile(output, "w", ZIP_DEFLATED) as target:
            for info in archive.infolist():
                part = parts.get(info.filename)
                try:
                    payload = archive.read(info.filename) if part is None else \
                        etree.tostring(part, xml_declaration=True, encoding="UTF-8", standalone=True)
                except BadZipFile:
                    continue  # a damaged part, such as a theme; mammoth fails if it needs it
                target.writestr(info, payload)
        result.package = output.getvalue()
        if fell_back:
            warnings += ("Some Word equations could not be converted to LaTeX; their plain text was kept.",)
        if contents:
            warnings += ("Page numbers in the table of contents were left out; entries link to their headings.",)
        if root.find(f".//{w('object')}") is not None:
            warnings += ("Embedded objects such as Excel sheets were not converted.",)
        if unread:
            warnings += ("Some charts or diagrams have no readable data and were left out.",)
        warnings += linked[:1]
        if hidden:
            warnings += ("Hidden Word text was skipped.",)
        result.warnings = warnings
        return result


def _marker(kind, label):
    if kind == "bullet":
        return "-"
    if kind == "ordered" and NATIVE_ORDERED.fullmatch(label):
        return label
    return "- " + label if label else "-"


def restore_structure(markdown, structure):
    """Replace list and equation tokens with Markdown that keeps the source labels."""
    def equation(match, in_table=False):
        value = structure.math.get(match.group(), match.group())
        return value.replace("|", "\\vert ") if in_table else value

    markdown = "\n".join(TOKEN.sub(lambda match: equation(match, line.startswith("|")), line)
                         for line in markdown.split("\n"))
    if not structure.lists:
        return markdown
    labels = {token: (kind, escape_text(label), *place) for token, (kind, label, *place) in structure.lists.items()}
    lines = markdown.split("\n")
    start = re.compile(r"^(HDMLIST[0-9A-F]{32})(.*)$")
    output = []
    index = 0
    while index < len(lines):
        match = start.match(lines[index])
        if not match or match.group(1) not in structure.lists:
            output.append(lines[index])
            index += 1
            continue
        # Collect consecutive numbered paragraphs, separated only by blank lines.
        group = []
        while index < len(lines):
            match = start.match(lines[index])
            if not match or match.group(1) not in structure.lists:
                break
            block = [match.group(2).lstrip()]
            index += 1
            while index < len(lines) and lines[index].strip() and not start.match(lines[index]):
                block.append(lines[index])
                index += 1
            group.append((labels[match.group(1)], block))
            lookahead = index
            while lookahead < len(lines) and not lines[lookahead].strip():
                lookahead += 1
            if lookahead < len(lines) and start.match(lines[lookahead]):
                index = lookahead
            else:
                break
        stack = []
        previous_plain = True
        top_marker = None
        rendered = []
        for (kind, label, level, num_id), block in group:
            if kind == "bullet" and not "".join(block).strip():
                continue  # an empty bullet
            native = kind == "ordered" and NATIVE_ORDERED.fullmatch(label)
            custom = kind != "bullet" and not native
            # A custom label never nests under another list's items.
            while stack and (stack[-1][0] >= level or (custom and stack[-1][2] != num_id)):
                stack.pop()
            if not stack and custom:
                # A top-level custom label (a., 2.1., [1]) reads best as a labelled paragraph.
                text = (label + " " if label else "") + block[0]
                body = [text.rstrip()] + block[1:]
                rendered.append(("\n\n" if rendered else "") + "\n".join(body))
                previous_plain = True
                continue
            indent = stack[-1][1] if stack else 0
            marker = _marker(kind, label)
            if not stack:
                # A different top-level marker type starts a separate Markdown list.
                previous_plain = previous_plain or top_marker != marker.startswith("-")
                top_marker = marker.startswith("-")
            # Nested blocks align with the list item's content column.
            width = 2 if marker.startswith("-") else len(marker) + 1
            body = [" " * indent + marker + " " + block[0]] + [" " * (indent + width) + line.lstrip() for line in block[1:]]
            rendered.append(("\n\n" if rendered and previous_plain else "\n" if rendered else "") + "\n".join(body))
            previous_plain = False
            stack.append((level, indent + width, num_id))
        output.append("".join(rendered))
    markdown = "\n".join(output)
    # Tokens inside tables or HTML blocks keep their label inline.
    return put_back(markdown, {token: "• " if kind == "bullet" else label + " " if label else ""
                               for token, (kind, label, *_) in labels.items()})
