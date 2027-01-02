"""Expose Word structure that Mammoth drops: OMML equations and list labels.

The source package is rewritten in memory only. Each equation and numbered
paragraph receives an opaque token; the Markdown pass replaces the tokens after
HTML-to-Markdown conversion so LaTeX and labels are never escaped.
"""
import posixpath
import re
import unicodedata
import zlib
from collections import Counter
from copy import deepcopy
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from functools import cache
from io import BytesIO
from itertools import islice
from urllib.parse import quote
from uuid import uuid4
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile

from lxml import etree
from mammoth.docx.dingbats import dingbats

from ..core.models import UnsupportedSource
from ..core.markdown_escaping import escape_inline_text, escape_text, description_without_path
from ..embedded_media.converter import MIME_TYPES
from .embedded_files import NOT_CONVERTED_WARNING, linked_file_name
from .html_converter import REMOTE_PICTURE_WARNING, url_scheme
from .office_package import DAMAGED_MESSAGE

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart"
CHART_EX = "{http://schemas.microsoft.com/office/drawing/2014/chartex}chart"  # the kinds that Office 2016 added
DIAGRAM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
RELATION = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
VML = "{urn:schemas-microsoft-com:vml}"
PIC = "{http://schemas.openxmlformats.org/drawingml/2006/picture}"
ACTIVE_X = "{http://schemas.microsoft.com/office/2006/activeX}"
OLE_OBJECT = "{urn:schemas-microsoft-com:office:office}OLEObject"
LINK_FIELD_PATTERN = re.compile(r"\s*HYPERLINK\b(.*)", re.I | re.S)
FIELD_ARGUMENT_PATTERN = re.compile(r'"([^"]*)"|([^\s"]+)')
PAGE_NUMBER_PATTERN = re.compile(r"\d+|[ivxlc]+", re.I)
CODE_FONTS = {"consolas", "courier", "courier new", "lucida console", "menlo", "monaco", "cascadia code",
              "cascadia mono", "sf mono", "roboto mono", "ubuntu mono", "andale mono", "inconsolata", "source code pro", "fira code", "dejavu sans mono", "liberation mono", "jetbrains mono"}
COURIER_FONTS = {"courier", "courier new"}
CODE_LINE_PATTERN = re.compile(r"^( {2,}|\t)\S|[;{}]\s*$|\(\)|^\s*[\w.]+\(.*\):?\s*$|[=!<>+-]=|[=-]>| = |^\s*(#|//|\$ |>>> |</?\w)")
CODE_STYLE_PATTERN = re.compile(r"(source ?|inline ?|html ?|program ?)?(code|listing)( ?(block|snippet|text|listing|example|char))?"
                        r"|(html )?preformatted( text)?( char)?|macro text|verbatim( char)?")
TOKEN_PATTERN = re.compile(r"HDM(?:LIST|MATH)[0-9A-F]{32}")
MARKDOWN_NUMBER_PATTERN = re.compile(r"(?:0|[1-9]\d{0,8})[.)]")  # "01." would lose its zero


@cache  # called a million times for a long document
def w(tag):
    return f"{{{W}}}{tag}"


def math_tag(tag):
    return f"{{{M}}}{tag}"


def c(tag):
    return f"{{{CHART}}}{tag}"


def dgm(tag):
    return f"{{{DIAGRAM}}}{tag}"


def a(tag):
    return f"{{http://schemas.openxmlformats.org/drawingml/2006/main}}{tag}"


def parse_part(data, recover=False):
    probe = data.replace(b"\x00", b"").upper()
    if b"<!DOCTYPE" in probe or b"<!ENTITY" in probe:
        raise ValueError("DTD/entity declarations are unsupported in Office XML")
    parser = etree.XMLParser(resolve_entities=False, no_network=True, remove_blank_text=False, recover=recover, huge_tree=recover)
    return etree.fromstring(data, parser)


DAMAGED_PART_ERRORS = (BadZipFile, zlib.error, EOFError, NotImplementedError, RuntimeError, OSError, etree.XMLSyntaxError)


def _part(archive, name, damaged):
    """The root of a part; of a broken one what is still there, or None, and damaged notes it."""
    try:
        return parse_part(archive.read(name))
    except DAMAGED_PART_ERRORS:
        kept = b""
    try:
        with archive.open(name) as stream:
            stream._expected_crc = None  # the text before the damage is still good
            while block := stream.read(1024):
                kept += block
    except DAMAGED_PART_ERRORS:
        pass
    try:
        damaged[name] = parse_part(kept, recover=True)
    except etree.XMLSyntaxError:
        damaged[name] = None
    return damaged[name]


def _relations(archive, name, names, damaged):
    """[(id, kind, the part or the address outside the package, whether it is a part)] of what a part refers to."""
    folder, base = posixpath.split(name)
    rels = posixpath.join(folder, "_rels", base + ".rels")
    root, found = _part(archive, rels, damaged) if rels in names else None, []
    for entry in () if root is None else root.iter("{*}Relationship"):
        target, inside = entry.get("Target") or "", entry.get("TargetMode") != "External"
        if inside:
            target = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))
        found.append((entry.get("Id"), (entry.get("Type") or "").rpartition("/")[2], target, inside))
    return found


def _usual_names(data):
    """The package with the part names of Word; Word on the web writes word/document2.xml, and other programs what they like."""
    with ZipFile(BytesIO(data)) as archive:
        names = set(archive.namelist())
        main = next((target for _, kind, target, inside in _relations(archive, "", names, {})
                     if kind == "officeDocument" and inside and target in names), None)
        if main is None:
            return data
        relations, renamed = _relations(archive, main, names, {}), {main: "word/document.xml"}
        for _, kind, target, inside in relations:
            if inside and target in names and target not in renamed:
                if kind in {"header", "footer"} and not re.fullmatch(rf"word/{kind}\d*\.xml", target):
                    renamed[target] = f"word/{kind}{1000 + len(renamed)}.xml"
                elif kind in {"footnotes", "endnotes", "comments", "styles", "numbering"}:
                    renamed[target] = f"word/{kind}.xml"
        renamed = {old: new for old, new in renamed.items() if old != new}
        if not renamed:
            return data

        def links(part):
            space = "http://schemas.openxmlformats.org/package/2006/relationships"
            root = etree.Element(f"{{{space}}}Relationships", nsmap={None: space})
            for key, kind, target, inside in _relations(archive, part, names, {}):
                etree.SubElement(root, f"{{{space}}}Relationship", {
                    "Id": key or "", "Type": f"{RELATION}/{kind}", "Target": "/" + renamed.get(target, target) if inside else target,
                    **({} if inside else {"TargetMode": "External"})})
            return etree.tostring(root)

        def rels(part):
            return posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")

        output, moved = BytesIO(), {rels(part): part for part in ("", main, *renamed)}
        with ZipFile(output, "w", ZIP_DEFLATED) as package:
            for name in dict.fromkeys(archive.namelist()):
                part = moved.get(name)
                if part is not None:
                    package.writestr(rels(renamed.get(part, part)), links(part))
                elif name in renamed or name not in renamed.values():
                    try:
                        package.writestr(renamed.get(name, name), archive.read(name))
                    except DAMAGED_PART_ERRORS:
                        return data
        return output.getvalue()


def _val(node, default=None):
    return default if node is None else node.get(w("val"), default)


def to_integer(value, default=0):
    """A number from the file, or the default for anything else."""
    return int(value) if re.fullmatch(r"[+-]?[0-9]{1,9}", value or "") else default


UNITS = {None: 1, "pt": 20, "in": 1440, "cm": 567, "mm": 56.7, "pc": 240, "pi": 240}


def _twips(value):
    """A length in twentieths of a point, or None."""
    match = re.match(r"(-?[0-9]{1,6}(?:\.[0-9]{1,6})?)(pt|in|cm|mm|pc|pi)?", value or "")
    return None if match is None else round(float(match[1]) * UNITS[match[2]])


def _indent(properties):
    """(left indent, first line relative to it) of paragraph properties; None where not set."""
    node = None if properties is None else properties.find(w("ind"))
    if node is None:
        return None, None
    hanging = _twips(node.get(w("hanging")))
    left = _twips(node.get(w("left"), node.get(w("start"))))
    return left, _twips(node.get(w("firstLine"))) if hanging is None else -hanging


@dataclass(frozen=True)
class ListLevel:
    start: int
    fmt: str
    text: str
    restart: int | None
    legal: bool
    style: str | None = None  # the paragraph style linked to this level
    indent: tuple = (None, None)
    hidden: bool = False
    tight: bool = False  # nothing between the label and the text


def _level(node):
    restart = node.find(w("lvlRestart"))
    form = next(node.iter(w("numFmt")), None)  # a custom format stands beside a plain one for older versions
    fmt = _val(form, "decimal")
    if fmt == "custom":  # "001, 002, 003, ..."
        fmt = f"%0{min(len((form.get(w('format')) or '').split(',')[0].strip()), 9)}d"
    legal, vanish = node.find(w("isLgl")), node.find(f"{w('rPr')}/{w('vanish')}")
    return ListLevel(
        start=to_integer(_val(node.find(w("start")))),
        fmt=fmt,
        text=_val(node.find(w("lvlText")), "")[:255],
        restart=None if restart is None else to_integer(_val(restart), 1),
        legal=legal is not None and _on(legal),
        style=_val(node.find(w("pStyle"))),
        indent=_indent(node.find(w("pPr"))),
        hidden=vanish is not None and _on(vanish),
        tight=_val(node.find(w("suff"))) == "nothing",
    )


def letter_number(value):
    if value < 1:
        return str(value)
    # Word repeats the letter after z: a..z, aa..zz, aaa.. up to 780, its last number in letters.
    return chr(ord("a") + (value - 1) % 26) * ((value - 1) // 26 + 1) if value <= 780 else str(value)


def roman_number(value):
    if not 0 < value < 4000:
        return str(value)
    result = ""
    for number, numeral in ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"),
                            (50, "l"), (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
        count, value = divmod(value, number)
        result += numeral * count
    return result


# Lists that count with a row of signs and double them after the last one.
SIGNS = {
    "chicago": "*†‡§",
    "russianLower": "абвгдежзиклмнопрстуфхцчшщыэюя",
    "russianUpper": "АБВГДЕЖЗИКЛМНОПРСТУФХЦЧШЩЫЭЮЯ",
    "arabicAlpha": "أبتثجحخدذرزسشصضطظعغفقكلمنهوي",
    "arabicAbjad": "أبجدهوزحطيكلمنسعفصقرشتثخذضظغ",
    "hebrew2": "אבגדהוזחטיכלמנסעפצקרשת",
    "thaiLetters": "กขคงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภมยรลวศษสหฬอฮ",
    "ganada": "가나다라마바사아자차카타파하",
    "chosung": "ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ",
    "ideographTraditional": "甲乙丙丁戊己庚辛壬癸",
    "ideographZodiac": "子丑寅卯辰巳午未申酉戌亥",
    "aiueo": "アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン",
    "iroha": "イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセスン",
}
SIGNS.update(aiueoFullWidth=SIGNS["aiueo"], irohaFullWidth=SIGNS["iroha"])
DIGITS = {
    "decimalFullWidth": "０１２３４５６７８９", "decimalFullWidth2": "０１２３４５６７８９",
    "hindiNumbers": "०१२३४५६७८९", "thaiNumbers": "๐๑๒๓๔๕๖๗๘๙",
    "ideographDigital": "〇一二三四五六七八九", "taiwaneseDigital": "〇一二三四五六七八九", "koreanDigital": "영일이삼사오육칠팔구",
}
# Digits, then the signs for ten, hundred and thousand.
COUNTING = {
    **dict.fromkeys(("chineseCounting", "chineseCountingThousand", "taiwaneseCounting", "taiwaneseCountingThousand",
                     "japaneseCounting", "japaneseDigitalTenThousand"), "〇一二三四五六七八九十百千"),
    "chineseLegalSimplified": "零壹贰叁肆伍陆柒捌玖拾佰仟", "ideographLegalTraditional": "零壹貳參肆伍陸柒捌玖拾佰仟",
    "japaneseLegal": "〇壱弐参四五六七八九拾百千", "koreanCounting": "영일이삼사오육칠팔구십백천", "koreanLegal": "영일이삼사오육칠팔구십백천",
}
CIRCLED = {"decimalEnclosedCircle": 0x2460, "decimalEnclosedCircleChinese": 0x2460, "decimalEnclosedParen": 0x2474,
           "decimalEnclosedFullstop": 0x2488}
ONES = ("zero one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen seventeen "
        "eighteen nineteen").split()
TENS = "twenty thirty forty fifty sixty seventy eighty ninety".split()
ORDINALS = {"one": "first", "two": "second", "three": "third", "five": "fifth", "eight": "eighth", "nine": "ninth", "twelve": "twelfth"}


def _in_words(value):
    if value < 20:
        return ONES[value]
    if value < 100:
        return TENS[value // 10 - 2] + ("-" + ONES[value % 10] if value % 10 else "")
    size, name = (1000, "thousand") if value >= 1000 else (100, "hundred")
    return f"{_in_words(value // size)} {name}" + (" " + _in_words(value % size) if value % size else "")


def _counted(value, signs):
    """Chinese, Japanese and Korean numbers below ten thousand."""
    digits = [value // size % 10 for size in (1000, 100, 10, 1)]
    text = "".join((signs[digit] + (signs[12 - place] if place < 3 else "") if digit else signs[0])
                   for place, digit in enumerate(digits))
    text = re.sub(f"{signs[0]}+", signs[0], text).strip(signs[0])
    return text[1:] if 10 <= value < 20 else text


def format_list_number(value, fmt):
    if fmt in {"lowerLetter", "upperLetter"}:
        return letter_number(value) if fmt == "lowerLetter" else letter_number(value).upper()
    if fmt in {"lowerRoman", "upperRoman"}:
        return roman_number(value) if fmt == "lowerRoman" else roman_number(value).upper()
    if fmt.startswith("%0"):
        return fmt % value
    if fmt == "decimalZero":
        return f"{value:02d}"
    if fmt == "ordinal":
        suffix = "th" if 10 <= value % 100 <= 20 else {1: "st", 2: "nd", 3: "rd"}.get(value % 10, "th")
        return f"{value}{suffix}"
    if fmt in {"cardinalText", "ordinalText"} and 0 <= value < 1000000:
        words = _in_words(value)
        if fmt == "ordinalText":
            before, last = re.fullmatch(r"(.*?)(\w+)", words).groups()
            words = before + ORDINALS.get(last, last[:-1] + "ieth" if last.endswith("y") else last + "th")
        return words.capitalize()
    if fmt == "hex":
        return f"{value:X}"
    if fmt == "numberInDash":
        return f"- {value} -"
    if fmt == "none":
        return ""
    if fmt in SIGNS and 0 < value <= 780:
        signs = SIGNS[fmt]
        return signs[(value - 1) % len(signs)] * ((value - 1) // len(signs) + 1)
    if fmt == "hebrew1" and 0 < value < 400:
        tens = "" if value % 100 in {15, 16} else " יכלמנסעפצ"[value // 10 % 10].strip()
        ones = {15: "טו", 16: "טז"}.get(value % 100) or " אבגדהוזחט"[value % 10].strip()
        return " קרש"[value // 100].strip() + tens + ones
    if fmt in DIGITS:
        return "".join(DIGITS[fmt][int(digit)] for digit in str(abs(value)))
    if fmt in COUNTING and 0 < value < 10000:
        return _counted(value, COUNTING[fmt])
    if fmt in CIRCLED and 0 < value <= 20:
        return chr(CIRCLED[fmt] + value - 1)
    return str(value)


class ListNumbering:
    """Simulate Word list counters in document order."""

    def __init__(self, root, styles=None):
        abstract, instances = {}, [] if root is None else root.findall(w("num"))
        for node in [] if root is None else root.findall(w("abstractNum")):
            abstract[node.get(w("abstractNumId"))] = (
                {to_integer(level.get(w("ilvl"))): _level(level) for level in node.findall(w("lvl"))}, _val(node.find(w("numStyleLink"))))
        definitions = {node.get(w("numId")): _val(node.find(w("abstractNumId"))) for node in instances}
        self.nums = {}
        for node in instances:
            abstract_id = definitions[node.get(w("numId"))]
            levels, link = abstract.get(abstract_id, ({}, None))
            if link and not levels and styles is not None:  # the levels stand with the list style
                abstract_id = definitions.get(styles.numbering(link, "numbering")[0], abstract_id)
                levels = abstract.get(abstract_id, ({},))[0]
            levels, starts = dict(levels), {}
            for override in node.findall(w("lvlOverride")):
                index = to_integer(override.get(w("ilvl")))
                if override.find(w("lvl")) is not None:
                    levels[index] = _level(override.find(w("lvl")))
                if override.find(w("startOverride")) is not None:
                    starts[index] = to_integer(_val(override.find(w("startOverride"))))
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
            # Words in place of a bullet, such as "Note:", are text to the reader.
            words = level.text.strip() if len(re.findall(r"[^\W\d_]", level.text)) > 1 else ""
            return ("ordered", words) if words else ("bullet", "")

        def substitute(match):
            index = int(match.group(1)) - 1
            source = levels.get(index)
            value = counters.get(index, pending.get(index, source.start if source else 1))
            return str(value) if source is None or level.legal and source.fmt != "none" else format_list_number(value, source.fmt)

        label = "" if level.hidden else re.sub(r"%([1-9])", substitute, level.text).strip()
        return ("ordered", label) if label else ("none", "")


@dataclass
class DocxStructure:
    """Rewritten package plus the token values to restore after Markdown conversion."""

    package: bytes | None = None
    lists: dict = field(default_factory=dict)
    math: dict = field(default_factory=dict)
    warnings: tuple = ()
    appendix: str = ""

    def label(self, token, after=""):
        """The visible text a token stands for, with the space that parts it from the text after it."""
        if token not in self.lists:
            return self.math.get(token, "")
        kind, label, _, tight = self.lists[token]
        if kind != "ordered":
            return "• " if kind == "bullet" else ""
        # No Markdown block, link, code or HTML from a label.
        label = re.sub(r"^(?=[#>*+]|-.)", r"\\", escape_text(label, after))
        return label + ("" if not after.strip() or tight and re.match(r"[.,:;)\]\u2013\u2014\u3000-\u9fff]", after) else " ")


class _Styles:
    """Style lookups that follow basedOn chains."""

    def __init__(self, root):
        self.nodes, self.default, self.flags = {}, None, {}
        for style in ([] if root is None else root.findall(w("style"))):
            kind, key = style.get(w("type"), "paragraph"), style.get(w("styleId"))
            self.nodes[(kind, key)] = style
            if kind == "paragraph" and style.get(w("default")) in {"1", "true", "on"}:
                self.default = key

    def chain(self, kind, style_id):
        style_id = style_id or (self.default if kind == "paragraph" else None)
        for _ in range(20):
            style = self.nodes.get((kind, style_id))
            if style is None:
                return
            yield style
            style_id = _val(style.find(w("basedOn")))

    def name(self, style_id, kind="paragraph"):
        style = self.nodes.get((kind, style_id))
        return "" if style is None else (_val(style.find(w("name")), "") or "").lower()

    def numbering(self, style_id, kind="paragraph"):
        for style in self.chain(kind, style_id):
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
                return to_integer(_val(node), 9)
        return None

    def centered(self, style_id):
        nodes = (style.find(f"{w('pPr')}/{w('jc')}") for style in self.chain("paragraph", style_id))
        return next((_val(node) == "center" for node in nodes if node is not None), False)

    def flag(self, kind, style_id, tag):
        """Whether a style switches bold, hidden... on or off, or None."""
        key = kind, style_id, tag
        if key not in self.flags:
            nodes = (style.find(f"{w('rPr')}/{w(tag)}") for style in self.chain(kind, style_id))
            self.flags[key] = next((_on(node) for node in nodes if node is not None), None)
        return self.flags[key]


def _on(node):
    return _val(node, "1") not in {"0", "false", "off"}


WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
CAPTION_PATTERN = re.compile(r"^\s*[^\W\d_]{2,20}\.?\s+(?:\d+|[IVXLC]+)(?:[.\-–]\d+)*\s*[.:\-–]", re.I)
NUMERIC_LABEL_PATTERN = re.compile(r"\d+(?:\.\d+)*\.?")
SECTION_NAME_PATTERN = re.compile(r"(?:pasal|bab|bagian|lampiran|article|section|chapter|part|annex|appendix|schedule|exhibit) "
                          r"(?:\d+[a-z]?|[ivxlc]+|[a-z])\.?|paragraf \d+|"
                          r"bagian ke(?:satu|dua|tiga|empat|lima|enam|tujuh|delapan|sembilan|sepuluh|sebelas|\w+ belas)", re.I)
# "BAB I" and its title in one centred paragraph, with a line break between them.
SECTION_TITLE_PATTERN = re.compile(rf"(?=bab |bagian ke|paragraf |chapter )(?:{SECTION_NAME_PATTERN.pattern})\s+(?!ayat|huruf)\S.{{0,100}}[^.,:;]", re.I)


def _texts(paragraph):
    return [node for node in paragraph.iter(w("t")) if not TOKEN_PATTERN.fullmatch(node.text or "")]


def _paragraph_text(paragraph):
    return re.sub(r"\s+", " ", "".join(node.text or "" for node in _texts(paragraph))).strip()


def _run_bold(run, paragraph_style, styles):
    properties = run.find(w("rPr"))
    if properties is not None:
        if properties.find(w("b")) is not None:
            return _on(properties.find(w("b")))
        character = _val(properties.find(w("rStyle")))
        if character and styles.flag("character", character, "b") is not None:
            return styles.flag("character", character, "b")
    return bool(styles.flag("paragraph", paragraph_style, "b"))


def _fully_bold(paragraph, paragraph_style, styles):
    runs = [node.getparent() for node in _texts(paragraph) if (node.text or "").strip()]
    return bool(runs) and all(run.tag == w("r") and _run_bold(run, paragraph_style, styles) for run in runs)


def meaningful_alt_text(text):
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
    return any(re.match(r"\s*SEQ\b", field) for field in fields) or bool(CAPTION_PATTERN.match(_paragraph_text(paragraph)))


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
    broken = "".join(" " if node.tag == w("br") else node.text or "" for node in paragraph.iter(w("t"), w("br"))
                     if not TOKEN_PATTERN.fullmatch(node.text or ""))
    named = " ".join(f"{label} {broken}".split())
    section = SECTION_NAME_PATTERN.fullmatch(named)
    if section or SECTION_TITLE_PATTERN.fullmatch(named):  # "Pasal 1" alone on its line, typed or numbered
        align = None if properties is None else properties.find(w("jc"))
        mark = None if properties is None else properties.find(f"{w('rPr')}/{w('b')}")
        if _val(align) == "center" or styles.centered(style) and align is None or \
                section and not text and (styles.flag("paragraph", style, "b") if mark is None else _on(mark)):
            return 2
    if not text:
        return None
    outline = None if properties is None else properties.find(w("outlineLvl"))
    outline = to_integer(_val(outline), 9) if outline is not None else styles.outline(style)
    if outline is not None and 0 <= outline <= 8:
        return min(outline + 1, 6)
    if len(text) > 120 or len(text.split()) > 12 or text.endswith((".", ":", ";", ",")):
        return None
    title = name == "title"
    emphasized = title or _fully_bold(paragraph, style, styles)
    if label and NUMERIC_LABEL_PATTERN.fullmatch(label) and emphasized:
        depth = len(label.rstrip(".").split("."))
        if depth > 1 or text.isupper() or title:
            return min(depth + 1, 6)
        return None
    if emphasized and SECTION_NAME_PATTERN.fullmatch(label or text):
        return 2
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
        if character is not None and styles.flag("character", _val(character), "b"):
            properties.remove(character)


def _in(node, tags):
    return any(parent.tag in tags for parent in node.iterancestors())


MAMMOTH_STYLE_MAP = "\n".join([f"p.HDMHeading{level} => h{level}:fresh" for level in range(1, 7)] + [
    "p.HDMCode => pre:separator('\\n')",
    "r.HDMCodeRun => code",
    "p[style-name='Quote'] => blockquote > p:fresh",
    "p[style-name='Intense Quote'] => blockquote > p:fresh",
])


def _equation_text(node):
    return "".join(node.itertext()).strip()


def _latex(node):
    from .omml_to_latex import MathToLatex
    # The bundled converter expects stdlib ElementTree nodes.
    element = ET.fromstring(etree.tostring(node))
    # OMML may omit property elements that carry only defaults; the converter
    # requires them to exist.
    for name in ("f", "d", "nary", "acc", "bar", "groupChr", "rad", "limLow", "limUpp", "m", "eqArr", "func", "box", "borderBox"):
        for owner in element.iter(math_tag(name)):
            if owner.find(math_tag(name + "Pr")) is None:
                owner.insert(0, ET.Element(math_tag(name + "Pr")))
    for properties in element.iter(math_tag("naryPr")):
        # The default n-ary operator is an integral (ECMA-376 22.1.2.20).
        if properties.find(math_tag("chr")) is None:
            ET.SubElement(properties, math_tag("chr"), {math_tag("val"): "∫"})
    return MathToLatex(element).latex.strip()


_LETTER = re.compile("[A-Za-z0-9]")


def _keeps_all(latex, text):
    from .omml_to_latex import TEXT_TAG
    if Counter(_LETTER.findall(text)) - Counter(_LETTER.findall(latex)):
        return False
    return all(char in latex or char == "\u2192" or char in TEXT_TAG and TEXT_TAG[char].strip() in latex  # a limit has another arrow
               for char in set(text) if ord(char) > 127 and not char.isspace())


def equation_markdown(node):
    """(Markdown, True) for an equation, or (its plain text, False) when LaTeX is not possible."""
    display = node.tag == math_tag("oMathPara")
    node = deepcopy(node)  # with its tracked changes accepted
    etree.strip_elements(node, w("del"), w("moveFrom"), w("sdtPr"), w("rPr"), with_tail=False)
    etree.strip_tags(node, w("ins"), w("moveTo"), w("sdt"), w("sdtContent"), w("smartTag"), w("customXml"), w("hyperlink"), w("fldSimple"))
    for part in list(node.iter(w("r"), w("t"), w("sym"))):
        if part.tag == w("sym"):
            part.text = _sign(part) or ""
        part.tag = math_tag("r" if part.tag == w("r") else "t")
    parts = node.findall(math_tag("oMath")) if display else [node]
    try:
        latex = " \\\\ ".join(filter(None, (_latex(part) for part in parts)))
    except Exception:
        latex = ""
    text = _equation_text(node)
    if latex and _keeps_all(latex, text):
        latex = latex.replace("<", "\\lt ").replace("](", "]{}(")  # "a<b" could open an HTML tag, "[a](b)" be a link
        return ("$$" + latex + "$$") if display else ("$" + latex + "$"), True
    fallback = " ".join(text.replace("`", "'").split())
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
    for node in list(root.iter(math_tag("oMathPara"), math_tag("oMath"))):
        if node.getparent() is None:
            continue
        if node.tag == math_tag("oMath") and any(parent.tag == math_tag("oMathPara") for parent in node.iterancestors()):
            continue
        token = "HDMMATH" + uuid4().hex.upper()
        result.math[token], converted = equation_markdown(node)
        fell_back = fell_back or not converted
        _replace_with_token(node, token)
    return fell_back


@dataclass
class _Item:
    """A numbered paragraph: its label and where Word puts it."""

    kind: str
    label: str
    tight: bool
    key: str  # the list definition it counts in
    level: int
    token: object  # the run that holds its token


def _shift(properties, style, styles, level=None, direct=False):
    """(left indent, first line relative to it) of a paragraph; level is its list level, direct unless its style sets it."""
    found = [_indent(properties)] + ([level.indent] if direct and level else [])
    for entry in styles.chain("paragraph", style):
        found.append(_indent(entry.find(w("pPr"))))
        if level and not direct and entry.find(f"{w('pPr')}/{w('numPr')}") is not None:
            found.append(level.indent)
    left, first = (next((value for value in values if value is not None), 0) for values in zip(*found))
    return left, first


def _label_lists(root, numbering, styles, result):
    """Replace Word numbering with literal label tokens; return the numbered paragraphs and the indents of all."""
    items, shifts = {}, {}
    for paragraph in root.iter(w("p")):
        properties = paragraph.find(w("pPr"))
        style = None if properties is None else _val(properties.find(w("pStyle")))
        num = None if properties is None else properties.find(w("numPr"))
        direct = num is not None and num.find(w("numId")) is not None
        if direct:
            num_id, ilvl = _val(num.find(w("numId"))), _val(num.find(w("ilvl")))
        else:
            num_id, ilvl = styles.numbering(style)
            if num is not None and num.find(w("ilvl")) is not None:
                ilvl = _val(num.find(w("ilvl")))
            elif num_id in numbering.nums:  # the level names its style
                linked = {level.style: index for index, level in numbering.nums[num_id][1].items() if level.style}
                ilvl = next((str(linked[entry.get(w("styleId"))]) for entry in styles.chain("paragraph", style)
                             if entry.get(w("styleId")) in linked), ilvl) if linked else ilvl
        level = to_integer(ilvl)
        label = numbering.next(num_id, level) if num_id and num_id != "0" else None
        if label is None:
            shifts[paragraph] = _shift(properties, style, styles)
            continue
        key, levels, _ = numbering.nums[num_id]
        shifts[paragraph] = _shift(properties, style, styles, levels[level], direct)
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
        if label[0] == "none":
            continue
        # "List Bullet 2" is its own one-level list; the depth is in the style name.
        depth = re.fullmatch(r"list (?:bullet|number) ([2-5])", styles.name(style))
        if depth and level == 0:
            level = int(depth.group(1)) - 1
        token = _run("HDMLIST" + uuid4().hex.upper())
        properties.addnext(token)
        items[paragraph] = _Item(*label, levels.get(to_integer(ilvl)).tight, key, level, token)
        result.lists[token[0].text] = (*label, 0, items[paragraph].tight)
    return items, shifts


STEP = 100  # twentieths of a point; smaller differences between two indents mean nothing


def _nest_lists(root, items, shifts, styles, result):
    """Set how deep each list item lies, also across list definitions, and find the paragraphs that belong to an item."""
    places = {}
    for paragraph in root.iter(w("p")):
        properties = paragraph.find(w("pPr"))
        style = None if properties is None else _val(properties.find(w("pStyle")))
        name, item = styles.name(style), items.get(paragraph)
        parent = paragraph.getparent()
        while parent.tag in {w("sdt"), w("sdtContent"), w("customXml"), w("ins"), w("moveTo")}:
            parent = parent.getparent()
        # The open items as (list, level, place of the label, place of the text), whether other text came after them,
        # and the indent of that text.
        place = places.setdefault(parent, [[], False, 0])
        stack, broken, usual = place
        if re.match(r"heading \d|title$|toc \d|table of figures", name) or (style or "").startswith("HDMHeading"):
            stack.clear()
            if item is not None and item.kind == "bullet":
                paragraph.remove(item.token)
            continue
        left, first = shifts[paragraph]
        if item is None:
            if style == "HDMCode" or not any((node.text or "").strip() for node in paragraph.iter(w("t"))) and \
                    paragraph.find(f".//{w('drawing')}") is None and paragraph.find(f".//{w('pict')}") is None:
                continue
            align = None if properties is None else _val(properties.find(w("jc")))
            owner = next((index for index in reversed(range(len(stack))) if abs(left - stack[index][3]) <= 2 * STEP), None)
            if owner is None or broken or left <= usual + STEP or align in {"center", "right", "end"}:
                place[1:] = True, left
                continue
            del stack[owner + 1:]
            token = "HDMLIST" + uuid4().hex.upper()
            result.lists[token] = ("inside", "", owner, False)
            if properties is None:
                paragraph.insert(0, _run(token))
            else:
                properties.addnext(_run(token))
            continue
        label = left + first
        if broken and all(entry[0] != item.key for entry in stack):
            stack.clear()
        for index, entry in enumerate(stack):
            if entry[0] == item.key and entry[1] >= item.level:
                del stack[index:]
                break
        while stack and not (item.level > stack[-1][1] if stack[-1][0] == item.key else
                             label > stack[-1][2] + STEP or label > stack[-1][2] - STEP and item.level > stack[-1][1]):
            stack.pop()
        result.lists[item.token[0].text] = (item.kind, item.label, len(stack), item.tight)
        stack.append((item.key, item.level, label, left))
        place[1] = False


def _apply_character_styles(root, styles):
    """Raised, lowered and struck text that a character style makes; mammoth reads only the run itself."""
    marks = [w("footnoteReference"), w("endnoteReference"), w("footnoteRef"), w("endnoteRef"), w("annotationReference")]
    for run in root.iter(w("r")):
        properties = run.find(w("rPr"))
        if properties is None:
            continue
        for double in properties.findall(w("dstrike")):
            double.tag = w("strike")
        style = _val(properties.find(w("rStyle")))
        if style is None or any(run.find(mark) is not None for mark in marks):
            continue
        for names in (("vertAlign",), ("strike", "dstrike")):
            if properties.find(w(names[0])) is None:
                found = next((node for one in styles.chain("character", style) for name in names
                              if (node := one.find(f"{w('rPr')}/{w(name)}")) is not None), None)
                if found is not None:
                    properties.append(etree.Element(w(names[0]), dict(found.attrib)))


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
        level = _heading_level(paragraph, labels[paragraph].label if paragraph in labels else "", styles)
        if level is None:
            continue
        _set_style(paragraph, "pPr", "pStyle", f"HDMHeading{level}")
        _strip_bold(paragraph, styles)


def _describe_drawings(root):
    """The alternative text of a drawing of which nothing else can be shown, such as an arrow."""
    for node in list(root.iter(w("drawing"), w("pict"))):
        described = next(node.iter(f"{{{WP}}}docPr"), None)
        shape = next((part for part in node.iter() if isinstance(part.tag, str) and part.tag.startswith(VML) and part.get("alt")), {})
        alt = shape.get("alt") if described is None else described.get("descr")
        run = next((parent for parent in node.iterancestors() if parent.tag == w("r")), None)
        if run is not None and meaningful_alt_text(alt) and next(node.iter(
                a("blip"), VML + "imagedata", VML + "textpath", w("txbxContent"), c("chart"), CHART_EX, dgm("relIds")), None) is None:
            run.append(_run(f"[Drawing not included: {' '.join(description_without_path(alt).split())}]")[0])


def _describe_old_pictures(root):
    """Mammoth reads the description of a picture only in the drawings of newer files."""
    for picture in list(root.iter(VML + "imagedata")):
        alt, key = " ".join(description_without_path(picture.getparent().get("alt") or "").split()), picture.get(f"{{{RELATION}}}id")
        if key and meaningful_alt_text(alt):
            place = etree.Element(f"{{{WP}}}inline")
            etree.SubElement(place, f"{{{WP}}}docPr", descr=alt)
            for tag in (a("graphic"), a("graphicData"), PIC + "pic", PIC + "blipFill"):
                place = etree.SubElement(place, tag)
            etree.SubElement(place, a("blip")).set(f"{{{RELATION}}}embed", key)
            picture.getparent().replace(picture, place.getroottree().getroot())


def _fill_alt_text(root, styles):
    for description in root.iter(f"{{{WP}}}docPr"):
        if meaningful_alt_text(description.get("descr")):
            continue
        paragraph = next((parent for parent in description.iterancestors() if parent.tag == w("p")), None)
        caption = None if paragraph is None else _nearby_caption(paragraph, styles)
        if caption:
            description.set("descr", caption)
        elif "descr" in description.attrib:
            del description.attrib["descr"]


def _hidden(properties):
    vanish = None if properties is None else properties.find(w("vanish"))
    return None if vanish is None else _on(vanish)


def _remove_hidden_text(root, styles, include_hidden):
    """Drop hidden text, which Word never shows or prints, or mark it; True when there was some."""
    if root.find(f".//{w('vanish')}") is None and all(style.find(f".//{w('vanish')}") is None for style in styles.nodes.values()):
        return False
    found, end = False, None
    for run in list(root.iter(w("r"))):
        properties = run.find(w("rPr"))
        hidden = _hidden(properties)
        if hidden is None:
            paragraph = next((parent for parent in run.iterancestors() if parent.tag == w("p")), None)
            style = None if paragraph is None else _val(paragraph.find(f"{w('pPr')}/{w('pStyle')}"))
            character = None if properties is None else _val(properties.find(w("rStyle")))
            # Two styles that both hide the text show it again.
            hidden = bool(styles.flag("paragraph", style, "vanish")) != bool(character and styles.flag("character", character, "vanish"))
        if not hidden:
            continue
        shown = [node for node in run if node.tag not in {w("rPr"), w("fldChar"), w("instrText")}]
        text = any((node.text or "").strip() if node.tag == w("t") else node.tag in {w("drawing"), w("pict"), w("object")} for node in shown)
        found = found or text
        if not include_hidden:
            for node in shown:
                run.remove(node)
        elif text:
            if end is None or run.getprevious() is not end:
                run.addprevious(_run("[Hidden: "))
                end = _run("]")
            run.addnext(end)  # also when it closed the run before this one
    for row in list(root.iter(w("tr"))) if found and not include_hidden else ():
        marks = [_hidden(paragraph.find(f"{w('pPr')}/{w('rPr')}")) for paragraph in row.iter(w("p"))]
        if all(marks) and not any((node.text or "").strip() for node in row.iter(w("t"))):
            row.getparent().remove(row)
    return found


def _join_paragraphs(root, include_hidden):
    """Join a paragraph to the next one as Word shows it: its mark is deleted, moved away or hidden, or it is a drop cap."""
    waiting = {}
    for paragraph in list(root.iter(w("p"))):
        content = waiting.pop(paragraph, [])
        properties = paragraph.find(w("pPr"))
        mark = None if properties is None else properties.find(w("rPr"))
        frame = None if properties is None else properties.find(w("framePr"))
        gone = [] if mark is None else mark.findall(w("del")) + mark.findall(w("moveFrom"))
        if gone or frame is not None and frame.get(w("dropCap"), "none") != "none" or (
                not include_hidden and _hidden(mark) and mark.find(w("specVanish")) is None):
            following = paragraph.getnext()
            while following is not None and following.tag in {w("bookmarkStart"), w("bookmarkEnd"), w("proofErr")}:
                following = following.getnext()
            if following is not None and following.tag == w("p"):
                content += [child for child in paragraph if child is not properties]
                waiting[following] = content
                paragraph.getparent().remove(paragraph)
                continue
            for node in gone:  # mammoth would wait for the next paragraph too
                mark.remove(node)
        if content:
            index = 0 if properties is None else 1
            paragraph[index:index] = content


def _drop_dangling_notes(parts):
    """Take out references to notes that are not there; mammoth stops at them."""
    for kind in ("footnote", "endnote"):
        notes = parts.get(f"word/{kind}s.xml")
        known, told = {} if notes is None else {note.get(w("id")): note for note in notes.iter(w(kind))}, set()
        for name, part in parts.items():
            for node in list(part.iter(w(kind + "Reference"))):
                note = known.get(node.get(w("id")))
                if note is not None and name == "word/document.xml":
                    continue
                if note is not None and part is not notes and note not in told:  # an endnote in a footnote: mammoth would lose it
                    told.add(note)
                    text = " ".join(filter(None, map(_paragraph_text, note.iter(w("p")))))
                    if text:
                        node.addprevious(_run(f" [Note: {text}]")[0])
                node.getparent().remove(node)


def _join_bodies(root):
    """Some programs write several bodies; mammoth reads one."""
    first, *others = root.findall(w("body")) or [None]
    for body in others:
        first.extend(list(body))
        root.remove(body)


PAGE = "\ue000"  # stands for a page number until its line is written
PAGE_FIELD = re.compile(r"\s*(?:PAGE|NUMPAGES|SECTIONPAGES)\b", re.I)
PAGE_TEXT = re.compile(rf"(?:\b(?:pages?|pp?|hal(?:aman)?|hlm|lembar|sheet|seite|p[áa]gina|стр(?:аница)?)\b[.:]?|第)?[\s\-–—(\[|]*{PAGE}"
                       rf"(?:\s*(?:of|dari|von|de|из|/|-|\||{PAGE})\s*(?:{PAGE}|\d+))?[\s\-–—)\]页頁]*", re.I)


def _mark_page_numbers(root):
    """Put PAGE where a header or footer shows a page number."""
    for node in list(root.iter(w("fldSimple"))):
        if PAGE_FIELD.match(node.get(w("instr")) or ""):
            _splice(node, [_run(PAGE)])
    fields = []  # [code, whether its result follows, whether that is a page number or stands in one]
    for node in list(root.iter(w("fldChar"), w("instrText"), w("t"), w("pgNum"))):
        kind = node.get(w("fldCharType"))
        if node.tag == w("pgNum"):
            node.tag, node.text = w("t"), PAGE
        elif node.tag == w("instrText"):
            if fields:
                fields[-1][0] += node.text or ""
        elif kind == "begin":
            fields.append(["", False, bool(fields) and fields[-1][2]])
        elif node.tag == w("t"):
            if fields and fields[-1][2]:
                node.text = ""
        elif fields:
            code, shown, _ = fields[-1]
            if not shown and PAGE_FIELD.match(code):
                node.addprevious(_run(PAGE)[0])
                fields[-1][2] = True
            fields[-1][1] = True
            if kind == "end":
                fields.pop()


def _without_page_number(text):
    """A line of a header or footer without its page number."""
    if PAGE not in text:
        return text
    text = PAGE_TEXT.sub(" ", text).strip(" \t|\u00b7\u2022-\u2013\u2014/,")
    return text if re.search(r"\w", text) else ""


SYMBOL_FONTS = {font for font, _ in dingbats}


def symbol_text(text, *fonts):
    """Unicode for the characters a symbol font keeps in the private area; "Symbol" where the run names no font."""
    names = [re.sub("(?:mt|-Regular)$", "", font.title()) for font in fonts if font and not font.startswith("+")]
    fonts = [name for name in names if name in SYMBOL_FONTS]

    def known(match):
        code = ord(match[0])
        if names and not fonts:  # an icon font keeps its own signs there; the round bullet is the same in all others
            return "\u2022" if code == 0xF0B7 else match[0]
        return chr(next(filter(None, (dingbats.get((font, code & 0xFF)) for font in (*fonts, "Symbol"))), code))

    return re.sub("[\uf020-\uf0ff]", known, text)


def _sign(symbol):
    """The character of a w:sym element, or None when only its font knows it."""
    code = symbol.get(w("char")) or ""
    if not re.fullmatch("[0-9A-Fa-f]{1,4}", code) or int(code, 16) < 32:
        return None
    font, char = symbol.get(w("font")) or "", chr(int(code, 16))
    if font in SYMBOL_FONTS:
        char = symbol_text(chr(0xF000 + ord(char)) if ord(char) < 256 else char, font)
    return None if unicodedata.category(char) in {"Co", "Cs", "Cn"} else char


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


def _link_shapes(root, relations, listed):
    """The address of a link on a text box or another shape stands after its words; mammoth reads only those of new pictures."""
    links = {key: target for key, _, target, inside in relations if not inside}
    around, codes = {}, []  # the address of the link in the text that a drawing stands in; the codes of the open fields
    _simplify_link_fields(root)
    for node in root.iter(w("fldChar"), w("instrText"), w("drawing"), w("pict")):
        kind = node.get(w("fldCharType"))
        if kind == "begin":
            codes.append("")
        elif codes and kind == "end":
            codes.pop()
        elif codes and node.tag == w("instrText"):
            codes[-1] += node.text or ""
        elif node.tag in {w("drawing"), w("pict")}:
            holder = next(node.iterancestors(w("hyperlink"), w("txbxContent")), node)
            field = re.fullmatch(r'\s*HYPERLINK "(.*)"\s*', codes[-1]) if codes else None
            around[node] = links.get(holder.get(f"{{{RELATION}}}id")) if holder.tag == w("hyperlink") else field and field[1]
    for node in reversed(list(around)):  # what stands in a box first
        found = [part.attrib.pop("href") for part in node.iter() if isinstance(part.tag, str) and part.tag.startswith(VML) and part.get("href")]
        picture = node.find(f".//{a('graphicData')}/{PIC}pic") is not None
        if listed or not picture:
            for link in list(node.iter(a("hlinkClick"))):
                found.append(links.get(link.get(f"{{{RELATION}}}id")) or "")
                link.getparent().remove(link)
        run, box = next(node.iterancestors(w("r")), None), next(node.iter(w("txbxContent")), None)
        picture = picture or listed and next(node.iter(a("blip"), VML + "imagedata"), None) is not None
        if around[node] and box is None:
            found = [] if picture else [around[node]]  # the link stays with a picture, but mammoth takes others out of it
        for address in dict.fromkeys(quote(address.strip(), safe=":/?#@!$&*+,;=%~'()") for address in found):
            if run is None or url_scheme(address) not in {"http", "https", "mailto"}:
                continue
            if around[node] and box is None:
                run.addnext(_run(f" {address} " if listed else address))
                continue
            line = etree.Element(w("p"))
            for kind in ("begin", "", "separate", None, "end"):
                line.append(_run(address if kind is None else ""))
                if kind:
                    line[-1][0].tag = w("fldChar")
                    line[-1][0].set(w("fldCharType"), kind)
                elif kind == "":
                    line[-1][0].tag, line[-1][0].text = w("instrText"), f' HYPERLINK "{address}" '
            if box is not None:
                box.append(line)
            else:
                for part in (_run(" "), *reversed(line), _run(" ")):  # apart from its neighbours
                    run.addnext(part)


def _resolve_alternates(root, relations, listed=False):
    """Keep one copy of each drawing and expose text boxes that mammoth would not read, or a plain list."""
    for node in list(root.iter(f"{{{MC}}}AlternateContent")):
        # Mammoth reads the legacy fallback; without one, or without the words, the modern copy is all there is.
        fallback, choice = node.find(f"{{{MC}}}Fallback"), node.find(f"{{{MC}}}Choice")
        kept = [] if fallback is None else list(fallback)
        if choice is not None and (not kept or next(fallback.iter(w("txbxContent")), None) is None and any(
                next(fallback.iter(VML + "imagedata"), None) is None or "".join(box.itertext(w("t"))).strip() for box in choice.iter(w("txbxContent")))):
            kept = list(choice)
        elif choice is not None and next(choice.iter(CHART_EX), None) is not None:  # beside its picture, for its numbers
            kept += list(choice)
        if node.getparent() is not None:
            _splice(node, kept)
    _link_shapes(root, relations, listed)
    for path in list(root.iter(VML + "textpath")):  # WordArt of older files
        run = next((parent for parent in path.iterancestors() if parent.tag == w("r")), None)
        if run is not None and (path.get("string") or "").strip():
            run.extend(_run(f" {' '.join(path.get('string').split())} "))  # in the run: hidden with it, and apart from its neighbours
    for body in list(root.iter(a("txBody"))):  # a drawing pasted from another program
        body.tag = w("txbxContent")
        for line in list(body):
            text = "".join((node.text or "") if node.tag == a("t") else " " for node in line.iter(a("t"), a("br")))
            body.remove(line)
            if text.strip():
                etree.SubElement(body, w("p")).append(_run(text))
    for box in list(root.iter(w("txbxContent"))):
        drawing = next((parent for parent in box.iterancestors() if parent.tag == w("drawing")), None)
        if drawing is not None:
            picture = etree.Element(w("pict"))
            picture.append(box)
            drawing.addprevious(picture)
            for description in drawing.iter(f"{{{WP}}}docPr"):  # it is told by its words
                description.attrib.pop("descr", None)
        for parent in box.iterancestors():  # v:oval, v:line... are unknown to mammoth
            if parent.tag in {w("pict"), w("p")}:
                break
            if parent.tag.startswith(VML) and parent.tag[len(VML):] not in {"shape", "rect", "roundrect", "group", "textbox"}:
                parent.tag = VML + "shape"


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
            field = LINK_FIELD_PATTERN.match("".join(code.text or "" for code in codes))
            if field:
                url, anchor, last = "", "", ""
                for quoted, word in FIELD_ARGUMENT_PATTERN.findall(field.group(1)):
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


def text_with_address(words, address):
    """The words of a link for a plain list, which has no links: its address follows, unless they name it."""
    bare = re.sub(r"^(?:https?://(?:www\.)?|mailto:)|/$", "", address, flags=re.I).lower()
    return f"{words} ({address})" if words.strip() and re.match("https?:|mailto:", address, re.I) and bare not in words.lower() else words


def _write_addresses(part, relations):
    links = {key: target for key, _, target, inside in relations if not inside}
    for link in part.iter(w("hyperlink")):
        words = "".join(node.text or "" for node in link.iter(w("t")))
        link.append(_run(text_with_address(words, links.get(link.get(f"{{{RELATION}}}id")) or "")[len(words):]))
    _simplify_link_fields(part)
    stack = []  # [code, words of the result]
    for node in list(part.iter(w("fldChar"), w("instrText"), w("t"))):
        kind = node.get(w("fldCharType"))
        if kind == "begin":
            stack.append(([], []))
        elif stack and kind == "end":
            code, words = map("".join, stack.pop())
            if stack:
                stack[-1][1].append(words)
            target = re.fullmatch(r'\s*HYPERLINK "(.*)"\s*', code)
            if target and node.getparent().tag == w("r"):
                node.getparent().addnext(_run(text_with_address(words, target[1])[len(words):]))
        elif stack and node.tag != w("fldChar"):
            stack[-1][node.tag == w("t")].append(node.text or "")


# Fields that Word draws by itself; the file holds no text for them.
GENERATED_FIELDS = {"EQ", "LISTNUM", "AUTONUM", "AUTONUMLGL", "AUTONUMOUT", "DISPLAYBARCODE", "MERGEBARCODE"}
RUBY_FIELD = re.compile(r"\s*EQ\b.*\\o\s*\\ad\s*\(\s*\\s\s*\\up\s*\d+\s*\((.*)\)\s*[,;](.*)\)\s*", re.I | re.S)


def generated_field_text(code):
    """What stands for such a field; the reading above Japanese or Chinese words follows them, as for w:ruby."""
    ruby = RUBY_FIELD.fullmatch(code[:300])  # a longer one is no reading, and would take the pattern long
    return f"{ruby[2].strip()}({ruby[1].strip()})" if ruby else f"[Field: {' '.join(code.split())}]"


def _show_drawn_fields(root, include_hidden):
    """Text for fields without a stored result: mammoth and the file have none."""
    stack = []  # [code, whether its result follows, whether that shows something]
    for node in list(root.iter(w("fldChar"), w("instrText"), w("t"), w("drawing"), w("pict"), w("object"))):
        kind = node.get(w("fldCharType"))
        if node.tag == w("instrText"):
            if stack:
                stack[-1][0] += node.text or ""
        elif node.tag != w("fldChar"):
            if stack:
                stack[-1][2] = stack[-1][2] or stack[-1][1]
        elif kind == "begin":
            stack.append(["", False, False])
        elif stack and kind == "separate":
            stack[-1][1] = True
        elif stack and kind == "end":
            code, _, stored = stack.pop()
            if stored and stack:  # what a field shows, the field around it shows
                stack[-1][2] = stack[-1][2] or stack[-1][1]
            words = [quoted or word for quoted, word in FIELD_ARGUMENT_PATTERN.findall(code)]
            name, text = words[0].upper() if words else "", ""
            if stored or not name:
                continue
            if name in GENERATED_FIELDS:
                text = generated_field_text(code)
            elif name in {"MACROBUTTON", "GOTOBUTTON"}:
                text = (code.split(None, 2) + ["", ""])[2].strip()
            elif name == "SYMBOL" and len(words) > 1 and re.fullmatch("[0-9]{1,5}", words[1]):
                font = words[words.index("\\f") + 1] if "\\f" in words[:-1] else ""
                number = int(words[1])
                known = dingbats.get((font.title(), number & 0xFF)) if number < 256 or 0xF000 <= number < 0xF100 else None
                if known or 32 <= number < 0xD800 or 0xF900 <= number < 0xFFFE:
                    text = chr(known or number) if known or not 127 < number < 160 else bytes([number]).decode("cp1252", "ignore")
            hidden = node.getparent().tag == w("r") and _hidden(node.getparent().find(w("rPr")))
            if text and node.getparent().tag == w("r") and (include_hidden or not hidden):
                node.getparent().addnext(_run(f"[Hidden: {text}]" if hidden else text))


def _flatten_deep_tables(root):
    """Keep the text of tables more than ten levels deep; mammoth would run out of stack."""
    depths = {}
    for table in root.iter(w("tbl")):
        depths[table] = depths.get(next((parent for parent in table.iterancestors() if parent.tag == w("tbl")), None), 0) + 1
    for table in [table for table, depth in depths.items() if depth == 11]:
        _splice(table, [node for node in table.iter(w("p"))
                        if next(parent for parent in node.iterancestors() if parent.tag in {w("p"), w("tbl")}).tag == w("tbl")])


def _unwrap_mammoth_gaps(root, styles, include_hidden):
    """Expose text that mammoth would drop: field results, dropdown choices, ruby, bidi wrappers."""
    for node in list(root.iter(w("fldSimple"), w("bdo"), w("dir"))):
        _splice(node, [child for child in node if child.tag != w("fldData")])
    _show_drawn_fields(root, include_hidden)
    for node in root.iter(w("t")):
        if node.text and re.search("[\uf020-\uf0ff]", node.text):
            properties = node.getparent().find(w("rPr"))
            fonts = None if properties is None else properties.find(w("rFonts"))
            style = None if properties is None else _val(properties.find(w("rStyle")))
            names = [] if fonts is None else list(filter(None, map(fonts.get, (w("ascii"), w("hAnsi")))))
            names = names or [name for name in (styles.font("character", style),) if name]
            node.text = symbol_text(node.text, *names)
    for table in root.iter(w("tbl")):
        skipped = [(row, to_integer(_val(row.find(f"{w('trPr')}/{w('gridBefore')}"))) or 0) for row in table.findall(w("tr"))]
        least = min((number for _, number in skipped), default=0)
        for row, number in skipped:  # the row starts in a later column
            first, number = row.find(w("tc")), min(number - least, 63)
            if first is None or number < 1:
                continue
            space = row.find(f"{w('trPr')}/{w('wBefore')}")
            if space is not None and space.get(w("type")) == "dxa" and (to_integer(space.get(w("w"))) or 0) < 400:
                # A few millimetres are an indent: the first cell takes them, and the columns still meet.
                properties = first.find(w("tcPr"))
                if properties is None:
                    properties = etree.Element(w("tcPr"))
                    first.insert(0, properties)
                span = properties.find(w("gridSpan"))
                if span is None:
                    span = etree.SubElement(properties, w("gridSpan"), {w("val"): "1"})
                span.set(w("val"), str((to_integer(span.get(w("val"))) or 1) + number))
                continue
            for _ in range(number):
                empty = etree.Element(w("tc"))
                etree.SubElement(empty, w("p"))
                first.addprevious(empty)
    for ruby in list(root.iter(w("ruby"))):
        run, base, reading = ruby.getparent(), ruby.find(w("rubyBase")), ruby.find(w("rt"))
        if run is None or run.tag != w("r") or base is None:
            continue
        text = "" if reading is None else "".join(node.text or "" for node in reading.iter(w("t")))
        _splice(run, list(base) + ([_run(f"({text})")] if text else []))
    for choice in list(root.iter(w("ddList"))):
        entries = [_val(entry, "") for entry in choice.findall(w("listEntry"))]
        selected = choice.find(w("result"))
        index = to_integer(_val(choice.find(w("default")) if selected is None else selected))
        run = next((parent for parent in choice.iterancestors() if parent.tag == w("r")), None)
        if run is not None and 0 <= index < len(entries):
            run.addprevious(_run(entries[index]))
    for tag, replacement in (("cr", "br"), ("ptab", "tab")):
        for node in root.iter(w(tag)):
            node.tag = w(replacement)
    for node in list(root.iter(w("br"))):
        if node.get(w("type")) in {"page", "column"}:  # mammoth drops it: two words would become one
            paragraph = next((parent for parent in node.iterancestors() if parent.tag == w("p")), None)
            nodes = [] if paragraph is None else _own_nodes(paragraph)
            place = nodes.index(node) if node in nodes else 0
            if all(any((other.text or "").strip() for other in side) for side in (nodes[:place], nodes[place:])):
                del node.attrib[w("type")]
    for node in list(root.iter(w("softHyphen"), w("noBreakHyphen"), w("sym"))):
        shown = "\u2011" if node.tag == w("noBreakHyphen") else _sign(node) if node.tag == w("sym") else None
        if shown is not None:
            _splice(node, [_run(shown)[0]])
        elif node.tag == w("softHyphen") or not re.fullmatch(r"[0-9A-Fa-f]{1,6}", node.get(w("char")) or ""):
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
        if tab is not None and PAGE_NUMBER_PATTERN.fullmatch("".join(node.text or "" for node in nodes[tab + 1:]).strip()):
            for node in nodes[tab:]:
                node.getparent().remove(node)
            dropped = True
        token = "HDMLIST" + uuid4().hex.upper()
        result.lists[token] = ("bullet", "", int(level.group(1) or 1) - 1, False)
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
            return inherited or ""
        fonts, style = properties.find(w("rFonts")), _val(properties.find(w("rStyle")))
        direct = None if fonts is None else fonts.get(w("ascii"))
        return (direct or styles.font("character", style) or inherited or "").lower()

    paragraphs = []
    for paragraph in root.iter(w("p")):
        runs = [run for run in paragraph.iter(w("r")) if "".join(t.text or "" for t in run.findall(w("t"))).strip()]
        if runs:
            properties = paragraph.find(w("pPr"))
            style = None if properties is None else _val(properties.find(w("pStyle")))
            inherited = styles.font("paragraph", style)
            paragraphs.append((paragraph, styles.name(style), runs, [font(run, inherited) for run in runs]))
    mono = [all(name in CODE_FONTS for name in fonts) for *_, fonts in paragraphs]
    by_font = sum(mono) * 2 <= len(mono)  # a document typed in Courier is not all code
    blocks, blank = [], {}
    for (paragraph, name, runs, fonts), coded in zip(paragraphs, mono):
        if paragraph in labels or _in(paragraph, {w("tbl"), w("txbxContent")}) or name.startswith(("heading", "title", "toc")):
            continue
        preformatted = "preformatted" in name
        named = CODE_STYLE_PATTERN.fullmatch(name) and not preformatted
        if named or preformatted or by_font and coded:
            # Courier and pasted web text are also used for prose.
            doubtful = not named and (preformatted or bool(COURIER_FONTS.intersection(fonts)))
            before = paragraph.getprevious()
            while before is not None and before.tag == w("p") and not len(before.findall(f".//{w('r')}/*")):
                before = before.getprevious()  # an empty line
            if blocks and before is blocks[-1][-1][0]:
                blocks[-1].append((paragraph, doubtful))
            else:
                blocks.append([(paragraph, doubtful)])
    for block in blocks:
        lines = [_own_text(paragraph) for paragraph, _ in block]
        # Doubtful text itself has to look like code.
        if not any(doubtful for _, doubtful in block) or (
                max(map(len, lines)) <= 120 and any(map(CODE_LINE_PATTERN.search, lines))):
            for (paragraph, _), first in zip(block, [True] + [False] * len(block)):
                _set_style(paragraph, "pPr", "pStyle", "HDMCode")
                before = paragraph.getprevious()
                while not first and before.find(f"{w('pPr')}/{w('pStyle')}[@{w('val')}='HDMCode']") is None:
                    _set_style(before, "pPr", "pStyle", "HDMCode")
                    before.append(_run(" "))
                    before = before.getprevious()
    for (paragraph, _, runs, fonts), coded in zip(paragraphs, mono):
        for run, name in zip(runs, fonts):
            named = CODE_STYLE_PATTERN.fullmatch(styles.name(_val(run.find(f"{w('rPr')}/{w('rStyle')}")), "character"))
            if named or (by_font and not coded and name in CODE_FONTS and len(run.findtext(w("t")) or "") <= 120):
                for child in list(run.find(w("rPr"))) if run.find(w("rPr")) is not None else ():
                    child.getparent().remove(child)
                _set_style(run, "rPr", "rStyle", "HDMCodeRun")


def _own_text(paragraph):
    """Text of one paragraph without the text boxes anchored in it."""
    return "".join((node.text or "") if node.tag == w("t") else " " for node in _own_nodes(paragraph))


def _own_nodes(paragraph):
    return [node for node in paragraph.iter(w("t"), w("tab"), w("br"))
            if next((p for p in node.iterancestors() if p.tag in {w("p"), w("tabs")}), None) is paragraph]


def _columns(paragraph, styles):
    """The cells of a line that tabs part into columns, each a list of runs, and its tab stops; None when it is anything else."""
    cells = [[]]
    for child in paragraph:
        if child.tag in {w("bookmarkStart"), w("bookmarkEnd"), w("proofErr"), w("pPr")}:
            continue
        if child.tag != w("r"):
            return None
        properties, part = child.find(w("rPr")), None
        for node in child:
            if node.tag == w("tab"):
                if any("".join(run.itertext()).strip() for run in cells[-1]):  # two tabs in a row are one gap
                    cells.append([])
                part = None
            elif node.tag == w("t"):
                if part is None:
                    part = etree.Element(w("r"))
                    if properties is not None:
                        part.append(deepcopy(properties))
                    cells[-1].append(part)
                part.append(deepcopy(node))
            elif node.tag not in {w("rPr"), w("lastRenderedPageBreak")}:
                return None
    texts = ["".join(text for run in cell for text in run.itertext()).strip() for cell in cells]
    if len(cells) < 3 or any(len(text) > 60 or not re.search(r"\w", text) for text in texts) or \
            re.fullmatch(r"\(?[\w.]{1,8}[.)]", texts[0]):  # a typed label: an item, not a row
        return None
    properties = paragraph.find(w("pPr"))
    style = None if properties is None else _val(properties.find(w("pStyle")))
    stops = [] if properties is None else [(node.get(w("val")), node.get(w("pos"))) for node in properties.iter(w("tab"))]
    return cells, (len(cells), stops, styles.name(style))


def _place_tabs(root, items, styles):
    """Tabs part words: lines with the same three or more columns become a table, any other tab a visible gap or a space."""
    tables, after = [], None
    for paragraph in list(root.iter(w("p"))):
        tabs = [node for node in paragraph.iter(w("tab")) if node.getparent().tag == w("r")]
        style = _val(paragraph.find(f"{w('pPr')}/{w('pStyle')}"), "")
        if not tabs or style == "HDMCode":
            continue
        name = styles.name(style)
        plain = style.startswith("HDMHeading") or re.match(r"heading \d|title$|toc \d|table of figures", name)
        columns = None if plain or paragraph in items or _in(paragraph, {w("tbl")}) else _columns(paragraph, styles)
        if columns:
            if tables and paragraph.getprevious() is after and tables[-1][0][1][1] == columns[1]:
                tables[-1].append((paragraph, columns))
            else:
                tables.append([(paragraph, columns)])
            after = paragraph
        nodes = _own_nodes(paragraph)
        before = ""
        for index, node in enumerate(nodes):
            if node.tag != w("tab"):
                before = "" if node.tag == w("br") else (before + (node.text or ""))[-200:]
                continue
            following = next((other for other in nodes[index + 1:index + 50] if other.tag == w("br") or (other.text or "").strip()), None)
            following = "" if following is None or following.tag == w("br") else following.text.strip()
            # "1.", "a)", "Name:" and a bullet stand beside their text; words apart from words are columns.
            near = plain or not before.strip() or re.search(r"[^\w\s\"'\u201d%]$|^[\d.]+$", before.strip()) \
                or following[:1] in ":;,.)"
            node.tag, node.text = w("t"), "" if not following else " " if near else "\u2003" if before[-1:] != "\u2003" else ""
            node.set(XML_SPACE, "preserve")
            before += node.text
    for lines in tables:
        if len(lines) < 2:
            continue
        table = etree.Element(w("tbl"))
        for _, (cells, _) in lines:
            row = etree.SubElement(table, w("tr"))
            for cell in cells:
                etree.SubElement(etree.SubElement(row, w("tc")), w("p")).extend(cell)
        lines[0][0].addprevious(table)
        for paragraph, _ in lines:
            table.getparent().remove(paragraph)


def _points(node):
    """Cached values by point index; multi-level categories are joined from the outer level in."""
    if node is None:
        return {}
    levels = node.findall(f".//{c('lvl')}") or [node]
    dates = "yy" in (node.findtext(f".//{c('formatCode')}") or "").lower()
    joined = {}
    for depth, level in enumerate(levels):
        values = {to_integer(point.get("idx")): _number(point.findtext(c("v")) or "", dates) for point in level.iter(c("pt"))}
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


def _point_labels(series):
    """{index: text} of the labels that somebody typed at the points of a series, or took from cells."""
    texts = {}
    for label in series.iterfind(f"{c('dLbls')}/{c('dLbl')}[{c('idx')}]"):
        typed = " ".join("".join(t.text or "" for t in label.iterfind(f"{c('tx')}/{c('rich')}//{a('r')}/{a('t')}")).split())
        if re.search(r"\w", typed):  # a lone separator between fields says nothing
            texts[to_integer(label.find(c("idx")).get("val"))] = typed
    ranges = series.find(".//{*}dlblRangeCache")
    if ranges is not None and (any(node.get("val") not in {"0", "false"} for node in series.iter("{*}showDataLabelsRange"))
                               or any(node.get("type") == "CELLRANGE" for node in series.iter(a("fld")))):
        for index, text in _points(ranges).items():
            texts[index] = " ".join(filter(None, (text, texts.get(index))))
    return texts


def chart_rows(root):
    """(title, table rows) from the values a chart part caches; no rows when it caches none."""
    title = _title(root.find(f"{c('chart')}/{c('title')}"))
    axes = [text for axis in root.iter(c("catAx"), c("dateAx"), c("valAx"), c("serAx"))
            for text in (_title(axis.find(c("title"))), _title(axis.find(f"{c('dispUnits')}/{c('dispUnitsLbl')}"))) if text]
    axes += [f"trend line: {name.strip()}" for name in dict.fromkeys(node.findtext(c("name")) or "" for node in root.iter(c("trendline"))) if name.strip()]
    title += (" " if title else "") + f"({'; '.join(axes)})" if axes else ""
    series = []
    for node in root.iter(c("ser")):
        categories = _points(next((n for n in (node.find(c("cat")), node.find(c("xVal"))) if n is not None), None))
        values = _points(next((n for n in (node.find(c("val")), node.find(c("yVal"))) if n is not None), None))
        name = node.find(c("tx"))
        name = "" if name is None else " ".join(_points(name).values()) or name.findtext(c("v")) or ""
        for index, label in _point_labels(node).items():
            if label != values.get(index):
                values[index] = f"{values[index]} ({label})" if values.get(index) else label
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


def newer_chart(root):
    """(title, table rows) of a waterfall, treemap, funnel or other chart of Office 2016."""
    from .office_structure import modern_chart_rows

    def words(node):
        return "" if node is None else _title(node) or " ".join((node.findtext(".//{*}v") or "").split())
    try:
        rows = modern_chart_rows(root)
    except (TypeError, ValueError):  # a point without its number
        rows = []
    names = [words(series.find("{*}tx")) for series in root.iter("{*}series")]
    if rows:  # every set of points has its labels first and its values last
        rows.insert(0, ["Category"] * (len(rows[0]) - 1) + [next(filter(None, names), "Value")])
    return words(root.find("{*}chart/{*}title")), rows


def _point_text(point):
    text = " ".join("".join(" " if t.tag == a("br") else t.text or "" for t in paragraph.iter(a("t"), a("br"), math_tag("t")))
                    for paragraph in point.iter(a("p")))
    return " ".join(text.split())


def diagram_items(root):
    """(level, text) for each SmartArt node, in the order its outline shows them."""
    texts, order, arrows = {}, [], {}
    for point in root.iter(dgm("pt")):
        kind, text = point.get("type", "node"), _point_text(point)
        if kind in {"node", "asst"}:
            texts[point.get("modelId")] = text
            order.append(point.get("modelId"))
        elif kind in {"parTrans", "sibTrans"} and text and not text.isdecimal():
            arrows[point.get("modelId")] = text
    children, lines = {}, {}
    for link in root.iter(dgm("cxn")):
        if link.get("type", "parOf") == "parOf":
            children.setdefault(link.get("srcId"), []).append((to_integer(link.get("srcOrd")), link.get("destId")))
            lines[link.get("destId")] = link.get("parTransId"), link.get("sibTransId")
    items, seen = [], set()

    def visit(todo):  # [(level, node or None, arrow)], the next one last
        while todo:
            level, node, arrow = todo.pop()
            if arrow in arrows:
                items.append((level, arrows.pop(arrow)))
            if node in seen or node not in texts:
                continue
            seen.add(node)
            if texts[node]:
                items.append((level, texts[node]))
            todo.append((level, None, lines.get(node, (None, None))[1]))  # what stands at the arrow to the next one
            todo += below(node, min(level + bool(texts[node]), 20))

    def below(node, level):
        return [(level, child, lines[child][0]) for _, child in sorted(children.get(node, []), key=lambda entry: entry[0], reverse=True)]

    for point in root.iter(dgm("pt")):
        if point.get("type") == "doc":
            visit(below(point.get("modelId"), 0))
    for node in order:
        visit([(0, node, None)])
    return items + [(0, text) for text in arrows.values()]


def _place_graphics(root, name, archive, names, result, damaged):
    """Write chart data and SmartArt text after the paragraph that shows them."""
    nodes = list(root.iter(c("chart"), CHART_EX, dgm("relIds")))
    targets = {key: target for key, _, target, _ in _relations(archive, name, names, damaged)} if nodes else {}
    unread, done = False, set()
    for node in nodes:
        chart = node.tag != dgm("relIds")
        part = targets.get(node.get(f"{{{RELATION}}}" + ("id" if chart else "dm")))
        anchor = next((parent for parent in node.iterancestors() if parent.tag == w("p")), None)
        if anchor is None or part not in names:
            unread = True
            continue
        if part in done:
            repeat = etree.Element(w("p"))
            repeat.append(_run(f"[Same {'chart' if chart else 'diagram'} as before]"))
            anchor.addnext(repeat)
            continue
        done.add(part)
        source, blocks = _part(archive, part, damaged), []
        if source is None:
            unread = True
            continue
        if chart:
            title, rows = chart_rows(source) if node.tag == c("chart") else newer_chart(source)
            blocks.append(etree.Element(w("p")))
            blocks[0].append(_run("Chart" + (": " + title if title else "")))
            if rows:
                blocks.append(etree.Element(w("tbl")))
                for row in rows:
                    line = etree.SubElement(blocks[1], w("tr"))
                    for value in row:
                        etree.SubElement(etree.SubElement(line, w("tc")), w("p")).append(_run(value))
            unread = unread or not rows
            for _, kind, drawing, _ in _relations(archive, part, names, damaged):
                if kind == "chartUserShapes" and drawing in names:  # text boxes drawn on the chart
                    drawing = _part(archive, drawing, damaged)
                    for line in () if drawing is None else drawing.iter(a("p")):
                        text = "".join(node.text or "" for node in line.iter(a("t")))
                        if text.strip():
                            blocks.append(etree.Element(w("p")))
                            blocks[-1].append(_run(text))
        else:
            for level, text in diagram_items(source):
                token = "HDMLIST" + uuid4().hex.upper()
                result.lists[token] = ("bullet", "", level, False)
                blocks.append(etree.Element(w("p")))
                blocks[-1].extend([_run(token), _run(text)])
        for block in reversed(blocks):
            anchor.addnext(block)
    return unread


def _name_linked_pictures(part, name, archive, names):
    """A picture that Word loads from an address or path: a link or a note, as mammoth would leave it out."""
    rels = posixpath.join(posixpath.dirname(name), "_rels", posixpath.basename(name) + ".rels")
    addresses = {entry.get("Id"): entry.get("Target") or "" for entry in parse_part(archive.read(rels))
                 if entry.get("TargetMode") == "External"} if rels in names else {}
    found = ()
    for node in list(part.iter(a("blip"), VML + "imagedata")) if addresses else ():
        ids = [node.get(f"{{{RELATION}}}{key}") for key in ("embed", "id", "link")]
        key = next(filter(None, ids), None)
        run = next((parent for parent in node.iterancestors() if parent.tag == w("r")), None)
        if key not in addresses or run is None or run.getparent() is None:
            continue
        alt = _description(node)
        if url_scheme(addresses[key]) in {"http", "https"}:
            shown = etree.Element(w("hyperlink"))
            shown.set(f"{{{RELATION}}}id", key)
            shown.append(_run(f"Picture: {alt}" if alt else "Picture"))
            found = (REMOTE_PICTURE_WARNING,)
        else:
            shown = _run(f"[Picture not included: {alt or 'no description'}]")
        run.addnext(shown)
        node.getparent().remove(node)
    return found


def _description(picture):
    drawing = next((parent for parent in picture.iterancestors() if parent.tag in {w("drawing"), w("pict")}), picture)
    described = next(drawing.iter(f"{{{WP}}}docPr"), None)
    alt = picture.getparent().get("alt") if described is None else described.get("descr") or described.get("title")
    alt = " ".join(description_without_path(alt or "").split())
    return alt if meaningful_alt_text(alt) else ""


def _place_side_pictures(part, relations, archive, images, known):
    """A logo stands in the line of the header that shows it, with its description."""
    targets = {key: target for key, _, target, inside in relations if inside}
    for node in list(part.iter(a("blip"), VML + "imagedata")):
        key = node.get(f"{{{RELATION}}}embed") or node.get(f"{{{RELATION}}}id")
        run, target, alt = next(node.iterancestors(w("r")), None), targets.get(key, ""), _description(node)
        if not key or run is None:
            continue
        if (target, alt) not in known:
            suffix = posixpath.splitext(target)[1].lower()
            try:
                known[target, alt] = images.add(archive.read(target), MIME_TYPES.get(suffix, "image/x-" + suffix[1:]), alt or "Word document image")
            except (*DAMAGED_PART_ERRORS, KeyError):
                known[target, alt] = "[Image unavailable in source]"
        run.append(_run(known[target, alt])[0])


def _place_objects(parts, labels, archive, names, objects):
    """Convert the files inside the document; what cannot be converted keeps its preview picture."""
    if any(next(node.iter(OLE_OBJECT), None) is None for root in parts.values() for node in root.iter(w("object"))):
        objects.warn(NOT_CONVERTED_WARNING)
    for part, root in parts.items():
        relations = f"word/_rels/{posixpath.basename(part)}.rels"
        nodes = list(root.iter(OLE_OBJECT, w("altChunk")))
        if not nodes or relations not in names:
            if nodes:
                objects.warn(NOT_CONVERTED_WARNING)
            continue
        try:
            targets = {entry.get("Id"): (entry.get("Target") or "", entry.get("TargetMode") == "External")
                       for entry in parse_part(archive.read(relations))}
        except (SyntaxError, BadZipFile):
            targets = {}

        def read(key):
            target = targets.get(key, ("", False))[0]
            target = target.lstrip("/") if target.startswith("/") else posixpath.normpath("word/" + target)
            try:
                return archive.read(target) if target in names else b""
            except BadZipFile:
                return b""

        for node in nodes:
            if node.tag == w("altChunk"):  # a whole file that Word shows as part of the text
                key = node.get(f"{{{RELATION}}}id")
                name = posixpath.basename(targets.get(key, ("",))[0])
                token = objects.chunk(read(key), name) if name else ""
                if not name:
                    objects.warn(NOT_CONVERTED_WARNING)
                if token:
                    content = etree.Element(w("p"))
                    content.append(_run(token))
                    node.addnext(content)
                continue
            shape = next((parent for parent in node.iterancestors() if parent.tag in {w("object"), w("pict")}), None)
            run = None if shape is None else next((parent for parent in shape.iterancestors() if parent.tag == w("r")), None)
            anchor = None if run is None else next((parent for parent in run.iterancestors() if parent.tag == w("p")), None)
            if anchor is None:
                objects.warn(NOT_CONVERTED_WARNING)
                continue
            key, program = node.get(f"{{{RELATION}}}id"), node.get("ProgID") or ""
            if node.get("Type") == "Link" or targets.get(key, ("", False))[1]:
                run.addnext(_run(f" [Linked file: {linked_file_name(targets.get(key, ('',))[0])}]"))
                continue
            block = part == "word/document.xml" and anchor not in labels and next(anchor.iterancestors(w("tc")), None) is None
            icon = node.get("DrawAspect") == "Icon"
            found = objects.add(read(key), program, icon or not block)
            if found is None:
                if next(shape.iter(VML + "imagedata"), None) is None:
                    run.addnext(_run(f"[Embedded object: {program or 'unknown'}]"))
                continue
            label, token, converted = found
            if token:
                heading = etree.Element(w("p"))
                heading.append(_run(label))
                etree.SubElement(heading[0], w("rPr")).append(etree.Element(w("i")))
                heading[0].insert(0, heading[0][-1])
                content = etree.Element(w("p"))
                content.append(_run(token))
                anchor.addnext(content)
                anchor.addnext(heading)
            else:
                run.addnext(_run(label))
            if "Chart" in program or not (converted or icon):  # the picture shows more than its numbers or its name
                continue
            for picture in shape.iter(VML + "imagedata"):
                objects.replace_picture(read(picture.get(f"{{{RELATION}}}id")))
            shape.getparent().remove(shape)


def _side_parts(archive, names, root, styles, include_hidden, damaged, numbering, result, images):
    """Headers, footers and comments live outside document.xml; list them after the body."""
    def prepare(part, name):
        relations = _relations(archive, name, names, damaged)
        etree.strip_elements(part, w("del"), w("moveFrom"), with_tail=False)
        _resolve_alternates(part, relations, listed=True)
        _describe_drawings(part)
        _remove_hidden_text(part, styles, include_hidden)
        warnings.extend(_name_linked_pictures(part, name, archive, names))
        if images is not None:
            _place_side_pictures(part, relations, archive, images, pictures)
        _write_addresses(part, relations)
        for box in list(part.iter(w("checkBox"))):
            state, run = box.find(w("checked")), next(box.iterancestors(w("r")), None)
            state = box.find(w("default")) if state is None else state
            if run is not None:
                run.addnext(_run("\u2610" if state is None or not _on(state) else "\u2611"))

    def finish(part):
        nonlocal fell_back
        fell_back = _replace_equations(part, result) or fell_back
        _label_lists(part, ListNumbering(numbering, styles), styles, result)
        _unwrap_mammoth_gaps(part, styles, include_hidden)

    def shown(text):
        return TOKEN_PATTERN.sub(lambda match: result.label(match[0], match.string[match.end():]), escape_inline_text(text))

    sections, warnings, pictures = [], [], {}
    edges, fell_back = [], False
    for name in sorted((n for n in names if re.fullmatch(r"word/(header|footer)\d*\.xml", n)), key=lambda n: ("footer" in n, n)):
        part = _part(archive, name, damaged)
        if part is None:
            continue
        prepare(part, name)
        _mark_page_numbers(part)
        if next(part.iter(c("chart"), CHART_EX, dgm("relIds")), None) is not None:
            warnings.append("Charts and diagrams in headers and footers were left out.")
        if next(part.iter(OLE_OBJECT, w("altChunk")), None) is not None:
            warnings.append(NOT_CONVERTED_WARNING)
        empty = {paragraph for paragraph in part.iter(w("p")) if not _own_text(paragraph).strip()
                 and next(paragraph.iter(math_tag("oMath"), w("sym"), w("noBreakHyphen"), w("fldChar"), w("ddList")), None) is None}
        finish(part)
        edges += [text for text in (_without_page_number(_own_text(paragraph)) for paragraph in part.iter(w("p"))
                                    if paragraph not in empty) if text.strip()]
    if edges:
        sections.append("## Headers and footers\n\n" + "\n".join(dict.fromkeys("- " + shown(t) for t in edges)))
        warnings.append("Word headers and footers are listed at the end.")
    comments = _part(archive, "word/comments.xml", damaged) if "word/comments.xml" in names else None
    if comments is not None:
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
        prepare(comments, "word/comments.xml")
        finish(comments)
        for comment in comments.iter(w("comment")):
            text = " ".join(t for t in map(_own_text, comment.iter(w("p"))) if t.strip())
            if not text.strip():
                continue
            anchor = anchors.get(comment.get(w("id")), "").strip()
            author = comment.get(w("author"))
            notes.append((f'On "{escape_inline_text(anchor)}" ' if anchor else "")
                         + (f"({escape_inline_text(author)})" if author else "") + ": " + shown(text))
        if notes:
            sections.append("## Comments\n\n" + "\n".join("- " + note.lstrip(": ") for note in notes))
            warnings.append("Word comments are listed at the end with the text they refer to.")
    if any((node.text or "").strip() for node in root.iter(w("delText"))):
        warnings.append("Tracked deletions were left out; the text is shown with all changes accepted.")
    return "\n\n".join(sections), tuple(warnings), fell_back


BOUND_PATH = re.compile(r"(?:/(?:[\w.-]+:)?[\w.-]+(?:\[[0-9]{1,6}\])?)+(?:/@(?:[\w.-]+:)?[\w.-]+)?(?:/text\(\))?")
CORE_PROPERTIES = "{6C3C8BC8-F283-45AE-878A-BAB7291924A1}"


def _fill_bound_controls(root, archive, names):
    """Word fills a content control from the custom XML it is bound to; the document itself may still hold the placeholder."""
    stores = None
    for binding in list(root.iter(w("dataBinding"))):
        properties, path = binding.getparent(), (binding.get(w("xpath")) or "").strip()
        content = properties.getparent().find(w("sdtContent"))
        placeholder = properties.find(w("showingPlcHdr"))
        if content is None or not BOUND_PATH.fullmatch(path) or properties.find(w("picture")) is not None or \
                placeholder is None and properties.find(w("text")) is None:
            continue
        if stores is None:  # the custom XML parts by their id
            stores = {CORE_PROPERTIES: "docProps/core.xml"} if "docProps/core.xml" in names else {}
            for name in names:
                if re.fullmatch(r"customXml/item\d+\.xml", name):
                    for _, kind, target, _ in _relations(archive, name, names, {}):
                        item = _part(archive, target, {}) if kind == "customXmlProps" and target in names else None
                        if item is not None:
                            stores[next((value for key, value in item.attrib.items() if key.endswith("itemID")), "").upper()] = name
        store = stores.get((binding.get(w("storeItemID")) or "").upper())
        if isinstance(store, str):
            store = stores[(binding.get(w("storeItemID")) or "").upper()] = _part(archive, store, {})
        if store is None:
            continue
        spaces = {prefix: first or second for prefix, first, second in re.findall(
            r"""xmlns:([\w.-]+)=(?:"([^"]+)"|'([^']+)')""", binding.get(w("prefixMappings")) or "")}
        try:
            found = store.xpath(path, namespaces=spaces)
        except etree.XPathError:  # a prefix without its address
            continue
        value = "" if not found else found[0] if isinstance(found[0], str) else "".join(found[0].itertext())
        if properties.find(w("date")) is not None:
            value = value.partition("T")[0]
        texts = list(content.iter(w("t")))
        if not value.strip() or "".join(value.split()) == "".join("".join(node.text or "" for node in texts).split()):
            continue
        entry = next((entry for entry in properties.iter(w("listItem")) if entry.get(w("value")) == value), None)
        value = value if entry is None else entry.get(w("displayText")) or value
        if not texts:
            place = next(content.iter(w("p")), content)
            place.append(_run(""))
            texts = [place[-1][0]]
        texts[0].text = value.strip()
        texts[0].set(XML_SPACE, "preserve")
        for node in texts[1:]:
            node.text = ""


def _show_references(root, relations, archive, names):
    """Parts that Word shows in place and mammoth passes over: form controls and the documents of a master document."""
    targets = {key: (target, inside) for key, _, target, inside in relations}
    for node in list(root.iter(w("hyperlink"), a("hlinkClick"), a("blip"), VML + "imagedata")):
        broken = [key for key, value in node.attrib.items() if key.startswith(f"{{{RELATION}}}") and value not in targets]
        for key in broken:
            del node.attrib[key]  # it leads nowhere, and mammoth would refuse the whole document
        run = next(node.iterancestors(w("r")), None) if broken and node.tag in {a("blip"), VML + "imagedata"} else None
        if run is not None and not any(key.startswith(f"{{{RELATION}}}") for key in node.attrib):
            run.addnext(_run("[Image unavailable in source]"))
            node.getparent().remove(node)
    for control in list(root.iter(w("control"))):
        target, inside = targets.get(control.get(f"{{{RELATION}}}id"), ("", False))
        part = _part(archive, target, {}) if inside and target in names else None
        words = {} if part is None else {node.get(ACTIVE_X + "name"): node.get(ACTIVE_X + "value") for node in part.iter(ACTIVE_X + "ocxPr")}
        label = " ".join((words.get("Caption") or words.get("Value") or control.get(w("name")) or "").split())
        holder = control.getparent()
        picture, control.tail = next(holder.iter(VML + "imagedata"), None), None
        holder.remove(control)
        if picture is not None:
            picture.getparent().set("alt", label)
        elif holder.getparent() is not None and holder.getparent().tag == w("r"):
            holder.addnext(_run(f"[Form control: {label or 'no name'}]")[0])
    for node in list(root.iter(w("subDoc"))):
        line = etree.Element(w("p"))
        line.append(_run(f"[Linked file: {linked_file_name(targets.get(node.get(f'{{{RELATION}}}id'), ('', False))[0])}]"))
        node.getparent().replace(node, line)


def analyze_docx(data, include_hidden=False, objects=None, images=None):
    """Return a rewritten DOCX package that exposes the Word structure mammoth drops."""
    data = _usual_names(data)
    with ZipFile(BytesIO(data)) as archive:
        names = set(archive.namelist())
        if "word/document.xml" not in names:
            return DocxStructure()
        damaged = {}
        parts = {name: _part(archive, name, damaged) for name in
                 ("word/document.xml", "word/footnotes.xml", "word/endnotes.xml", "word/styles.xml") if name in names}
        parts = {name: part for name, part in parts.items() if part is not None}
        root, style_root = parts.get("word/document.xml"), parts.get("word/styles.xml")
        if root is None or root.find(w("body")) is None:
            raise UnsupportedSource(DAMAGED_MESSAGE)
        for style in [] if style_root is None else list(style_root.iter(w("style"))):
            if style.get(w("type")) is None:  # optional in the standard, required by mammoth
                style.set(w("type"), "paragraph")
            if style.get(w("styleId")) is None:
                style.getparent().remove(style)  # nothing can refer to it
        styles = _Styles(style_root)
        lists = _part(archive, "word/numbering.xml", damaged) if "word/numbering.xml" in names else None
        _join_bodies(root)
        _drop_dangling_notes(parts)
        result = DocxStructure()
        result.appendix, warnings, fell_back = _side_parts(archive, names, root, styles, include_hidden, damaged, lists, result, images)

        hidden, linked = False, ()
        for name, part in parts.items():
            if name == "word/styles.xml":
                continue
            relations = _relations(archive, name, names, damaged)
            _resolve_alternates(part, relations)
            _fill_bound_controls(part, archive, names)
            hidden = _remove_hidden_text(part, styles, include_hidden) or hidden
            _describe_drawings(part)
            _show_references(part, relations, archive, names)
            _join_paragraphs(part, include_hidden)
            fell_back = _replace_equations(part, result) or fell_back
            _simplify_link_fields(part)
            linked += _name_linked_pictures(part, name, archive, names)
        items, shifts = _label_lists(root, ListNumbering(lists, styles), styles, result)
        for name, part in parts.items():
            if name in {"word/footnotes.xml", "word/endnotes.xml"}:  # notes stand in HTML, where the label is text
                _label_lists(part, ListNumbering(lists, styles), styles, result)
        contents = _shorten_contents(root, styles, result)
        for part in parts.values():
            _apply_character_styles(part, styles)
        _apply_bold_overrides(root)
        _mark_headings(root, items, styles)
        _mark_code(root, items, styles)
        _nest_lists(root, items, shifts, styles, result)
        _fill_alt_text(root, styles)
        unread = any([_place_graphics(part, name, archive, names, result, damaged) for name, part in parts.items() if name != "word/styles.xml"])
        if objects is not None:
            _place_objects({name: part for name, part in parts.items() if name != "word/styles.xml"}, items, archive, names, objects)
        for name, part in parts.items():
            _flatten_deep_tables(part)
            _unwrap_mammoth_gaps(part, styles, include_hidden)  # after caption detection, which reads SEQ field instructions
            if name != "word/styles.xml":
                _place_tabs(part, items, styles)
                _describe_old_pictures(part)

        output = BytesIO()
        with ZipFile(output, "w", ZIP_DEFLATED) as target:
            for info in archive.infolist():
                part = parts.get(info.filename, damaged.get(info.filename))
                if part is None and (info.filename in damaged or info.filename == "word/comments.xml"):  # listed already
                    continue
                try:
                    payload = archive.read(info.filename) if part is None else \
                        etree.tostring(part, xml_declaration=True, encoding="UTF-8", standalone=True)
                except DAMAGED_PART_ERRORS:
                    continue  # a damaged part, such as a theme; mammoth fails if it needs it
                target.writestr(info, payload)
        result.package = output.getvalue()
        if damaged:
            warnings += ("Parts of this Word file are damaged; text may be missing. Try a fresh copy.",)
        if fell_back:
            warnings += ("Some Word equations could not be converted to LaTeX; their plain text was kept.",)
        if contents:
            warnings += ("Page numbers in the table of contents were left out; entries link to their headings.",)
        if unread:
            warnings += ("Some charts or diagrams have no readable data and were left out.",)
        warnings += linked[:1]
        if hidden and not include_hidden:
            warnings += ("Hidden Word text was skipped.",)
        result.warnings = warnings
        return result


def restore_structure(markdown, structure):
    """Replace list and equation tokens with Markdown that keeps the source labels."""
    def equation(match, in_table=False):
        value = structure.math.get(match.group(), match.group())
        return value.replace("|", "\\vert ") if in_table else value

    markdown = "\n".join(TOKEN_PATTERN.sub(lambda match: equation(match, line.startswith("|")), line)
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
            while index < len(lines) and lines[index] and not start.match(lines[index]):
                block.append(lines[index] if lines[index].strip() else "")  # spaces alone are two line breaks in a row
                index += 1
            group.append((match.group(1), block))
            lookahead = index
            while lookahead < len(lines) and not lines[lookahead].strip():
                lookahead += 1
            if lookahead < len(lines) and start.match(lines[lookahead]):
                index = lookahead
            else:
                break
        stack, rendered = [], []  # the open items as (depth, column of their text)
        apart, expected = True, None  # whether a blank line has to follow, and the marker that would go on with the list
        for token, block in group:
            kind, label, depth, _ = structure.lists[token]
            if kind == "bullet" and not "".join(block).strip():
                continue  # an empty bullet
            while stack and stack[-1][0] >= depth + (kind == "inside"):
                stack.pop()
            column = stack[-1][1] if stack else 0
            native = kind == "ordered" and MARKDOWN_NUMBER_PATTERN.fullmatch(label)
            text = block[0] if native or kind != "ordered" else structure.label(token, block[0]) + block[0]
            if kind == "inside" or kind == "ordered" and not native and depth == 0:
                # A label that Markdown cannot count reads best as a paragraph, unless it lies in a list.
                body, width, plain = text, 0, True
            else:
                marker = label if native else "-"
                body, width, plain = f"{marker} {text}", len(marker) + 1, False
                if not column:
                    # Another kind of marker, or a number out of turn, starts a separate Markdown list.
                    apart = apart or marker != expected
                    expected = f"{int(label[:-1]) + 1}{label[-1]}" if native else "-"
            body = [body.rstrip() + "  " * (len(block) > 1 and body.endswith("  "))] + [" " * width + line.lstrip() for line in block[1:]]
            rendered.append(("" if not rendered else "\n\n" if plain or apart else "\n")
                            + "\n".join(" " * column + line if line.strip() else "" for line in body).rstrip())
            apart = plain
            if kind != "inside":
                stack.append((depth, column + width))
        output.append("".join(rendered))
    # Tokens inside tables or HTML blocks keep their label inline.
    return TOKEN_PATTERN.sub(lambda match: structure.label(match.group(), match.string[match.end():match.end() + 1]), "\n".join(output))
