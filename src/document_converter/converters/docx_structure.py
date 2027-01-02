"""Prepares a Word file for mammoth, which makes HTML of it, and completes the Markdown that comes out.

analyze_docx rewrites the package in memory: what mammoth would drop or misread (list labels, equations, charts, text
boxes, hidden text...) becomes something that it passes on. List labels and equations become tokens, so that nothing on
the way escapes their characters; restore_structure puts the real ones into the finished Markdown. office_converter
calls both. The readers of other formats use the patterns and fonts that tell code, captions and section names.
"""
import posixpath
import re
import unicodedata
from collections import Counter
from copy import deepcopy
from dataclasses import dataclass, field
from io import BytesIO
from itertools import chain
from typing import NamedTuple
from uuid import uuid4
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree
from mammoth.docx.dingbats import dingbats

from ..core.models import UnsupportedSource
from ..core.markdown_escaping import escape_inline_text, escape_text
from ..embedded_media.converter import MIME_TYPES
from .docx_drawings import (describe_drawings, describe_old_pictures, fill_alt_text, name_linked_pictures,
                            picture_description, place_graphics, place_objects, resolve_drawing_versions)
from .docx_fields import (mark_page_numbers, show_fields_without_result, simplify_link_fields, without_page_number,
                          write_link_addresses)
from .docx_numbering import ListLabel, ListNumbering, label_lists, nest_lists, new_list_token
from .docx_xml import (ACTIVE_X, DAMAGED_PART_ERRORS, MODERN_CHART_TAG, OLE_OBJECT, RELATIONSHIP, TOKEN_PATTERN, VML,
                       XML_SPACE, Styles, WordFile, append_table_row, build_paragraph, build_run, chart_tag,
                       diagram_tag, drawing_tag, find_ancestor, get_value, is_hidden, is_on, math_tag, own_text,
                       own_text_nodes, paragraph_style_id, paragraph_text, read_part, read_relationships, replace_node,
                       run_style_id, text_nodes, to_integer, use_standard_part_names, word_path, word_tag)
from .embedded_files import NOT_CONVERTED_WARNING, linked_file_name
from .office_package import DAMAGED_MESSAGE

PAGE_NUMBER_PATTERN = re.compile(r"\d+|[ivxlc]+", re.I)
MARKDOWN_NUMBER_PATTERN = re.compile(r"(?:0|[1-9]\d{0,8})[.)]")  # "01." would lose its zero
# A line of the Markdown that starts with a list token.
LIST_LINE_PATTERN = re.compile(r"^(HDMLIST[0-9A-F]{32})(.*)$")

CODE_FONTS = {"consolas", "courier", "courier new", "lucida console", "menlo", "monaco", "cascadia code",
              "cascadia mono", "sf mono", "roboto mono", "ubuntu mono", "andale mono", "inconsolata",
              "source code pro", "fira code", "dejavu sans mono", "liberation mono", "jetbrains mono"}
COURIER_FONTS = {"courier", "courier new"}
# What only a line of code holds: an indent, a closing ";", "()", an operator, a comment sign, a prompt, a tag...
CODE_LINE_PATTERN = re.compile(r"^( {2,}|\t)\S|[;{}]\s*$|\(\)|^\s*[\w.]+\(.*\):?\s*$|[=!<>+-]=|[=-]>| = "
                               r"|^\s*(#|//|\$ |>>> |</?\w)")
# The names of styles for code, in lower case.
CODE_STYLE_PATTERN = re.compile(
    r"(source ?|inline ?|html ?|program ?)?(code|listing)( ?(block|snippet|text|listing|example|char))?"
    r"|(html )?preformatted( text)?( char)?|macro text|verbatim( char)?")

NUMERIC_LABEL_PATTERN = re.compile(r"\d+(?:\.\d+)*\.?")
# The name of a section in a law or a contract, such as "Pasal 1" or "Annex B".
SECTION_NAME_PATTERN = re.compile(
    r"(?:pasal|bab|bagian|lampiran|article|section|chapter|part|annex|appendix|schedule|exhibit) "
    r"(?:\d+[a-z]?|[ivxlc]+|[a-z])\.?|paragraf \d+|"
    r"bagian ke(?:satu|dua|tiga|empat|lima|enam|tujuh|delapan|sembilan|sepuluh|sebelas|\w+ belas)", re.I)
# "BAB I" and its title in one centred paragraph, with a line break between them.
SECTION_TITLE_PATTERN = re.compile(
    rf"(?=bab |bagian ke|paragraf |chapter )(?:{SECTION_NAME_PATTERN.pattern})"
    r"\s+(?!ayat|huruf)\S.{0,100}[^.,:;]", re.I)

# The styles that this module gives to headings and code, and how mammoth has to write them.
MAMMOTH_STYLE_MAP = "\n".join([f"p.HDMHeading{level} => h{level}:fresh" for level in range(1, 7)] + [
    "p.HDMCode => pre:separator('\\n')",
    "r.HDMCodeRun => code",
    "p[style-name='Quote'] => blockquote > p:fresh",
    "p[style-name='Intense Quote'] => blockquote > p:fresh",
])


@dataclass
class DocxStructure:
    """The rewritten package, and what the tokens in its text stand for."""

    package: bytes | None = None
    lists: dict = field(default_factory=dict)  # {token: ListLabel}
    math: dict = field(default_factory=dict)  # {token: Markdown of an equation}
    warnings: tuple = ()
    appendix: str = ""  # the Markdown of headers, footers and comments

    def label(self, token, after=""):
        """The visible text a token stands for, with a space where the text after it needs one."""
        if token not in self.lists:
            return self.math.get(token, "")
        kind, text, _, is_tight = self.lists[token]
        if kind != "ordered":
            return "• " if kind == "bullet" else ""
        # No Markdown block, link, code or HTML from a label.
        text = re.sub(r"^(?=[#>*+]|-.)", r"\\", escape_text(text, after))
        needs_no_space = not after.strip() or is_tight and re.match(r"[.,:;)\]\u2013\u2014\u3000-\u9fff]", after)
        return text if needs_no_space else text + " "


# Text of paragraphs -----------------------------------------------------------------------------------------

def _is_bold_run(run, paragraph_style, styles):
    """Whether a run is bold by itself, by its character style or by the style of its paragraph."""
    properties = run.find(word_tag("rPr"))
    if properties is not None:
        bold = properties.find(word_tag("b"))
        if bold is not None:
            return is_on(bold)
        character_style = run_style_id(properties)
        is_style_bold = styles.toggle(character_style, "b", "character") if character_style else None
        if is_style_bold is not None:
            return is_style_bold
    return bool(styles.toggle(paragraph_style, "b"))


def _is_fully_bold(paragraph, paragraph_style, styles):
    runs = [node.getparent() for node in text_nodes(paragraph) if (node.text or "").strip()]
    return bool(runs) and all(run.tag == word_tag("r") and _is_bold_run(run, paragraph_style, styles) for run in runs)


def _remove_bold(paragraph, styles):
    """Take the bold face from a heading, which is bold in Markdown anyway."""
    for run in paragraph.iter(word_tag("r")):
        properties = run.find(word_tag("rPr"))
        if properties is None:
            continue
        for node in properties.findall(word_tag("b")) + properties.findall(word_tag("bCs")):
            properties.remove(node)
        character_style = properties.find(word_tag("rStyle"))
        if character_style is not None and styles.toggle(get_value(character_style), "b", "character"):
            properties.remove(character_style)


SYMBOL_FONTS = {font for font, _ in dingbats}


def symbol_text(text, *fonts):
    """Unicode for the characters that a symbol font keeps in the private area; "Symbol" where the run names no font."""
    font_names = [re.sub("(?:mt|-Regular)$", "", font.title()) for font in fonts if font and not font.startswith("+")]
    symbol_fonts = [name for name in font_names if name in SYMBOL_FONTS]

    def to_unicode(match):
        code = ord(match[0])
        if font_names and not symbol_fonts:
            # An icon font keeps its own signs there; only the round bullet is the same in all others.
            return "\u2022" if code == 0xF0B7 else match[0]
        known_characters = (dingbats.get((font, code & 0xFF)) for font in (*symbol_fonts, "Symbol"))
        return chr(next(filter(None, known_characters), code))

    return re.sub("[\uf020-\uf0ff]", to_unicode, text)


def _symbol_character(symbol):
    """The character of a w:sym element, or None when only its font knows it."""
    code = symbol.get(word_tag("char")) or ""
    if not re.fullmatch("[0-9A-Fa-f]{1,4}", code) or int(code, 16) < 32:
        return None
    character, font = chr(int(code, 16)), symbol.get(word_tag("font")) or ""
    if font in SYMBOL_FONTS:
        in_private_area = chr(0xF000 + ord(character)) if ord(character) < 256 else character
        character = symbol_text(in_private_area, font)
    return None if unicodedata.category(character) in {"Co", "Cs", "Cn"} else character


# Headings ---------------------------------------------------------------------------------------------------

def _mark_headings(root, items, styles):
    """Give a heading style to the paragraphs that are headings without having one."""
    for paragraph in root.iter(word_tag("p")):
        if find_ancestor(paragraph, "tbl", "txbxContent", "footnote", "endnote") is not None:
            continue
        label = items[paragraph].label if paragraph in items else ""
        level = _heading_level(paragraph, label, styles)
        if level is not None:
            _set_paragraph_style(paragraph, f"HDMHeading{level}")
            _remove_bold(paragraph, styles)


def _heading_level(paragraph, label, styles):
    """The Markdown level of a heading that its outline level or its look shows; None for anything else."""
    properties = paragraph.find(word_tag("pPr"))
    style = paragraph_style_id(properties)
    style_name = styles.name(style)
    if re.fullmatch(r"heading [1-6]", style_name):
        return None  # mammoth knows the built-in headings
    text = paragraph_text(paragraph)
    if _is_section_heading(paragraph, properties, style, text, label, styles):
        return 2
    if not text:
        return None
    own_level = None if properties is None else properties.find(word_tag("outlineLvl"))
    outline_level = styles.outline_level(style) if own_level is None else to_integer(get_value(own_level), 9)
    if outline_level is not None and 0 <= outline_level <= 8:
        return min(outline_level + 1, 6)
    if len(text) > 120 or len(text.split()) > 12 or text.endswith((".", ":", ";", ",")):
        return None
    is_title = style_name == "title"
    if not is_title and not _is_fully_bold(paragraph, style, styles):
        return None
    return _level_of_emphasized_line(text, label, is_title)


def _is_section_heading(paragraph, properties, style, text, label, styles):
    """Whether a line is the name of a section, such as "Pasal 1", typed or as a label, and looks like a heading."""
    nodes = [node for node in paragraph.iter(word_tag("t"), word_tag("br"))
             if not TOKEN_PATTERN.fullmatch(node.text or "")]
    line = label + " " + "".join(" " if node.tag == word_tag("br") else node.text or "" for node in nodes)
    line = " ".join(line.split())
    is_name_alone = SECTION_NAME_PATTERN.fullmatch(line)
    if not is_name_alone and not SECTION_TITLE_PATTERN.fullmatch(line):
        return False
    alignment = None if properties is None else properties.find(word_tag("jc"))
    if get_value(alignment) == "center" or alignment is None and styles.is_centered(style):
        return True
    if not is_name_alone or text:
        return False
    # Nothing but a label, which looks like the mark at the end of its paragraph.
    mark_bold = None if properties is None else properties.find(word_path("rPr", "b"))
    return bool(styles.toggle(style, "b") if mark_bold is None else is_on(mark_bold))


def _level_of_emphasized_line(text, label, is_title):
    """The heading level of a short bold line or a title, by its label; None when it is only bold text."""
    if label and NUMERIC_LABEL_PATTERN.fullmatch(label):
        depth = len(label.rstrip(".").split("."))
        return min(depth + 1, 6) if depth > 1 or text.isupper() or is_title else None
    if SECTION_NAME_PATTERN.fullmatch(label or text):
        return 2
    if label:
        return None
    if is_title:
        return 1
    return 2 if text.isupper() and len(text.split()) <= 8 else None


def _set_paragraph_style(paragraph, style):
    _set_style(paragraph, "pPr", "pStyle", style)


def _set_style(node, properties_name, style_name, style):
    """Give a paragraph or a run another style."""
    properties = node.find(word_tag(properties_name))
    if properties is None:
        properties = etree.Element(word_tag(properties_name))
        node.insert(0, properties)
    style_node = properties.find(word_tag(style_name))
    if style_node is None:
        style_node = etree.Element(word_tag(style_name))
        properties.insert(0, style_node)
    style_node.set(word_tag("val"), style)


def _list_table_of_contents(root, styles, structure):
    """Make list items of a table of contents, without the page numbers, which mean nothing in Markdown.

    Returns whether there were such numbers.
    """
    had_page_numbers = False
    for paragraph in root.iter(word_tag("p")):
        properties = paragraph.find(word_tag("pPr"))
        style_name = "" if properties is None else styles.name(paragraph_style_id(properties))
        level = re.fullmatch(r"toc ([1-9])|table of figures", style_name)
        if not level or not paragraph_text(paragraph):
            continue
        nodes = [node for node in paragraph.iter(word_tag("tab"), word_tag("t"))
                 if node.getparent().tag == word_tag("r")]
        last_tab = max((index for index, node in enumerate(nodes) if node.tag == word_tag("tab")), default=None)
        if last_tab is not None:
            text_after_tab = "".join(node.text or "" for node in nodes[last_tab + 1:]).strip()
            if PAGE_NUMBER_PATTERN.fullmatch(text_after_tab):
                for node in nodes[last_tab:]:
                    node.getparent().remove(node)
                had_page_numbers = True
        token = new_list_token()
        structure.lists[token] = ListLabel("bullet", "", int(level[1] or 1) - 1)
        properties.addnext(build_run(token))
    return had_page_numbers


# Equations --------------------------------------------------------------------------------------------------

def _equation_to_latex(node):
    """The LaTeX of an m:oMath element."""
    from .omml_to_latex import equation_to_latex
    # The bundled converter expects elements of the standard library.
    element = ET.fromstring(etree.tostring(node))
    # A file may omit properties that are all default; the converter needs their elements.
    for name in ("f", "d", "nary", "acc", "bar", "groupChr", "rad", "limLow", "limUpp", "m", "eqArr", "func", "box",
                 "borderBox"):
        for owner in element.iter(math_tag(name)):
            if owner.find(math_tag(name + "Pr")) is None:
                owner.insert(0, ET.Element(math_tag(name + "Pr")))
    for properties in element.iter(math_tag("naryPr")):
        # The default n-ary operator is an integral (ECMA-376 22.1.2.20).
        if properties.find(math_tag("chr")) is None:
            ET.SubElement(properties, math_tag("chr"), {math_tag("val"): "∫"})
    return equation_to_latex(element).strip()


_LETTER_PATTERN = re.compile("[A-Za-z0-9]")


def _has_every_character(latex, text):
    """Whether the LaTeX of an equation lost nothing of its text."""
    from .omml_to_latex import SYMBOL_COMMANDS
    if Counter(_LETTER_PATTERN.findall(text)) - Counter(_LETTER_PATTERN.findall(latex)):
        return False
    signs = [char for char in set(text) if ord(char) > 127 and not char.isspace()]
    return all(char in latex or char == "\u2192"  # the arrow of a limit has another command
               or char in SYMBOL_COMMANDS and SYMBOL_COMMANDS[char].strip() in latex for char in signs)


def equation_markdown(node):
    """(Markdown, True) for an equation, or (its plain text, False) when LaTeX is not possible."""
    is_display = node.tag == math_tag("oMathPara")  # it stands on a line of its own
    node = deepcopy(node)
    # Accept the tracked changes, and take the equation out of controls and links.
    etree.strip_elements(node, *map(word_tag, ("del", "moveFrom", "sdtPr", "rPr")), with_tail=False)
    etree.strip_tags(node, *map(word_tag, ("ins", "moveTo", "sdt", "sdtContent", "smartTag", "customXml", "hyperlink",
                                           "fldSimple")))
    for part in list(node.iter(word_tag("r"), word_tag("t"), word_tag("sym"))):
        if part.tag == word_tag("sym"):
            part.text = _symbol_character(part) or ""
        part.tag = math_tag("r" if part.tag == word_tag("r") else "t")
    equations = node.findall(math_tag("oMath")) if is_display else [node]
    try:
        latex = " \\\\ ".join(filter(None, map(_equation_to_latex, equations)))
    except Exception:
        latex = ""
    text = "".join(node.itertext()).strip()
    if latex and _has_every_character(latex, text):
        latex = latex.replace("<", "\\lt ").replace("](", "]{}(")  # "a<b" could open an HTML tag, "[a](b)" be a link
        return f"$${latex}$$" if is_display else f"${latex}$", True
    plain_text = " ".join(text.replace("`", "'").split())
    return f"`{plain_text}`" if plain_text else "[Equation unavailable]", False


def _replace_equations(root, word_file):
    """Put a token in the place of each equation; the structure gets its Markdown."""
    for node in list(root.iter(math_tag("oMathPara"), math_tag("oMath"))):
        if node.getparent() is None:
            continue
        if node.tag == math_tag("oMath") and next(node.iterancestors(math_tag("oMathPara")), None) is not None:
            continue
        token = "HDMMATH" + uuid4().hex.upper()
        word_file.structure.math[token], is_latex = equation_markdown(node)
        if not is_latex:
            word_file.has_plain_equations = True
        run = build_run(token)
        parent = node.getparent()
        replacement = run[0] if parent.tag == word_tag("r") else run  # no run within a run
        replacement.tail = node.tail
        parent.replace(node, replacement)


# Character formats ------------------------------------------------------------------------------------------

def _apply_effects_of_character_styles(root, styles):
    """Raised, lowered and struck text that a character style makes; mammoth reads only the run itself."""
    note_marks = [word_tag(name) for name in ("footnoteReference", "endnoteReference", "footnoteRef", "endnoteRef",
                                              "annotationReference")]
    for run in root.iter(word_tag("r")):
        properties = run.find(word_tag("rPr"))
        if properties is None:
            continue
        for double_strike in properties.findall(word_tag("dstrike")):
            double_strike.tag = word_tag("strike")
        style = run_style_id(properties)
        if style is None or any(run.find(mark) is not None for mark in note_marks):
            continue
        for names in (("vertAlign",), ("strike", "dstrike")):
            if properties.find(word_tag(names[0])) is not None:
                continue
            effects = (entry.find(word_path("rPr", name))
                       for entry in styles.chain(style, "character") for name in names)
            effect = next((node for node in effects if node is not None), None)
            if effect is not None:
                properties.append(etree.Element(word_tag(names[0]), dict(effect.attrib)))


def _remove_overridden_bold_styles(root):
    """Take a bold character style such as Strong from runs with w:b="0", which are not bold; mammoth ignores the 0."""
    for run in root.iter(word_tag("r")):
        properties = run.find(word_tag("rPr"))
        if properties is None:
            continue
        bold, character_style = properties.find(word_tag("b")), properties.find(word_tag("rStyle"))
        if bold is not None and character_style is not None and not is_on(bold):
            properties.remove(character_style)


# Hidden text and joined paragraphs --------------------------------------------------------------------------

def _is_hidden_run(run, styles):
    """Whether Word hides a run: by its own properties, or else by the styles of its characters and its paragraph."""
    properties = run.find(word_tag("rPr"))
    hidden = is_hidden(properties)
    if hidden is not None:
        return hidden
    paragraph = find_ancestor(run, "p")
    paragraph_style = None if paragraph is None else get_value(paragraph.find(word_path("pPr", "pStyle")))
    character_style = run_style_id(properties)
    hidden_by_paragraph = bool(styles.toggle(paragraph_style, "vanish"))
    hidden_by_character = bool(character_style and styles.toggle(character_style, "vanish", "character"))
    return hidden_by_paragraph != hidden_by_character  # two styles that both hide the text show it again


def _remove_hidden_text(root, styles, include_hidden):
    """Drop hidden text, which Word never shows or prints, or mark it; True when there was some."""
    vanish_path = f".//{word_tag('vanish')}"
    if root.find(vanish_path) is None \
            and all(style.find(vanish_path) is None for style in styles.style_by_key.values()):
        return False
    other_tags = {word_tag("rPr"), word_tag("fldChar"), word_tag("instrText")}
    object_tags = {word_tag("drawing"), word_tag("pict"), word_tag("object")}
    found, closing_run = False, None
    for run in list(root.iter(word_tag("r"))):
        if not _is_hidden_run(run, styles):
            continue
        content = [node for node in run if node.tag not in other_tags]
        has_content = any((node.text or "").strip() if node.tag == word_tag("t") else node.tag in object_tags
                          for node in content)
        found = found or has_content
        if not include_hidden:
            for node in content:
                run.remove(node)
        elif has_content:
            if closing_run is None or run.getprevious() is not closing_run:
                run.addprevious(build_run("[Hidden: "))
                closing_run = build_run("]")
            run.addnext(closing_run)  # from behind the run before this one, when that was hidden too
    if found and not include_hidden:
        _remove_hidden_rows(root)
    return found


def _remove_hidden_rows(root):
    """Take out the table rows of which all text was hidden."""
    for row in list(root.iter(word_tag("tr"))):
        marks_hidden = [is_hidden(paragraph.find(word_path("pPr", "rPr"))) for paragraph in row.iter(word_tag("p"))]
        if all(marks_hidden) and not any((node.text or "").strip() for node in row.iter(word_tag("t"))):
            row.getparent().remove(row)


def _join_paragraphs(root, include_hidden):
    """Join a paragraph to the next one as Word shows it: its mark is deleted, moved or hidden, or it is a drop cap."""
    content_by_paragraph = {}  # what goes to the start of a later paragraph
    for paragraph in list(root.iter(word_tag("p"))):
        content = content_by_paragraph.pop(paragraph, [])
        properties = paragraph.find(word_tag("pPr"))
        mark = None if properties is None else properties.find(word_tag("rPr"))
        frame = None if properties is None else properties.find(word_tag("framePr"))
        deletions = [] if mark is None else mark.findall(word_tag("del")) + mark.findall(word_tag("moveFrom"))
        is_drop_cap = frame is not None and frame.get(word_tag("dropCap"), "none") != "none"
        is_mark_hidden = not include_hidden and is_hidden(mark) and mark.find(word_tag("specVanish")) is None
        if deletions or is_drop_cap or is_mark_hidden:
            following = paragraph.getnext()
            while following is not None and following.tag in {
                    word_tag("bookmarkStart"), word_tag("bookmarkEnd"), word_tag("proofErr")}:
                following = following.getnext()
            if following is not None and following.tag == word_tag("p"):
                content += [child for child in paragraph if child is not properties]
                content_by_paragraph[following] = content
                paragraph.getparent().remove(paragraph)
                continue
            for node in deletions:  # mammoth would wait for the next paragraph too
                mark.remove(node)
        if content:
            start = 0 if properties is None else 1
            paragraph[start:start] = content


def _drop_dangling_notes(parts):
    """Take out references to notes that are not there; mammoth stops at them."""
    for kind in ("footnote", "endnote"):
        notes_root = parts.get(f"word/{kind}s.xml")
        notes = {} if notes_root is None else {note.get(word_tag("id")): note
                                               for note in notes_root.iter(word_tag(kind))}
        written_notes = set()
        for name, part in parts.items():
            for reference in list(part.iter(word_tag(kind + "Reference"))):
                note = notes.get(reference.get(word_tag("id")))
                if note is not None and name == "word/document.xml":
                    continue
                if note is not None and part is not notes_root and note not in written_notes:
                    # An endnote in a footnote: mammoth would lose it.
                    written_notes.add(note)
                    text = " ".join(filter(None, map(paragraph_text, note.iter(word_tag("p")))))
                    if text:
                        reference.addprevious(build_run(f" [Note: {text}]")[0])
                reference.getparent().remove(reference)


def _join_bodies(root):
    """Some programs write several bodies; mammoth reads one."""
    first, *others = root.findall(word_tag("body"))
    for body in others:
        first.extend(list(body))
        root.remove(body)


# Code -------------------------------------------------------------------------------------------------------

class _ParagraphFonts(NamedTuple):
    """A paragraph with text, and the font of each of its runs."""

    paragraph: object
    style_name: str
    runs: list
    fonts: list
    is_monospaced: bool


def _mark_code(root, items, styles):
    """Give code the styles that mammoth turns into code blocks and inline code; its style or its font tells it."""
    paragraphs = _read_fonts(root, styles)
    monospaced_count = sum(entry.is_monospaced for entry in paragraphs)
    font_means_code = monospaced_count * 2 <= len(paragraphs)  # a document typed in Courier is not all code
    for block in _find_code_blocks(paragraphs, items, font_means_code):
        _mark_code_block(block)
    for entry in paragraphs:
        _mark_inline_code(entry, font_means_code, styles)


def _read_fonts(root, styles):
    """The _ParagraphFonts of all paragraphs with text."""
    paragraphs = []
    for paragraph in root.iter(word_tag("p")):
        runs = [run for run in paragraph.iter(word_tag("r"))
                if "".join(node.text or "" for node in run.findall(word_tag("t"))).strip()]
        if runs:
            style = paragraph_style_id(paragraph.find(word_tag("pPr")))
            inherited = styles.font(style)
            fonts = [_run_font(run, inherited, styles) for run in runs]
            is_monospaced = all(font in CODE_FONTS for font in fonts)
            paragraphs.append(_ParagraphFonts(paragraph, styles.name(style), runs, fonts, is_monospaced))
    return paragraphs


def _run_font(run, inherited, styles):
    """The font of a run in lower case: its own, that of its character style, or the inherited one."""
    properties = run.find(word_tag("rPr"))
    if properties is None:
        return inherited or ""
    fonts = properties.find(word_tag("rFonts"))
    own_font = None if fonts is None else fonts.get(word_tag("ascii"))
    return (own_font or styles.font(run_style_id(properties), "character") or inherited or "").lower()


def _find_code_blocks(paragraphs, items, font_means_code):
    """Lists of (paragraph, whether its look leaves a doubt) that follow each other, apart from empty lines."""
    blocks = []
    for paragraph, style_name, _, fonts, is_monospaced in paragraphs:
        if (paragraph in items or find_ancestor(paragraph, "tbl", "txbxContent") is not None
                or style_name.startswith(("heading", "title", "toc"))):
            continue
        is_preformatted = "preformatted" in style_name
        has_code_style = not is_preformatted and bool(CODE_STYLE_PATTERN.fullmatch(style_name))
        if not (has_code_style or is_preformatted or font_means_code and is_monospaced):
            continue
        # Courier and pasted web text are also used for prose.
        is_doubtful = not has_code_style and (is_preformatted or bool(COURIER_FONTS.intersection(fonts)))
        before = paragraph.getprevious()
        while before is not None and before.tag == word_tag("p") and not before.findall(f".//{word_tag('r')}/*"):
            before = before.getprevious()  # an empty line
        if blocks and before is blocks[-1][-1][0]:
            blocks[-1].append((paragraph, is_doubtful))
        else:
            blocks.append([(paragraph, is_doubtful)])
    return blocks


def _mark_code_block(block):
    """Give a block and the empty lines in it the style for code. A doubtful text itself has to look like code."""
    lines = [own_text(paragraph) for paragraph, _ in block]
    has_doubt = any(is_doubtful for _, is_doubtful in block)
    if has_doubt and not (max(map(len, lines)) <= 120 and any(map(CODE_LINE_PATTERN.search, lines))):
        return
    for index, (paragraph, _) in enumerate(block):
        _set_paragraph_style(paragraph, "HDMCode")
        if index == 0:
            continue
        before = paragraph.getprevious()
        while get_value(before.find(word_path("pPr", "pStyle"))) != "HDMCode":  # an empty line
            _set_paragraph_style(before, "HDMCode")
            before.append(build_run(" "))
            before = before.getprevious()


def _mark_inline_code(entry, font_means_code, styles):
    """Give the runs of a paragraph that are code the style for inline code, and nothing else."""
    for run, font in zip(entry.runs, entry.fonts):
        properties = run.find(word_tag("rPr"))
        has_code_style = CODE_STYLE_PATTERN.fullmatch(styles.name(run_style_id(properties), "character"))
        is_short_code = (font_means_code and not entry.is_monospaced and font in CODE_FONTS
                         and len(run.findtext(word_tag("t")) or "") <= 120)
        if has_code_style or is_short_code:
            for child in () if properties is None else list(properties):
                properties.remove(child)
            _set_style(run, "rPr", "rStyle", "HDMCodeRun")


# Tabs -------------------------------------------------------------------------------------------------------

class _TabbedLine(NamedTuple):
    """A line whose tabs part it into columns."""

    paragraph: object
    cells: list  # the runs of each column
    layout: tuple  # (number of columns, tab stops, style name); the same for all rows of a table


def _replace_tabs(root, items, styles):
    """Show tabs: lines with the same three or more columns become a table, any other tab a wide gap or a space."""
    tables = []  # lists of _TabbedLine
    for paragraph in list(root.iter(word_tag("p"))):
        has_tabs = any(node.getparent().tag == word_tag("r") for node in paragraph.iter(word_tag("tab")))
        style = get_value(paragraph.find(word_path("pPr", "pStyle")), "")
        if not has_tabs or style == "HDMCode":
            continue
        is_heading = styles.is_heading(style)
        can_be_row = not is_heading and paragraph not in items and find_ancestor(paragraph, "tbl") is None
        line = _read_tabbed_line(paragraph, styles) if can_be_row else None
        if line is not None:
            last_line = tables[-1][-1] if tables else None
            if last_line is not None and last_line.layout == line.layout \
                    and paragraph.getprevious() is last_line.paragraph:
                tables[-1].append(line)
            else:
                tables.append([line])
        _write_gaps(paragraph, is_heading)
    for lines in tables:
        if len(lines) < 2:
            continue
        table = etree.Element(word_tag("tbl"))
        for line in lines:
            append_table_row(table, line.cells)
        lines[0].paragraph.addprevious(table)
        for line in lines:
            table.getparent().remove(line.paragraph)


def _read_tabbed_line(paragraph, styles):
    """The _TabbedLine of a paragraph, or None when it does not look like a row of a table."""
    cells = _split_at_tabs(paragraph)
    if cells is None or len(cells) < 3:
        return None
    texts = ["".join(text for run in cell for text in run.itertext()).strip() for cell in cells]
    if any(len(text) > 60 or not re.search(r"\w", text) for text in texts):
        return None
    if re.fullmatch(r"\(?[\w.]{1,8}[.)]", texts[0]):  # a typed label: an item, not a row
        return None
    properties = paragraph.find(word_tag("pPr"))
    tab_stops = [] if properties is None else [(node.get(word_tag("val")), node.get(word_tag("pos")))
                                               for node in properties.iter(word_tag("tab"))]
    return _TabbedLine(paragraph, cells, (len(cells), tab_stops, styles.name(paragraph_style_id(properties))))


def _split_at_tabs(paragraph):
    """Copies of the runs in each column of a line, or None when it holds more than text and tabs."""
    cells = [[]]
    for child in paragraph:
        if child.tag in {word_tag("bookmarkStart"), word_tag("bookmarkEnd"), word_tag("proofErr"), word_tag("pPr")}:
            continue
        if child.tag != word_tag("r"):
            return None
        properties, copy = child.find(word_tag("rPr")), None
        for node in child:
            if node.tag == word_tag("tab"):
                if any("".join(run.itertext()).strip() for run in cells[-1]):  # two tabs in a row are one gap
                    cells.append([])
                copy = None
            elif node.tag == word_tag("t"):
                if copy is None:
                    copy = etree.Element(word_tag("r"))
                    if properties is not None:
                        copy.append(deepcopy(properties))
                    cells[-1].append(copy)
                copy.append(deepcopy(node))
            elif node.tag not in {word_tag("rPr"), word_tag("lastRenderedPageBreak")}:
                return None
    return cells


def _write_gaps(paragraph, is_heading):
    """Write an em space for each tab between two columns, and a space for any other."""
    nodes = own_text_nodes(paragraph)
    before = ""  # the text in the line before the tab
    for index, node in enumerate(nodes):
        if node.tag != word_tag("tab"):
            before = "" if node.tag == word_tag("br") else (before + (node.text or ""))[-200:]
            continue
        following = next((other for other in nodes[index + 1:index + 50]
                          if other.tag == word_tag("br") or (other.text or "").strip()), None)
        after = "" if following is None or following.tag == word_tag("br") else following.text.strip()
        # "1.", "a)", "Name:" and a bullet stand beside their text; words apart from words are columns.
        belongs_together = (is_heading or not before.strip()
                            or re.search(r"[^\w\s\"'\u201d%]$|^[\d.]+$", before.strip()) or after[:1] in ":;,.)")
        if not after:
            gap = ""
        elif belongs_together:
            gap = " "
        else:
            gap = "" if before.endswith("\u2003") else "\u2003"
        node.tag, node.text = word_tag("t"), gap
        node.set(XML_SPACE, "preserve")
        before += gap


# What mammoth drops -----------------------------------------------------------------------------------------

def _flatten_deep_tables(root):
    """Keep only the text of tables more than ten levels deep; mammoth would run out of stack."""
    depth_by_table = {}
    for table in root.iter(word_tag("tbl")):
        depth_by_table[table] = depth_by_table.get(find_ancestor(table, "tbl"), 0) + 1
    for table in [table for table, depth in depth_by_table.items() if depth == 11]:
        replace_node(table, [node for node in table.iter(word_tag("p"))
                             if find_ancestor(node, "p", "tbl").tag == word_tag("tbl")])


def _show_what_mammoth_drops(root, styles, include_hidden):
    """Write as plain text what mammoth would leave out: results of fields, dropdown choices, symbols, readings..."""
    for wrapper in list(root.iter(word_tag("fldSimple"), word_tag("bdo"), word_tag("dir"))):
        replace_node(wrapper, [child for child in wrapper if child.tag != word_tag("fldData")])
    show_fields_without_result(root, include_hidden)
    _translate_symbol_fonts(root, styles)
    for table in root.iter(word_tag("tbl")):
        _fill_skipped_columns(table)
        _move_bookmarks_into_cells(table)
    _show_ruby_readings(root)
    _show_dropdown_choices(root)
    for name, replacement in (("cr", "br"), ("ptab", "tab")):
        for node in root.iter(word_tag(name)):
            node.tag = word_tag(replacement)
    _keep_page_breaks_in_text(root)
    _show_special_characters(root)


def _translate_symbol_fonts(root, styles):
    """Write in Unicode what stands in the private area, where symbol fonts such as Wingdings have their signs."""
    for node in root.iter(word_tag("t")):
        if node.text and re.search("[\uf020-\uf0ff]", node.text):
            properties = node.getparent().find(word_tag("rPr"))
            fonts = None if properties is None else properties.find(word_tag("rFonts"))
            names = [] if fonts is None else list(filter(None, map(fonts.get, (word_tag("ascii"), word_tag("hAnsi")))))
            if not names:
                names = list(filter(None, [styles.font(run_style_id(properties), "character")]))
            node.text = symbol_text(node.text, *names)


def _move_bookmarks_into_cells(table):
    """Put a bookmark that stands between rows or cells into a cell next to it: mammoth would undo all merged cells."""
    for parent in (table, *table.iterfind(word_tag("tr"))):
        for bookmark in parent.findall(word_tag("bookmarkStart")):
            neighbours = chain(bookmark.itersiblings(), bookmark.itersiblings(preceding=True))
            paragraph = next((node for neighbour in neighbours for node in neighbour.iter(word_tag("p"))), None)
            if paragraph is not None:
                paragraph.insert(0 if paragraph.find(word_tag("pPr")) is None else 1, bookmark)


def _fill_skipped_columns(table):
    """Add empty cells to the rows that start in a later column than the others."""
    skipped = [(row, to_integer(get_value(row.find(word_path("trPr", "gridBefore")))))
               for row in table.findall(word_tag("tr"))]
    fewest = min((count for _, count in skipped), default=0)
    for row, count in skipped:
        first_cell, count = row.find(word_tag("tc")), min(count - fewest, 63)
        if first_cell is None or count < 1:
            continue
        space = row.find(word_path("trPr", "wBefore"))
        if space is not None and space.get(word_tag("type")) == "dxa" and to_integer(space.get(word_tag("w"))) < 400:
            # A few millimetres are an indent: the first cell takes them, and the columns still meet.
            _widen_cell(first_cell, count)
            continue
        for _ in range(count):
            empty_cell = etree.Element(word_tag("tc"))
            empty_cell.append(build_paragraph())
            first_cell.addprevious(empty_cell)


def _widen_cell(cell, count):
    """Let a cell span more columns."""
    properties = cell.find(word_tag("tcPr"))
    if properties is None:
        properties = etree.Element(word_tag("tcPr"))
        cell.insert(0, properties)
    span = properties.find(word_tag("gridSpan"))
    if span is None:
        span = etree.SubElement(properties, word_tag("gridSpan"), {word_tag("val"): "1"})
    span.set(word_tag("val"), str((to_integer(get_value(span)) or 1) + count))


def _show_ruby_readings(root):
    """Write the reading above Japanese or Chinese words in brackets after them."""
    for ruby in list(root.iter(word_tag("ruby"))):
        run, base, reading = ruby.getparent(), ruby.find(word_tag("rubyBase")), ruby.find(word_tag("rt"))
        if run is None or run.tag != word_tag("r") or base is None:
            continue
        text = "" if reading is None else "".join(node.text or "" for node in reading.iter(word_tag("t")))
        replace_node(run, list(base) + ([build_run(f"({text})")] if text else []))


def _show_dropdown_choices(root):
    """Write the chosen entry of each dropdown field."""
    for dropdown in list(root.iter(word_tag("ddList"))):
        entries = [get_value(entry, "") for entry in dropdown.findall(word_tag("listEntry"))]
        selected, default = dropdown.find(word_tag("result")), dropdown.find(word_tag("default"))
        index = to_integer(get_value(default if selected is None else selected))
        run = find_ancestor(dropdown, "r")
        if run is not None and 0 <= index < len(entries):
            run.addprevious(build_run(entries[index]))


def _keep_page_breaks_in_text(root):
    """Make line breaks of page and column breaks between words; mammoth drops them, and two words would become one."""
    for page_break in list(root.iter(word_tag("br"))):
        if page_break.get(word_tag("type")) not in {"page", "column"}:
            continue
        paragraph = find_ancestor(page_break, "p")
        nodes = [] if paragraph is None else own_text_nodes(paragraph)
        index = nodes.index(page_break) if page_break in nodes else 0
        if all(any((node.text or "").strip() for node in side) for side in (nodes[:index], nodes[index:])):
            del page_break.attrib[word_tag("type")]


def _show_special_characters(root):
    """Write non-breaking hyphens and symbols as text; an optional hyphen goes."""
    for node in list(root.iter(word_tag("softHyphen"), word_tag("noBreakHyphen"), word_tag("sym"))):
        character = None
        if node.tag == word_tag("noBreakHyphen"):
            character = "\u2011"
        elif node.tag == word_tag("sym"):
            character = _symbol_character(node)
        if character is not None:
            replace_node(node, [build_run(character)[0]])
            continue
        # Mammoth itself warns of an unknown symbol, but it stops at a code that is no number.
        has_code = re.fullmatch(r"[0-9A-Fa-f]{1,6}", node.get(word_tag("char")) or "")
        if node.tag == word_tag("softHyphen") or not has_code:
            node.getparent().remove(node)


# Headers, footers and comments ------------------------------------------------------------------------------

class _SideParts:
    """Lists headers, footers and comments, which stand outside of the main part, as Markdown for the end."""

    def __init__(self, word_file, images):
        self.word_file, self.images = word_file, images
        self.warnings = []
        self.known_pictures = {}  # {(part, description): Markdown}

    def to_markdown(self, document):
        """All sections; ``warnings`` is complete after it."""
        sections = [self._list_headers_and_footers(), self._list_comments(document)]
        if any((node.text or "").strip() for node in document.iter(word_tag("delText"))):
            self.warnings.append("Tracked deletions were left out; the text is shown with all changes accepted.")
        return "\n\n".join(filter(None, sections))

    def _list_headers_and_footers(self):
        """The section with the lines of all headers and footers, or an empty text."""
        names = [name for name in self.word_file.names if re.fullmatch(r"word/(header|footer)\d*\.xml", name)]
        texts = []
        for name in sorted(names, key=lambda name: ("footer" in name, name)):
            root = self.word_file.read(name)
            if root is not None:
                texts += self._read_header(root, name)
        if not texts:
            return ""
        self.warnings.append("Word headers and footers are listed at the end.")
        # The same header often stands in several parts.
        return "## Headers and footers\n\n" + "\n".join(dict.fromkeys("- " + self._escape(text) for text in texts))

    def _read_header(self, root, name):
        """The lines of a header or footer without page numbers."""
        self._prepare(root, name)
        mark_page_numbers(root)
        if next(root.iter(chart_tag("chart"), MODERN_CHART_TAG, diagram_tag("relIds")), None) is not None:
            self.warnings.append("Charts and diagrams in headers and footers were left out.")
        if next(root.iter(OLE_OBJECT, word_tag("altChunk")), None) is not None:
            self.warnings.append(NOT_CONVERTED_WARNING)
        # Without a text, nothing but a list label would be left of a paragraph.
        text_sources = (math_tag("oMath"), *map(word_tag, ("sym", "noBreakHyphen", "fldChar", "ddList")))
        empty_paragraphs = {paragraph for paragraph in root.iter(word_tag("p"))
                            if not own_text(paragraph).strip() and next(paragraph.iter(*text_sources), None) is None}
        self._write_labels(root)
        lines = [without_page_number(own_text(paragraph)) for paragraph in root.iter(word_tag("p"))
                 if paragraph not in empty_paragraphs]
        return [line for line in lines if line.strip()]

    def _list_comments(self, document):
        """The section with all comments, their authors and the text they refer to, or an empty text."""
        root = self.word_file.read("word/comments.xml")
        if root is None:
            return ""
        commented_texts = _find_commented_texts(document)
        self._prepare(root, "word/comments.xml")
        self._write_labels(root)
        notes = []
        for comment in root.iter(word_tag("comment")):
            text = " ".join(line for line in map(own_text, comment.iter(word_tag("p"))) if line.strip())
            if not text.strip():
                continue
            commented_text = commented_texts.get(comment.get(word_tag("id")), "").strip()
            author = comment.get(word_tag("author"))
            place = f'On "{escape_inline_text(commented_text)}" ' if commented_text else ""
            notes.append(place + (f"({escape_inline_text(author)})" if author else "") + ": " + self._escape(text))
        if not notes:
            return ""
        self.warnings.append("Word comments are listed at the end with the text they refer to.")
        return "## Comments\n\n" + "\n".join("- " + note.lstrip(": ") for note in notes)

    def _prepare(self, root, part_name):
        """Show what the text of a part does not say itself: pictures, links, check boxes, drawings."""
        word_file = self.word_file
        relationships = word_file.relationships(part_name)
        etree.strip_elements(root, word_tag("del"), word_tag("moveFrom"), with_tail=False)
        resolve_drawing_versions(root, relationships, as_list=True)
        describe_drawings(root)
        _remove_hidden_text(root, word_file.styles, word_file.include_hidden)
        self.warnings.extend(name_linked_pictures(root, part_name, word_file))
        if self.images is not None:
            self._place_pictures(root, relationships)
        write_link_addresses(root, relationships)
        for box in list(root.iter(word_tag("checkBox"))):
            checked, default = box.find(word_tag("checked")), box.find(word_tag("default"))
            state = default if checked is None else checked
            run = find_ancestor(box, "r")
            if run is not None:
                run.addnext(build_run("\u2610" if state is None or not is_on(state) else "\u2611"))

    def _place_pictures(self, root, relationships):
        """Put a logo with its description into the line that shows it."""
        targets = {entry.id: entry.target for entry in relationships if entry.is_internal}
        for picture in list(root.iter(drawing_tag("blip"), VML + "imagedata")):
            key = picture.get(RELATIONSHIP + "embed") or picture.get(RELATIONSHIP + "id")
            run = find_ancestor(picture, "r")
            if not key or run is None:
                continue
            target, description = targets.get(key, ""), picture_description(picture)
            if (target, description) not in self.known_pictures:
                self.known_pictures[target, description] = self._store_picture(target, description)
            run.append(build_run(self.known_pictures[target, description])[0])

    def _store_picture(self, target, description):
        """The Markdown of a picture."""
        extension = posixpath.splitext(target)[1].lower()
        mime_type = MIME_TYPES.get(extension, "image/x-" + extension[1:])
        try:
            return self.images.add(self.word_file.archive.read(target), mime_type, description or "Word document image")
        except (*DAMAGED_PART_ERRORS, KeyError):
            return "[Image unavailable in source]"

    def _write_labels(self, root):
        """Put in the labels of lists, the equations and the rest that a reader sees."""
        word_file = self.word_file
        _replace_equations(root, word_file)
        numbering = ListNumbering(word_file.numbering_root, word_file.styles)
        label_lists(root, numbering, word_file.styles, word_file.structure)
        _show_what_mammoth_drops(root, word_file.styles, word_file.include_hidden)

    def _escape(self, text):
        """A line as Markdown, with its tokens replaced."""
        label = self.word_file.structure.label
        return TOKEN_PATTERN.sub(lambda match: label(match[0], match.string[match.end():]), escape_inline_text(text))


def _find_commented_texts(document):
    """{comment id: the text it refers to}, cut after 500 characters: enough to find the place in the document."""
    texts, open_comments = {}, set()
    for node in document.iter(word_tag("commentRangeStart"), word_tag("commentRangeEnd"), word_tag("t")):
        if node.tag == word_tag("commentRangeStart"):
            open_comments.add(node.get(word_tag("id")))
        elif node.tag == word_tag("commentRangeEnd"):
            open_comments.discard(node.get(word_tag("id")))
        else:
            for key in list(open_comments):
                texts[key] = texts.get(key, "") + (node.text or "")
                if len(texts[key]) > 500:
                    texts[key] = texts[key][:500] + "…"
                    open_comments.discard(key)
    return texts


# Controls and references ------------------------------------------------------------------------------------

# The simple paths that Word writes, such as /ns0:root[1]/ns0:name[1].
BOUND_PATH_PATTERN = re.compile(r"(?:/(?:[\w.-]+:)?[\w.-]+(?:\[[0-9]{1,6}\])?)+"
                                r"(?:/@(?:[\w.-]+:)?[\w.-]+)?(?:/text\(\))?")
CORE_PROPERTIES_ID = "{6C3C8BC8-F283-45AE-878A-BAB7291924A1}"  # stands for the title, the author... of the file


class _CustomXml:
    """The XML parts that content controls take their text from, by their id."""

    def __init__(self, word_file):
        self.archive, self.roots = word_file.archive, {}
        names = word_file.names
        self.part_by_id = {CORE_PROPERTIES_ID: "docProps/core.xml"} if "docProps/core.xml" in names else {}
        for name in names:
            if not re.fullmatch(r"customXml/item\d+\.xml", name):
                continue
            for entry in read_relationships(self.archive, name, names, {}):
                is_properties = entry.kind == "customXmlProps" and entry.target in names
                properties = read_part(self.archive, entry.target, {}) if is_properties else None
                if properties is not None:
                    part_id = next((value for key, value in properties.attrib.items() if key.endswith("itemID")), "")
                    self.part_by_id[part_id.upper()] = name

    def find_text(self, binding):
        """What a w:dataBinding element points to, or an empty text."""
        part_id = (binding.get(word_tag("storeItemID")) or "").upper()
        if part_id not in self.roots:
            name = self.part_by_id.get(part_id)
            self.roots[part_id] = None if name is None else read_part(self.archive, name, {})
        root = self.roots[part_id]
        if root is None:
            return ""
        namespaces = {prefix: first or second for prefix, first, second in re.findall(
            r"""xmlns:([\w.-]+)=(?:"([^"]+)"|'([^']+)')""", binding.get(word_tag("prefixMappings")) or "")}
        try:
            found = root.xpath(_binding_path(binding), namespaces=namespaces)
        except etree.XPathError:  # a prefix without its address
            return ""
        if not found:
            return ""
        return found[0] if isinstance(found[0], str) else "".join(found[0].itertext())


def _binding_path(binding):
    return (binding.get(word_tag("xpath")) or "").strip()


def _fill_bound_controls(root, word_file):
    """Write into each content control the text of the custom XML it is bound to, as Word does when it opens the file.

    The document itself may still hold the placeholder.
    """
    custom_xml = None
    for binding in list(root.iter(word_tag("dataBinding"))):
        properties = binding.getparent()
        content = properties.getparent().find(word_tag("sdtContent"))
        is_text_control = (properties.find(word_tag("showingPlcHdr")) is not None
                           or properties.find(word_tag("text")) is not None)
        if (content is None or not BOUND_PATH_PATTERN.fullmatch(_binding_path(binding))
                or properties.find(word_tag("picture")) is not None or not is_text_control):
            continue
        if custom_xml is None:
            custom_xml = _CustomXml(word_file)
        text = custom_xml.find_text(binding)
        if properties.find(word_tag("date")) is not None:
            text = text.partition("T")[0]
        shown_text = "".join(node.text or "" for node in content.iter(word_tag("t")))
        if not text.strip() or "".join(text.split()) == "".join(shown_text.split()):
            continue
        for entry in properties.iter(word_tag("listItem")):  # a dropdown shows another text than it stores
            if entry.get(word_tag("value")) == text:
                text = entry.get(word_tag("displayText")) or text
                break
        _set_control_text(content, text.strip())


def _set_control_text(content, text):
    """Put a text in the place of all text in a content control."""
    nodes = list(content.iter(word_tag("t")))
    if not nodes:
        run = build_run("")
        next(content.iter(word_tag("p")), content).append(run)
        nodes = [run[0]]
    nodes[0].text = text
    nodes[0].set(XML_SPACE, "preserve")
    for node in nodes[1:]:
        node.text = ""


def _show_references(root, relationships, word_file):
    """Show what stands in other parts and mammoth passes over: form controls and the files of a master document."""
    relationship_by_id = {entry.id: entry for entry in relationships}
    _remove_broken_references(root, relationship_by_id)
    for control in list(root.iter(word_tag("control"))):
        _show_form_control(control, relationship_by_id, word_file)
    for node in list(root.iter(word_tag("subDoc"))):
        entry = relationship_by_id.get(node.get(RELATIONSHIP + "id"))
        file_name = linked_file_name("" if entry is None else entry.target)
        node.getparent().replace(node, build_paragraph(build_run(f"[Linked file: {file_name}]")))


def _remove_broken_references(root, relationship_by_id):
    """Take out the ids of links and pictures that lead nowhere; mammoth would refuse the whole document."""
    picture_tags = {drawing_tag("blip"), VML + "imagedata"}
    for node in list(root.iter(word_tag("hyperlink"), drawing_tag("hlinkClick"), *picture_tags)):
        broken = [key for key, value in node.attrib.items()
                  if key.startswith(RELATIONSHIP) and value not in relationship_by_id]
        for key in broken:
            del node.attrib[key]
        run = find_ancestor(node, "r") if broken and node.tag in picture_tags else None
        if run is not None and not any(key.startswith(RELATIONSHIP) for key in node.attrib):
            run.addnext(build_run("[Image unavailable in source]"))
            node.getparent().remove(node)


def _show_form_control(control, relationship_by_id, word_file):
    """Describe the picture of an ActiveX control by its caption, or write the caption when it has no picture."""
    entry = relationship_by_id.get(control.get(RELATIONSHIP + "id"))
    has_part = entry is not None and entry.is_internal and entry.target in word_file.names
    part = read_part(word_file.archive, entry.target, {}) if has_part else None
    properties = {} if part is None else {node.get(ACTIVE_X + "name"): node.get(ACTIVE_X + "value")
                                          for node in part.iter(ACTIVE_X + "ocxPr")}
    label = properties.get("Caption") or properties.get("Value") or control.get(word_tag("name")) or ""
    label = " ".join(label.split())
    holder = control.getparent()
    picture = next(holder.iter(VML + "imagedata"), None)
    control.tail = None
    holder.remove(control)
    if picture is not None:
        picture.getparent().set("alt", label)
    elif holder.getparent() is not None and holder.getparent().tag == word_tag("r"):
        holder.addnext(build_run(f"[Form control: {label or 'no name'}]")[0])


# The whole file ---------------------------------------------------------------------------------------------

def analyze_docx(data, include_hidden=False, objects=None, images=None):
    """Rewrite a Word file so that mammoth shows what it would drop; returns a DocxStructure.

    ``objects`` converts embedded files, and ``images`` takes the pictures of headers and footers. Without them
    embedded files keep their preview picture, and those pictures are left out.
    """
    data = use_standard_part_names(data)
    with ZipFile(BytesIO(data)) as archive:
        structure = DocxStructure()
        word_file = WordFile(archive, set(archive.namelist()), include_hidden, structure)
        if "word/document.xml" not in word_file.names:
            return structure
        parts, style_root = _read_main_parts(word_file)
        document = parts["word/document.xml"]
        word_file.styles = styles = Styles(style_root)
        word_file.numbering_root = word_file.read("word/numbering.xml")
        _join_bodies(document)
        _drop_dangling_notes(parts)
        side_parts = _SideParts(word_file, images)
        structure.appendix = side_parts.to_markdown(document)

        picture_warnings = ()
        for name, part in parts.items():
            picture_warnings += _resolve_content(part, name, word_file)
        items, indents = label_lists(document, ListNumbering(word_file.numbering_root, styles), styles, structure)
        for part in parts.values():
            if part is not document:  # notes stand in HTML, where the label is text
                label_lists(part, ListNumbering(word_file.numbering_root, styles), styles, structure)
        had_page_numbers = _list_table_of_contents(document, styles, structure)
        for part in parts.values():
            _apply_effects_of_character_styles(part, styles)
        _remove_overridden_bold_styles(document)
        _mark_headings(document, items, styles)
        _mark_code(document, items, styles)
        nest_lists(document, items, indents, styles, structure)
        fill_alt_text(document, styles)
        unread_graphics = [place_graphics(part, name, word_file) for name, part in parts.items()]
        if objects is not None:
            place_objects(parts, items, word_file, objects)
        for part in parts.values():
            _flatten_deep_tables(part)
            # After the search for captions, which reads the codes of the fields.
            _show_what_mammoth_drops(part, styles, include_hidden)
            _replace_tabs(part, items, styles)
            describe_old_pictures(part)

        changed_parts = {**word_file.damaged, **parts}
        if style_root is not None:
            changed_parts["word/styles.xml"] = style_root
        structure.package = _write_package(archive, changed_parts)
        structure.warnings = (*side_parts.warnings,
                              *_collect_warnings(word_file, had_page_numbers, any(unread_graphics), picture_warnings))
        return structure


def _read_main_parts(word_file):
    """({name: root element} of the main part and the notes, root element of the styles or None)"""
    names = ("word/document.xml", "word/footnotes.xml", "word/endnotes.xml")
    parts = {name: root for name in names if (root := word_file.read(name)) is not None}
    style_root = word_file.read("word/styles.xml")
    document = parts.get("word/document.xml")
    if document is None or document.find(word_tag("body")) is None:
        raise UnsupportedSource(DAMAGED_MESSAGE)
    for style in [] if style_root is None else list(style_root.iter(word_tag("style"))):
        if style.get(word_tag("type")) is None:  # optional in the standard, required by mammoth
            style.set(word_tag("type"), "paragraph")
        if style.get(word_tag("styleId")) is None:
            style.getparent().remove(style)  # nothing can refer to it
    return parts, style_root


def _resolve_content(root, part_name, word_file):
    """Rewrite one part so that only its final text is left: without hidden text and second versions of drawings,
    with filled controls, and with tokens for equations.

    Returns the warnings about linked pictures.
    """
    relationships = word_file.relationships(part_name)
    resolve_drawing_versions(root, relationships)
    _fill_bound_controls(root, word_file)
    if _remove_hidden_text(root, word_file.styles, word_file.include_hidden):
        word_file.has_hidden_text = True
    describe_drawings(root)
    _show_references(root, relationships, word_file)
    _join_paragraphs(root, word_file.include_hidden)
    _replace_equations(root, word_file)
    simplify_link_fields(root)
    return name_linked_pictures(root, part_name, word_file)


def _write_package(archive, changed_parts):
    """The bytes of the package with the changed parts; None stands for a part that cannot be read."""
    output = BytesIO()
    with ZipFile(output, "w", ZIP_DEFLATED) as target:
        for info in archive.infolist():
            root = changed_parts.get(info.filename)
            if root is not None:
                content = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            elif info.filename in changed_parts or info.filename == "word/comments.xml":  # comments are listed already
                continue
            else:
                try:
                    content = archive.read(info.filename)
                except DAMAGED_PART_ERRORS:
                    continue  # a damaged part, such as a theme; mammoth fails if it needs it
            target.writestr(info, content)
    return output.getvalue()


def _collect_warnings(word_file, had_page_numbers, has_unread_graphics, picture_warnings):
    """What the user has to know about the main part and the notes."""
    warnings = []
    if word_file.damaged:
        warnings.append("Parts of this Word file are damaged; text may be missing. Try a fresh copy.")
    if word_file.has_plain_equations:
        warnings.append("Some Word equations could not be converted to LaTeX; their plain text was kept.")
    if had_page_numbers:
        warnings.append("Page numbers in the table of contents were left out; entries link to their headings.")
    if has_unread_graphics:
        warnings.append("Some charts or diagrams have no readable data and were left out.")
    warnings += picture_warnings[:1]
    if word_file.has_hidden_text and not word_file.include_hidden:
        warnings.append("Hidden Word text was skipped.")
    return warnings


# Back into the Markdown -------------------------------------------------------------------------------------

def restore_structure(markdown, structure):
    """Put the list labels and equations into the finished Markdown, in the place of their tokens."""
    markdown = "\n".join(_restore_equations(line, structure) for line in markdown.split("\n"))
    if not structure.lists:
        return markdown
    lines, output = markdown.split("\n"), []
    index = 0
    while index < len(lines):
        if _match_list_line(lines[index], structure):
            items, index = _read_list(lines, index, structure)
            output.append(_write_list(items, structure))
        else:
            output.append(lines[index])
            index += 1
    # Tokens inside tables or HTML blocks keep their label inline.
    return TOKEN_PATTERN.sub(lambda match: structure.label(match[0], match.string[match.end():match.end() + 1]),
                             "\n".join(output))


def _restore_equations(line, structure):
    is_table_row = line.startswith("|")

    def equation(match):
        latex = structure.math.get(match[0], match[0])
        return latex.replace("|", "\\vert ") if is_table_row else latex

    return TOKEN_PATTERN.sub(equation, line)


def _match_list_line(line, structure):
    """The match of LIST_LINE_PATTERN for the first line of a list item, or None."""
    match = LIST_LINE_PATTERN.match(line)
    return match if match and match[1] in structure.lists else None


def _read_list(lines, index, structure):
    """([(token, lines of the item)] of the items that follow each other, index of the line after them)

    Only blank lines may stand between two items.
    """
    items = []
    while index < len(lines) and (match := _match_list_line(lines[index], structure)):
        item_lines = [match[2].lstrip()]
        index += 1
        while index < len(lines) and lines[index] and not LIST_LINE_PATTERN.match(lines[index]):
            item_lines.append(lines[index] if lines[index].strip() else "")  # spaces alone are two line breaks in a row
            index += 1
        items.append((match[1], item_lines))
        next_index = index
        while next_index < len(lines) and not lines[next_index].strip():
            next_index += 1
        if next_index == len(lines) or not LIST_LINE_PATTERN.match(lines[next_index]):
            break
        index = next_index
    return items, index


def _write_list(items, structure):
    """The Markdown of list items that follow each other."""
    pieces = []
    open_items = []  # (depth, column of its text) of the items that the next one may lie in
    is_separate = True  # a blank line has to stand before the next item
    next_marker = None  # the one that goes on with the list
    for token, lines in items:
        kind, label, depth, _ = structure.lists[token]
        if kind == "bullet" and not "".join(lines).strip():
            continue  # an empty bullet
        while open_items and open_items[-1][0] >= depth + (kind == "inside"):
            open_items.pop()
        column = open_items[-1][1] if open_items else 0
        is_countable = kind == "ordered" and MARKDOWN_NUMBER_PATTERN.fullmatch(label)
        first_line = lines[0]
        if kind == "ordered" and not is_countable:
            first_line = structure.label(token, first_line) + first_line
        # A label that Markdown cannot count reads best as a paragraph, unless it lies in a list.
        is_paragraph = kind == "inside" or kind == "ordered" and not is_countable and depth == 0
        width = 0
        if not is_paragraph:
            marker = label if is_countable else "-"
            first_line, width = f"{marker} {first_line}", len(marker) + 1
            if not column:
                # Another kind of marker, or a number out of turn, starts a separate Markdown list.
                is_separate = is_separate or marker != next_marker
                next_marker = f"{int(label[:-1]) + 1}{label[-1]}" if is_countable else "-"
        if pieces:
            pieces.append("\n\n" if is_paragraph or is_separate else "\n")
        pieces.append(_indent_item([first_line, *lines[1:]], column, width))
        is_separate = is_paragraph
        if kind != "inside":
            open_items.append((depth, column + width))
    return "".join(pieces)


def _indent_item(lines, column, width):
    """The lines of an item from a column on; all but the first stand behind the marker, which is ``width`` wide."""
    first_line, *others = lines
    has_line_break = bool(others) and first_line.endswith("  ")
    lines = [first_line.rstrip() + "  " * has_line_break] + [" " * width + line.lstrip() for line in others]
    return "\n".join(" " * column + line if line.strip() else "" for line in lines).rstrip()
