"""The fields of Word: links, page numbers, and what Word draws by itself.

A field is a code such as `HYPERLINK "address"` between markers (w:fldChar "begin", "separate" and "end"); between the
last two stands the result that Word stored. Mammoth shows only such results and understands only links, so
docx_structure changes the fields before mammoth reads the file. legacy_word uses the patterns and texts for the same
fields.
"""
import re
from dataclasses import dataclass

from mammoth.docx.dingbats import dingbats

from .docx_xml import RELATIONSHIP, build_run, external_targets, is_hidden, replace_node, word_tag

LINK_FIELD_PATTERN = re.compile(r"\s*HYPERLINK\b(.*)", re.I | re.S)
# A link as simplify_link_fields leaves it, with nothing but the address.
SIMPLE_LINK_PATTERN = re.compile(r'\s*HYPERLINK "(.*)"\s*')
FIELD_ARGUMENT_PATTERN = re.compile(r'"([^"]*)"|([^\s"]+)')


@dataclass
class _OpenField:
    """A field whose end was not reached yet."""

    code: str = ""
    is_in_result: bool = False  # its code is complete, and its result follows
    has_result: bool = False
    is_page_number: bool = False  # it shows a page number, or stands in a field that does


# Links ------------------------------------------------------------------------------------------------------

def simplify_link_fields(root):
    """Reduce the code of each HYPERLINK field to its target; mammoth would copy switches such as \\o or \\t into it."""
    open_fields = []  # the code elements of each
    for node in root.iter(word_tag("fldChar"), word_tag("instrText")):
        if node.tag == word_tag("instrText"):
            if open_fields:
                open_fields[-1].append(node)
            continue
        kind = node.get(word_tag("fldCharType"))
        if kind == "begin":
            open_fields.append([])
        elif open_fields and kind in {"separate", "end"}:
            code_nodes = open_fields.pop() if kind == "end" else open_fields[-1]
            link = LINK_FIELD_PATTERN.match("".join(code.text or "" for code in code_nodes))
            if link:
                for code in code_nodes:
                    code.text = ""
                code_nodes[0].text = f" HYPERLINK {_link_target(link[1])} "


def _link_target(arguments):
    """The address and the anchor that the arguments of a HYPERLINK field name, without the other switches."""
    url, anchor, switch = "", "", ""
    for quoted, word in FIELD_ARGUMENT_PATTERN.findall(arguments):
        if word.startswith("\\"):
            switch = word.lower()
            continue
        if switch == "\\l":
            anchor = quoted or word
        elif switch not in {"\\o", "\\t"}:  # these have a screen tip and a window as their value
            url = url or quoted or word
        switch = ""
    if not url:
        return f'\\l "{anchor}"'
    return f'"{url}{"#" + anchor if anchor else ""}"'


def text_with_address(words, address):
    """The words of a link for a plain list, which has no links: its address follows, unless they name it."""
    short_address = re.sub(r"^(?:https?://(?:www\.)?|mailto:)|/$", "", address, flags=re.I).lower()
    is_web_or_mail = re.match("https?:|mailto:", address, re.I)
    if words.strip() and is_web_or_mail and short_address not in words.lower():
        return f"{words} ({address})"
    return words


def write_link_addresses(part, relationships):
    """Write the address after the words of each link, for the lists of headers, footers and comments."""
    address_by_id = external_targets(relationships)
    for link in part.iter(word_tag("hyperlink")):
        words = "".join(node.text or "" for node in link.iter(word_tag("t")))
        address = address_by_id.get(link.get(RELATIONSHIP + "id")) or ""
        link.append(build_run(text_with_address(words, address)[len(words):]))
    simplify_link_fields(part)
    open_fields = []  # (pieces of the code, pieces of the result)
    for node in list(part.iter(word_tag("fldChar"), word_tag("instrText"), word_tag("t"))):
        kind = node.get(word_tag("fldCharType"))
        if kind == "begin":
            open_fields.append(([], []))
        elif open_fields and kind == "end":
            code, words = map("".join, open_fields.pop())
            if open_fields:
                open_fields[-1][1].append(words)
            link = SIMPLE_LINK_PATTERN.fullmatch(code)
            run = node.getparent()
            if link and run.tag == word_tag("r"):
                run.addnext(build_run(text_with_address(words, link[1])[len(words):]))
        elif open_fields and node.tag != word_tag("fldChar"):
            code_pieces, result_pieces = open_fields[-1]
            (result_pieces if node.tag == word_tag("t") else code_pieces).append(node.text or "")


# Fields without a result ------------------------------------------------------------------------------------

GENERATED_FIELDS = {"EQ", "LISTNUM", "AUTONUM", "AUTONUMLGL", "AUTONUMOUT", "DISPLAYBARCODE", "MERGEBARCODE"}
# Two texts on top of each other, as Word writes the reading above Japanese or Chinese words.
RUBY_FIELD_PATTERN = re.compile(
    r"\s*EQ\b.*\\o\s*\\ad\s*\(\s*\\s\s*\\up\s*\d+\s*\((.*)\)\s*[,;](.*)\)\s*", re.I | re.S)


def generated_field_text(code):
    """What stands for a field that Word draws by itself; the reading above words follows them, as for w:ruby."""
    ruby = RUBY_FIELD_PATTERN.fullmatch(code[:300])  # a longer one is no reading, and the pattern would take long
    if ruby:
        reading, words = ruby.groups()
        return f"{words.strip()}({reading.strip()})"
    return f"[Field: {' '.join(code.split())}]"


def show_fields_without_result(root, include_hidden):
    """Write a text after each field for which the file stores no result; mammoth would show nothing."""
    open_fields = []
    result_tags = [word_tag(name) for name in ("t", "drawing", "pict", "object")]
    for node in list(root.iter(word_tag("fldChar"), word_tag("instrText"), *result_tags)):
        kind = node.get(word_tag("fldCharType"))
        if node.tag == word_tag("instrText"):
            if open_fields:
                open_fields[-1].code += node.text or ""
        elif node.tag != word_tag("fldChar"):
            if open_fields and open_fields[-1].is_in_result:
                open_fields[-1].has_result = True
        elif kind == "begin":
            open_fields.append(_OpenField())
        elif open_fields and kind == "separate":
            open_fields[-1].is_in_result = True
        elif open_fields and kind == "end":
            field = open_fields.pop()
            if not field.has_result:
                _show_field(node, field.code, include_hidden)
            elif open_fields and open_fields[-1].is_in_result:  # the field around it shows the same
                open_fields[-1].has_result = True


def _show_field(end, code, include_hidden):
    """Write what stands for a field after the run with its end marker."""
    text = _text_for_field(code)
    run = end.getparent()
    if not text or run.tag != word_tag("r"):
        return
    if not is_hidden(run.find(word_tag("rPr"))):
        run.addnext(build_run(text))
    elif include_hidden:
        run.addnext(build_run(f"[Hidden: {text}]"))


def _text_for_field(code):
    """What a reader of the document sees in place of a field, or an empty text when that is not known."""
    words = [quoted or word for quoted, word in FIELD_ARGUMENT_PATTERN.findall(code)]
    name = words[0].upper() if words else ""
    if name in GENERATED_FIELDS:
        return generated_field_text(code)
    if name in {"MACROBUTTON", "GOTOBUTTON"}:  # the words after the name of the macro are the button
        return (code.split(None, 2) + ["", ""])[2].strip()
    if name == "SYMBOL" and len(words) > 1 and re.fullmatch("[0-9]{1,5}", words[1]):
        font = words[words.index("\\f") + 1] if "\\f" in words[:-1] else ""
        return _symbol_field_text(int(words[1]), font)
    return ""


def _symbol_field_text(number, font):
    """The character that a SYMBOL field names by its number: in a symbol font, in Unicode or in Windows-1252."""
    is_font_code = number < 256 or 0xF000 <= number < 0xF100
    known_character = dingbats.get((font.title(), number & 0xFF)) if is_font_code else None
    if known_character:
        return chr(known_character)
    if not (32 <= number < 0xD800 or 0xF900 <= number < 0xFFFE):  # a control code, a surrogate or a private character
        return ""
    return bytes([number]).decode("cp1252", "ignore") if 127 < number < 160 else chr(number)


# Page numbers in headers and footers ------------------------------------------------------------------------

PAGE_MARK = "\ue000"  # stands for a page number until its line is written
PAGE_FIELD_PATTERN = re.compile(r"\s*(?:PAGE|NUMPAGES|SECTIONPAGES)\b", re.I)
# A page number with the words around it: "Page 1 of 9", "- 1 -", "hal. 1 dari 9".
PAGE_TEXT_PATTERN = re.compile(
    r"(?:\b(?:pages?|pp?|hal(?:aman)?|hlm|lembar|sheet|seite|p[áa]gina|стр(?:аница)?)\b[.:]?|第)?"
    rf"[\s\-–—(\[|]*{PAGE_MARK}"
    rf"(?:\s*(?:of|dari|von|de|из|/|-|\||{PAGE_MARK})\s*(?:{PAGE_MARK}|\d+))?[\s\-–—)\]页頁]*", re.I)


def mark_page_numbers(root):
    """Put PAGE_MARK where a header or footer shows a page number."""
    for node in list(root.iter(word_tag("fldSimple"))):
        if PAGE_FIELD_PATTERN.match(node.get(word_tag("instr")) or ""):
            replace_node(node, [build_run(PAGE_MARK)])
    open_fields = []
    for node in list(root.iter(word_tag("fldChar"), word_tag("instrText"), word_tag("t"), word_tag("pgNum"))):
        kind = node.get(word_tag("fldCharType"))
        if node.tag == word_tag("pgNum"):
            node.tag, node.text = word_tag("t"), PAGE_MARK
        elif node.tag == word_tag("instrText"):
            if open_fields:
                open_fields[-1].code += node.text or ""
        elif kind == "begin":
            stands_in_page_number = bool(open_fields) and open_fields[-1].is_page_number
            open_fields.append(_OpenField(is_page_number=stands_in_page_number))
        elif node.tag == word_tag("t"):
            if open_fields and open_fields[-1].is_page_number:
                node.text = ""
        elif open_fields:
            field = open_fields[-1]
            if not field.is_in_result and PAGE_FIELD_PATTERN.match(field.code):
                node.addprevious(build_run(PAGE_MARK)[0])
                field.is_page_number = True
            field.is_in_result = True
            if kind == "end":
                open_fields.pop()


def without_page_number(text):
    """A line of a header or footer without its page number; empty when it holds nothing else."""
    if PAGE_MARK not in text:
        return text
    text = PAGE_TEXT_PATTERN.sub(" ", text).strip(" \t|\u00b7\u2022-\u2013\u2014/,")
    return text if re.search(r"\w", text) else ""
