"""PDF characters and text: what has to be done with them before and after lines are read.

Characters are the dicts of pdfplumber. Their baselines, superscripts and word spaces are corrected first;
``resolve_private_marks`` finishes the Markdown of the whole document. Annotations, which live outside the
page text, become lists, and ``pdfium_page_text`` gives PDFium's own reading of a page.
"""
from contextlib import suppress
from functools import lru_cache
from html import unescape
import re
import statistics
import unicodedata
from urllib.parse import unquote

from .embedded_files import safe_file_name
from ..core.markdown_escaping import (
    description_without_path, escape_inline_text, escape_text, markdown_link, titled_bullet_lists,
)

# A word gap relative to the font size: pdfplumber's fixed 3 points glue LaTeX words together.
WORD_GAP_OPTIONS = {"x_tolerance_ratio": 0.15}
# Private marks carried through text extraction and resolved in resolve_private_marks(). Unicode
# noncharacters: a document has no legitimate use for them.
_LINE_END_HYPHEN = "\ufdd0"  # behind a hyphen that may only be there because the line ended
_SUPERSCRIPT_START, _SUPERSCRIPT_END = "\ufdd1", "\ufdd2"
_SUBSCRIPT_START, _SUBSCRIPT_END = "\ufdd3", "\ufdd4"
PRIVATE_MARKS_PATTERN = re.compile("[\ufdd0-\ufdd4]")
BULLET_CHARACTERS = "•∙▪◦●○■□◆◇❖❑❒▶▸⚫⬤‣⁃➢➤►✓✔\uf0b7\uf0a7\uf0d8\uf0fc\uf076\uf0a8"
MEANINGFUL_SYMBOLS = "✕✖✗✘☐☑☒☎✆✉☞→➔"  # signs that mean something in front of a line
# [n], (1) / 1. / 1) and a. / a); not initials ("A.") or abbreviations ("no.", "vol.").
LIST_MARKER_PATTERN = re.compile(r"^(?:\[\d+\]|[·\-–*]|\(?\d{1,2}[.)]|\(?[a-z][.)])\s")
CJK_PATTERN = re.compile("[\u3000-\u30ff\u3400-\u9fff\uf900-\ufaff\uff00-\uffef]")
_BOLD_FONT_PATTERN = re.compile(r"bold|black|heavy|demi|medi(?!um)|cmbx|sfbx|cmssbx|-\d-[6-9]00$", re.I)
# Old TeX text fonts name no Unicode for their ligatures; the slots are the same in all of them.
TEX_TEXT_FONT_PATTERN = re.compile(r"(?:^|\+)cm(?:r|bx|ti|sl|ss)[a-z]*\d", re.I)
TEX_LIGATURES = {"(cid:11)": "ff", "(cid:12)": "fi", "(cid:13)": "fl", "(cid:14)": "ffi", "(cid:15)": "ffl"}
_MONOSPACE_FONT_PATTERN = re.compile(r"courier|mono(?!type)|consol|cmtt|menlo|typewriter", re.I)


@lru_cache(maxsize=1024)
def font_style(name):
    """Whether this font is bold, and whether it is fixed-width."""
    return _BOLD_FONT_PATTERN.search(name) is not None, _MONOSPACE_FONT_PATTERN.search(name) is not None


def align_baselines(chars):
    """Give every upright character the same box around its baseline.

    A font's declared descent can be wildly off (TeX symbol fonts: a full line), which
    puts "∈" or "{" on the neighbouring line. The text matrix holds the true baseline;
    the per-font median keeps text rise, which the matrix leaves out.
    """
    chars_by_font: dict[str, list] = {}
    for char in chars:
        if char.get("upright", True) and char["matrix"][3] > 0 and char["size"] > 0:
            chars_by_font.setdefault(char["fontname"], []).append(char)
    for font_chars in chars_by_font.values():
        descent = statistics.median((char["y0"] - char["matrix"][5]) / char["size"] for char in font_chars)
        if abs(descent + 0.2) < 0.03 or abs(descent) > 2:
            continue
        for char in font_chars:
            shift = (descent + 0.2) * char["size"]
            for key in ("top", "bottom", "doctop"):
                char[key] += shift


def level_list_markers(chars):
    """Put each bullet or list number that is smaller than its text at the height of that text, in place.

    Slides set them smaller; with a top of its own, such a marker would stand on a line of its own.
    """
    inked = [char for char in chars if char["text"].strip() and char.get("upright", True)]
    start = 0  # of the characters drawn side by side in one size
    for index, (char, following) in enumerate(zip(inked, inked[1:])):
        gap = following["x0"] - char["x1"]
        if following["size"] == char["size"] and -0.3 * char["size"] < gap < 0.3 * char["size"]:
            continue
        marker, start = inked[start:index + 1], index + 1
        if (len(marker) <= 3 and -0.3 * char["size"] < gap < 4 * following["size"] and following["size"] > 1.1 * char["size"]
                and abs(following["matrix"][5] - char["matrix"][5]) < 0.3 * following["size"]
                and (marker[0]["text"] in BULLET_CHARACTERS
                     or LIST_MARKER_PATTERN.match("".join(part["text"] for part in marker) + " "))):
            for part in marker:
                part.update({key: following[key] for key in ("top", "bottom", "doctop")})


def repair_word_spaces(chars):
    """The characters with the word breaks their gaps show, where the file has none or misplaces them.

    Tightly set words lie closer than WORD_GAP_OPTIONS says, letterspaced ones wider apart, and in the text
    layer of a scan a space can stand behind the start of the next word.
    """
    repaired: list[dict] = []
    run: list[dict] = []  # characters drawn one after the other on a line, without a space
    for char in chars:
        previous = run[-1] if run else repaired[-1] if repaired else None
        is_on_same_line = (previous is not None and char.get("upright", True)
                           and abs(char["bottom"] - previous["bottom"]) < 0.1 * char["size"])
        if not char["text"].strip():
            repaired += _add_word_breaks(run)
            run = []
            repaired.append(char)
            continue
        # Without a gap in front of the next character the space belongs behind it, or nowhere.
        if (is_on_same_line and previous["text"] == " " and 0 < previous["x0"] - char["x0"] < 0.5 * char["size"]
                and len(repaired) > 1 and char["x0"] > repaired[-2]["x1"]):
            previous["x0"] = previous["x1"] = char["x0"]
        if not (run and is_on_same_line and char["size"] == previous["size"] > 0
                and -0.3 < (char["x0"] - previous["x1"]) / char["size"] < 0.5):
            repaired += _add_word_breaks(run)
            run = []
        run.append(char)
    repaired += _add_word_breaks(run)
    return repaired


def _add_word_breaks(run):
    """The characters of a run with a space in each gap that is clearly wider than the others.

    When all gaps are wide and equal the text is letterspaced: then the gaps are closed.
    """
    gaps = [(right["x0"] - left["x1"]) / left["size"] for left, right in zip(run, run[1:])]
    sorted_gaps = sorted(gaps)
    min_word_gap = None
    if len(run) > 12:
        widest_step, min_word_gap = max((wider - gap, wider) for gap, wider in zip(sorted_gaps, sorted_gaps[1:]))
        if (widest_step < 0.06 or not 0.08 <= min_word_gap < 0.15
                or 2 * sum(gap >= min_word_gap for gap in gaps) > len(gaps)):
            min_word_gap = None
    is_letterspaced = (len(run) > 3 and sorted_gaps[0] > 0.15 and sorted_gaps[-1] - sorted_gaps[0] < 0.06
                       and all(char["text"].isalpha() for char in run))
    if is_letterspaced:
        for left, right in zip(run, run[1:]):
            left["x1"] = right["x0"]
    if min_word_gap is None:
        return run
    repaired = []
    for gap, char in zip([0, *gaps], run):
        if gap >= min_word_gap:
            previous = repaired[-1]
            repaired.append({**previous, "text": " ", "x0": previous["x1"], "x1": char["x0"]})
        repaired.append(char)
    return repaired


def mark_superscripts(chars):
    """Mark raised and lowered small characters and put them on their base line.

    Without this "10²⁰" reads as 1020, and a subscript becomes a line of its own.
    """
    base_by_index: dict[int, dict] = {}  # {index of a small character: the character that it belongs to}
    index = 0
    while index < len(chars):
        char = chars[index]
        start, index = index, index + 1
        if not char["text"].strip() or not char.get("upright", True):
            continue
        previous = chars[start - 1] if start else None
        base = base_by_index.get(start - 1, previous)
        # A much smaller character follows a drop cap; it is not raised.
        if not (base is not None and base["text"].strip() and 0.3 * base["size"] < char["size"] < 0.8 * base["size"]
                and -0.3 * base["size"] < char["x0"] - previous["x1"] < 0.3 * base["size"]
                and char["top"] < base["bottom"] and char["bottom"] > base["top"]):
            base = None
        end = start
        while (index < len(chars) and abs(chars[index]["size"] - char["size"]) < 0.1 * char["size"]
               and abs(chars[index]["bottom"] - char["bottom"]) < 0.2 * char["size"]
               and -char["size"] < chars[index]["x0"] - chars[index - 1]["x1"] < 0.5 * char["size"]):
            if chars[index]["text"].strip():
                end = index
            index += 1
        if base is None and index < len(chars):  # a note mark in front of its text
            following = chars[index]
            if (0.3 * following["size"] < char["size"] < 0.8 * following["size"] and following["text"].strip()
                    and -0.1 * char["size"] < following["x0"] - chars[end]["x1"] < 0.3 * following["size"]
                    and char["bottom"] < following["bottom"] - 0.2 * following["size"]
                    and char["bottom"] > following["top"]):
                base = following
        if base is None or end - start > 15:
            continue
        if char["bottom"] < base["bottom"] - 0.2 * base["size"]:
            start_mark, end_mark = _SUPERSCRIPT_START, _SUPERSCRIPT_END
        elif char["bottom"] > base["bottom"] - 0.03 * base["size"] and char["top"] > base["top"] + 0.25 * base["size"]:
            start_mark, end_mark = _SUBSCRIPT_START, _SUBSCRIPT_END
        else:  # small capitals on the same baseline
            start_mark = end_mark = ""
        for marked_index in range(start, end + 1):
            base_by_index[marked_index] = base
            for key in ("top", "bottom", "doctop"):
                chars[marked_index][key] = base[key]
        chars[start]["text"] = start_mark + chars[start]["text"]
        chars[end]["text"] += end_mark


def escape_page_text(text):
    """Page text that must not turn into tags, links or (invisible) link definitions."""
    return escape_text(text)


def resolve_private_marks(markdown):
    """Turn the private marks of a whole document into tags, and decide which line-end hyphens stay.

    A hyphen that a line break put inside a word is dropped, the one of a compound is kept: the other
    words of the document tell which of them it is.
    """
    broken_word_pattern = re.compile(rf"([^\W\d_]*)-{_LINE_END_HYPHEN}([^\W\d_]*)")
    # Without the placeholders of the pages: random hexadecimal holds words such as "deed".
    other_text = re.sub(r"HYBRIDPAGE\w+", "", broken_word_pattern.sub(" ", markdown)).lower()
    words = set(re.findall(r"[^\W\d_]+", other_text))
    compounds = set(re.findall(r"(?<![^\W\d_])[^\W\d_]+-[^\W\d_]+", other_text))

    def join_halves(match):
        left, right = match.groups()
        first, second = left.lower(), right.lower()
        # "masing-masing", "perundang-undangan": the second part repeats the first.
        is_repetition = first == second or any(
            first.endswith(second[:size]) for size in range(4, min(len(second), 30) + 1))
        is_compound = (is_repetition or right[:1].isupper() or f"{first}-{second}" in compounds
                       or (first in words and second in words))
        if not left or not right or first + second not in words and is_compound:
            return left + "-" + right
        return left + right

    markdown = broken_word_pattern.sub(join_halves, markdown)
    # Where the marks keep "<" from "img" they stay: the text was escaped as it stands.
    markdown = re.sub(rf"(?<![<\]\\&~])(?:{_SUPERSCRIPT_END}{_SUPERSCRIPT_START}|{_SUBSCRIPT_END}{_SUBSCRIPT_START})",
                      "", markdown)
    for mark, tag in ((_SUPERSCRIPT_START, "<sup>"), (_SUPERSCRIPT_END, "</sup>"),
                      (_SUBSCRIPT_START, "<sub>"), (_SUBSCRIPT_END, "</sub>")):
        markdown = markdown.replace(mark, tag)
    return PRIVATE_MARKS_PATTERN.sub("\ufffd", markdown)  # the document's own


def join_lines(left, right):
    """Join two lines of one paragraph; a line-end hyphen is judged later in resolve_private_marks()."""
    if re.search(r"\w-$", left) and right[:1].isalnum():
        return left + _LINE_END_HYPHEN + right
    if left and right and CJK_PATTERN.match(left[-1]) and CJK_PATTERN.match(right[0]):
        return left + right
    return left + " " + right


def decode_pdf_string(value):
    """The text of a PDF string. UTF-8 came with PDF 2.0, and careless programs wrote it long before."""
    from pdfminer.utils import decode_text

    if value.startswith(b"\xff\xfe"):
        return value.decode("utf-16", "ignore")
    if not value.isascii():
        with suppress(UnicodeDecodeError):
            return value.decode("utf-8-sig")
    return decode_text(value)


def reduce_annotations(page):
    """Keep only the annotation keys this converter reads, and return the annotations as pdfplumber reads them then.

    pdfplumber resolves annotations recursively and fails the whole page on tagged
    PDFs whose annotations point back into the structure tree. Comments that no reader shows and
    films or sounds are noted on the page, as ``hidden_comment`` and ``media``.
    """
    from pdfminer.pdftypes import resolve1
    from pdfminer.psparser import LIT

    reduced = []
    for annot in resolve1(page.page_obj.annots) or []:
        annot = resolve1(annot)
        if not isinstance(annot, dict):
            continue
        flags, kind = resolve1(annot.get("F")), getattr(resolve1(annot.get("Subtype")), "name", "")
        content = resolve1(annot.get("V" if kind == "Widget" else "Contents"))
        is_hidden = isinstance(flags, int) and flags & 2
        # An answer to a comment (IRT) has that flag too, but stands in the list of comments.
        if (is_hidden and kind not in ("Popup", "Link") and "IRT" not in annot
                and getattr(content, "name", content) not in (None, b"", "Off")):
            page.hidden_comment = True
        if kind in ("Movie", "Screen", "RichMedia", "Sound", "3D"):
            page.media = True
        kept_keys = ("Rect", "Subtype", "T", "TU", "V", "Contents", "RC", "QuadPoints")
        kept = {key: annot[key] for key in kept_keys if key in annot}
        kept["Parent"] = annot  # its other values, such as a long list of choices that many fields share
        action = resolve1(annot.get("A"))
        if isinstance(action, dict) and "URI" in action:
            kept["A"] = {"URI": action["URI"]}
        file = resolve1(annot.get("FS"))
        if kind == "Link" and isinstance(action, dict) and "F" in action:  # a place in another file, or a program
            file = resolve1(action["F"])
            file = {"F": file} if isinstance(file, bytes) else file
        if isinstance(file, dict):  # whether it has content ("EF"), not the content itself
            kept["FS"] = {key: file[key] for key in ("UF", "F") if key in file} | {"EF": "EF" in file}
        reduced.append({**kept, "Type": LIT("Annot")})  # pdfplumber leaves /Parent of an Annot alone
    page.page_obj.annots = reduced
    return page.annots


def _read_value(value):
    """The text of a value of a PDF on one line; "" for lists, dictionaries and missing values."""
    from pdfminer.pdftypes import PDFStream, resolve1
    from pdfminer.psparser import PSLiteral

    value = resolve1(value)
    if isinstance(value, PSLiteral):
        value = value.name
    elif isinstance(value, PDFStream):
        value = decode_pdf_string(value.get_data())
    elif isinstance(value, bytes):
        value = decode_pdf_string(value)
    elif not isinstance(value, (str, int, float)):
        value = ""
    return " ".join(str(value).split())


def _find_inherited_value(field, key):
    """A value of a form field, or of the field that it is a part of."""
    from pdfminer.pdftypes import resolve1

    for _ in range(20):
        if not isinstance(field, dict) or key in field:
            break
        field = resolve1(field.get("Parent"))
    return resolve1(field.get(key)) if isinstance(field, dict) else None


def _describe_field_value(value, choices):
    """What a reader sees of the value of a form field: a signature, or texts for which ``choices`` can hold others."""
    from pdfminer.pdftypes import resolve1

    is_signature = isinstance(value, dict)
    if is_signature:
        date = re.match(r"D:(\d{4})(\d\d)(\d\d)", _read_value(value.get("M")))
        name = _read_value(value.get("Name"))
        signed = f"signed by {name}" if name else "signed"
        return ", ".join(filter(None, (signed, _read_value(value.get("Reason")), date and "-".join(date.groups()))))
    texts = [_read_value(part) for part in (value if isinstance(value, list) else [value])]
    shown_by_text = {}
    for index, choice in enumerate(choices if any(texts) and isinstance(choices, list) else ()):
        choice = resolve1(choice)
        if isinstance(choice, list) and len(choice) == 2:
            exported, shown = choice
            shown_by_text[_read_value(exported)] = _read_value(shown)
        else:  # buttons name their choice by its index
            shown = _read_value(choice)
            shown_by_text[str(index)] = shown
            shown_by_text.setdefault(shown, shown)
    return ", ".join(shown_by_text.get(text, text) for text in texts if text)


def _find_inside(items, boxes):
    """The words or characters whose centre lies in one of these boxes (x0, top, x1, bottom)."""
    return [item for item in items
            if any(x0 <= (item["x0"] + item["x1"]) / 2 <= x1 and top <= (item["top"] + item["bottom"]) / 2 <= bottom
                   for x0, top, x1, bottom in boxes)]


class _PageText:
    """The text that a page shows below its annotations; its words are only looked for when one needs them."""

    def __init__(self, page):
        self.page = page
        self.words = None
        self.sideways_chars = []

    def read(self, boxes):
        """The words in these boxes, else the sideways text in them."""
        from .pdf_regions import read_rotated_text
        from .pdf_words import text_words

        page = self.page
        if self.words is None:
            self.words = [word for word in text_words(page.chars) if word["upright"]]
            self.sideways_chars = [char for char in page.chars if not char.get("upright", True)]
        text = " ".join(word["text"] for word in _find_inside(self.words, boxes))
        if not text and self.sideways_chars:
            text = " ".join(read_rotated_text(_find_inside(self.sideways_chars, boxes), page.width, page.height))
        return text


def _find_struck_boxes(data, page_height, max_count):
    """The boxes of the lines that an annotation strikes out, at most ``max_count``."""
    from pdfminer.pdftypes import resolve1

    numbers = resolve1(data.get("QuadPoints"))
    numbers = [number for number in map(resolve1, numbers if isinstance(numbers, list) else ())
               if isinstance(number, (int, float))]
    # Four corners for each line.
    quads = [numbers[start:start + 8] for start in range(0, len(numbers) - 7, 8)][:max_count]
    return [(min(quad[::2]), page_height - max(quad[1::2]), max(quad[::2]), page_height - min(quad[1::2]))
            for quad in quads]


def _find_file_name(uri, file):
    """The name of the file that an annotation links to or holds, without its folder; "" when it has none."""
    name = _read_value(file.get("UF") or file.get("F")) if isinstance(file, dict) else ""
    is_local_path = uri and description_without_path(str(uri)) != str(uri)
    if is_local_path:
        name = unquote(str(uri))
    return re.sub(r"(\.\w{2,5})#.*", r"\1", re.split(r"[\\/]", name)[-1])  # "a.ppt#264,9,Slide 9"


def _describe_attached_file(data, file, name):
    """The note for a file that is attached at a place on the page."""
    description = description_without_path(_read_value(data.get("Contents")))
    has_content = isinstance(file, dict) and file.get("EF")  # then it is at the end of the result
    note = "Attached file: " if has_content else "Attached file, not converted: "
    note += escape_inline_text(safe_file_name(name) or "unnamed")
    return note if description in {"", name} else f"{note} ({escape_inline_text(description)})"


def annotations_to_markdown(annots, page):
    """List links, filled form fields and comments; they live outside the page text."""
    from pdfminer.pdftypes import resolve1

    page_text = _PageText(page)
    page_letters = "".join("".join(char["text"] for char in page.chars).split())
    remaining_struck_boxes = 2000
    shown_values = {}  # {ids of value and choices: (both, what a reader sees)}: many fields can share one long list
    links, fields, notes = [], [], []
    for annot in annots:
        data = resolve1(annot.get("data")) or {}
        if not isinstance(data, dict):
            continue
        kind = _read_value(data.get("Subtype"))
        x0, top, x1, bottom = box = annot["x0"], annot["top"], annot["x1"], annot["bottom"]
        uri = annot.get("uri")
        file = resolve1(data.get("FS"))
        file_name = _find_file_name(uri, file)
        struck_text = ""
        if kind == "StrikeOut":
            boxes = _find_struck_boxes(data, page.height, remaining_struck_boxes)
            remaining_struck_boxes -= len(boxes)
            struck_text = page_text.read(boxes or [box])
        elif uri and markdown_link("", str(uri)):
            links.append(markdown_link(page_text.read([box]), str(uri)))
        elif kind == "Link" and file_name:
            anchor = page_text.read([box])
            links.append(escape_inline_text((anchor + " " if anchor else "") + f"[Linked file: {file_name}]"))

        if kind == "Widget":
            value, choices = _find_inherited_value(data, "V"), _find_inherited_value(data, "Opt")
            ids = id(value), id(choices)
            if ids not in shown_values:  # with both objects, so that no other one gets the same id
                shown_values[ids] = value, choices, _describe_field_value(value, choices)
            shown_value = shown_values[ids][2]
            if shown_value and shown_value != "Off":
                drawn_chars = _find_inside(page.chars, [(x0 - 1, top - 1, x1 + 1, bottom + 1)])
                is_drawn = len("".join("".join(char["text"] for char in drawn_chars).split())) >= 2
                if not is_drawn:  # else the page text has the value
                    name = _read_value(_find_inherited_value(data, "TU") or _find_inherited_value(data, "T")) or "Field"
                    fields.append(f"{escape_inline_text(name)}: {escape_inline_text(shown_value)}")
        elif kind == "FileAttachment":
            notes.append(_describe_attached_file(data, file, file_name))
        elif kind not in {"Popup", "Link"}:
            author = _read_value(data.get("T"))
            rich_text = re.sub("<[^<>]*>", " ", _read_value(data.get("RC")))
            comment = _read_value(data.get("Contents")) or " ".join(unescape(rich_text).split())
            letters = "".join(comment.split())
            if kind == "FreeText" and letters in page_letters and letters in "".join(
                    char["text"] for char in _find_inside(page.chars, [box])).replace(" ", ""):
                continue  # the page shows this text itself
            comment = "; ".join(filter(None, (struck_text and f"struck out: {struck_text}", comment)))
            if comment:
                notes.append((escape_inline_text(author) + ": " if author else "") + escape_inline_text(comment))
    return titled_bullet_lists((("Links", links), ("Form fields", fields), ("Comments", notes)))


WORD_PATTERN = re.compile(r"[^\W_]{3,}")
_RIGHT_TO_LEFT_PATTERN = re.compile("[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc]")
_PRESENTATION_FORMS_PATTERN = re.compile("[\ufb00-\ufdff\ufe70-\ufefe]+")
_LEFT_TO_RIGHT_PATTERN = re.compile(r"[0-9A-Za-z](?:[0-9A-Za-z.,:%/-]*[0-9A-Za-z])?")


def to_logical_order(text):
    """The text in reading order: pdfminer returns right-to-left lines as they look, often as presentation forms."""
    letters = [char for char in text if char.isalpha()]
    if letters and 2 * sum(1 for char in letters if _RIGHT_TO_LEFT_PATTERN.match(char)) >= len(letters):
        # Reverse into reading order, then turn Latin and digit runs back around.
        text = _LEFT_TO_RIGHT_PATTERN.sub(lambda match: match.group()[::-1], text[::-1])
    # After reversing: a lam-alef ligature expands to two letters already in order.
    return _PRESENTATION_FORMS_PATTERN.sub(lambda match: unicodedata.normalize("NFKC", match.group()), text)


def pdfium_page_text(document, index):
    """PDFium's own text for one page; None when PDFium cannot load it."""
    import pypdfium2 as pdfium
    try:
        page = document[index]
        try:
            text_page = page.get_textpage()
            text = text_page.get_text_range().replace("\r\n", "\n").replace("\r", "\n")
            text_page.close()
        finally:
            page.close()
    except pdfium.PdfiumError:
        return None
    # PDFium writes U+FFFE for a line-end hyphen and swallows the line break.
    return re.sub("\ufffe\n?", "-" + _LINE_END_HYPHEN, text)
