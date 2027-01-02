"""PDF characters and text: baselines, scripts, private marks, annotations, PDFium's own text."""
from contextlib import suppress
from functools import lru_cache
import re
import statistics
import unicodedata
from urllib.parse import unquote

from .embedded_files import safe_file_name
from ..core.markdown_escaping import escape_inline_text, escape_text, markdown_link, titled_bullet_lists, description_without_path

# Word gap relative to font size; pdfplumber's fixed 3 pt glues LaTeX words together.
WORD_GAP_OPTIONS = {"x_tolerance_ratio": 0.15}
# Private marks carried through text extraction and resolved in resolve_private_marks(). Unicode
# noncharacters: a document has no legitimate use for them.
_HYPHEN, _SUP, _SUP_END, _SUB, _SUB_END = "\ufdd0", "\ufdd1", "\ufdd2", "\ufdd3", "\ufdd4"
PRIVATE_MARKS_PATTERN = re.compile("[\ufdd0-\ufdd4]")
BULLET_CHARACTERS = "•∙▪◦●○■□‣⁃➢➤►✓✔\uf0b7\uf0a7\uf0d8\uf0fc\uf076\uf0a8"
MEANINGFUL_SYMBOLS = "✕✖✗✘☐☑☒☎✆✉☞→➔"  # signs that mean something in front of a line
# [n], (1) / 1. / 1) and a. / a); not initials ("A.") or abbreviations ("no.", "vol.").
LIST_MARKER_PATTERN = re.compile(r"^(?:\[\d+\]|[·\-–*]|\(?\d{1,2}[.)]|\(?[a-z][.)])\s")
CJK_PATTERN = re.compile("[\u3000-\u30ff\u3400-\u9fff\uf900-\ufaff\uff00-\uffef]")
_BOLD = re.compile(r"bold|black|heavy|demi|medi(?!um)|cmbx|sfbx|cmssbx|-\d-[6-9]00$", re.I)
# Old TeX text fonts name no Unicode for their ligatures; the slots are the same in all of them.
TEX_TEXT_FONT_PATTERN = re.compile(r"(?:^|\+)cm(?:r|bx|ti|sl|ss)[a-z]*\d", re.I)
TEX_LIGATURES = {"(cid:11)": "ff", "(cid:12)": "fi", "(cid:13)": "fl", "(cid:14)": "ffi", "(cid:15)": "ffl"}
_MONO = re.compile(r"courier|mono(?!type)|consol|cmtt|menlo|typewriter", re.I)


@lru_cache(maxsize=1024)
def font_style(name):
    """Whether this font is bold, and whether it is fixed-width."""
    return _BOLD.search(name) is not None, _MONO.search(name) is not None


def align_baselines(chars):
    """Give every upright character the same box around its baseline.

    A font's declared descent can be wildly off (TeX symbol fonts: a full line), which
    puts "∈" or "{" on the neighbouring line. The text matrix holds the true baseline;
    the per-font median keeps text rise, which the matrix leaves out.
    """
    fonts: dict[str, list] = {}
    for c in chars:
        if c.get("upright", True) and c["matrix"][3] > 0 and c["size"] > 0:
            fonts.setdefault(c["fontname"], []).append(c)
    for members in fonts.values():
        descent = statistics.median((c["y0"] - c["matrix"][5]) / c["size"] for c in members)
        if abs(descent + 0.2) < 0.03 or abs(descent) > 2:
            continue
        for c in members:
            shift = (descent + 0.2) * c["size"]
            for key in ("top", "bottom", "doctop"):
                c[key] += shift


def repair_word_spaces(chars):
    """The characters with the word breaks their gaps show, where the file has none or misplaces them.

    Tightly set words lie closer than WORD_GAP_OPTIONS says, letterspaced ones wider apart, and in the text
    layer of a scan a space can stand behind the start of the next word.
    """
    found: list[dict] = []
    run: list[dict] = []  # characters drawn one after the other on a line, without a space

    def close():
        gaps = [(b["x0"] - a["x1"]) / a["size"] for a, b in zip(run, run[1:])]
        steps = sorted(gaps)
        wide = None
        if len(run) > 12:
            jump, wide = max((b - a, b) for a, b in zip(steps, steps[1:]))
            if jump < 0.06 or not 0.08 <= wide < 0.15 or 2 * sum(gap >= wide for gap in gaps) > len(gaps):
                wide = None
        if len(run) > 3 and steps[0] > 0.15 and steps[-1] - steps[0] < 0.06 and all(c["text"].isalpha() for c in run):
            for a, b in zip(run, run[1:]):  # letterspacing
                a["x1"] = b["x0"]
        for gap, c in zip([0, *gaps], run):
            if wide is not None and gap >= wide:
                found.append({**found[-1], "text": " ", "x0": found[-1]["x1"], "x1": c["x0"]})
            found.append(c)
        run.clear()

    for c in chars:
        before = run[-1] if run else found[-1] if found else None
        level = before is not None and c.get("upright", True) and abs(c["bottom"] - before["bottom"]) < 0.1 * c["size"]
        if not c["text"].strip():
            close()
            found.append(c)
            continue
        # Without a gap in front of the next character the space belongs behind it, or nowhere.
        if (level and before["text"] == " " and 0 < before["x0"] - c["x0"] < 0.5 * c["size"]
                and len(found) > 1 and c["x0"] > found[-2]["x1"]):
            before["x0"] = before["x1"] = c["x0"]
        if not (run and level and c["size"] == before["size"] > 0 and -0.3 < (c["x0"] - before["x1"]) / c["size"] < 0.5):
            close()
        run.append(c)
    close()
    return found


def mark_superscripts(chars):
    """Mark raised and lowered small characters and put them on their base line.

    Without this "10²⁰" reads as 1020, and a subscript becomes a line of its own.
    """
    base_of: dict[int, dict] = {}
    index = 0
    while index < len(chars):
        c = chars[index]
        start, index = index, index + 1
        if not c["text"].strip() or not c.get("upright", True):
            continue
        previous = chars[start - 1] if start else None
        base = base_of.get(start - 1, previous)
        # A much smaller character follows a drop cap; it is not raised.
        if not (base is not None and base["text"].strip() and 0.3 * base["size"] < c["size"] < 0.8 * base["size"]
                and -0.3 * base["size"] < c["x0"] - previous["x1"] < 0.3 * base["size"]
                and c["top"] < base["bottom"] and c["bottom"] > base["top"]):
            base = None
        end = start
        while (index < len(chars) and abs(chars[index]["size"] - c["size"]) < 0.1 * c["size"]
               and abs(chars[index]["bottom"] - c["bottom"]) < 0.2 * c["size"]
               and -c["size"] < chars[index]["x0"] - chars[index - 1]["x1"] < 0.5 * c["size"]):
            if chars[index]["text"].strip():
                end = index
            index += 1
        if base is None and index < len(chars):  # a note mark in front of its text
            following = chars[index]
            if (0.3 * following["size"] < c["size"] < 0.8 * following["size"] and following["text"].strip()
                    and -0.1 * c["size"] < following["x0"] - chars[end]["x1"] < 0.3 * following["size"]
                    and c["bottom"] < following["bottom"] - 0.2 * following["size"]
                    and c["bottom"] > following["top"]):
                base = following
        if base is None or end - start > 15:
            continue
        if c["bottom"] < base["bottom"] - 0.2 * base["size"]:
            marks = _SUP, _SUP_END
        elif c["bottom"] > base["bottom"] - 0.03 * base["size"] and c["top"] > base["top"] + 0.25 * base["size"]:
            marks = _SUB, _SUB_END
        else:  # small capitals on the same baseline
            marks = "", ""
        for position in range(start, end + 1):
            base_of[position] = base
            for key in ("top", "bottom", "doctop"):
                chars[position][key] = base[key]
        chars[start]["text"] = marks[0] + chars[start]["text"]
        chars[end]["text"] += marks[1]


def escape_page_text(text):
    """Page text that must not turn into tags, links or (invisible) link definitions."""
    return escape_text(text)


def resolve_private_marks(markdown):
    """Resolve the private marks now that the whole document's vocabulary is known."""
    broken = re.compile(rf"([^\W\d_]*)-{_HYPHEN}([^\W\d_]*)")
    rest = re.sub(r"HYBRIDPAGE\w+", "", broken.sub(" ", markdown)).lower()  # random hexadecimal holds words such as "deed"
    words = set(re.findall(r"[^\W\d_]+", rest))
    compounds = set(re.findall(r"(?<![^\W\d_])[^\W\d_]+-[^\W\d_]+", rest))

    def join(match):
        left, right = match.groups()
        low = left.lower(), right.lower()
        # Keep the hyphen of a compound; drop the one a line break put inside a word.
        # "masing-masing", "perundang-undangan": the second part repeats the first.
        repeats = low[0] == low[1] or any(low[0].endswith(low[1][:size]) for size in range(4, min(len(low[1]), 30) + 1))
        if not left or not right or "".join(low) not in words and (
            repeats or right[0].isupper() or "-".join(low) in compounds or (low[0] in words and low[1] in words)
        ):
            return left + "-" + right
        return left + right

    markdown = broken.sub(join, markdown)
    # Where the marks keep "<" from "img" they stay: the text was escaped as it stands.
    markdown = re.sub(rf"(?<![<\]\\&~])(?:{_SUP_END}{_SUP}|{_SUB_END}{_SUB})", "", markdown)
    for mark, tag in ((_SUP, "<sup>"), (_SUP_END, "</sup>"), (_SUB, "<sub>"), (_SUB_END, "</sub>")):
        markdown = markdown.replace(mark, tag)
    return PRIVATE_MARKS_PATTERN.sub("\ufffd", markdown)  # the document's own


def join_lines(left, right):
    """Join two lines of one paragraph; a line-end hyphen is judged later in resolve_private_marks()."""
    if re.search(r"\w-$", left) and right[:1].isalnum():
        return left + _HYPHEN + right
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
    """Keep only the annotation keys this converter reads.

    pdfplumber resolves annotations recursively and fails the whole page on tagged
    PDFs whose annotations point back into the structure tree.
    """
    from pdfminer.pdftypes import resolve1
    from pdfminer.psparser import LIT

    light = []
    for annot in resolve1(page.page_obj.annots) or []:
        annot = resolve1(annot)
        if not isinstance(annot, dict):
            continue
        flags, kind = resolve1(annot.get("F")), getattr(resolve1(annot.get("Subtype")), "name", "")
        content = resolve1(annot.get("V" if kind == "Widget" else "Contents"))
        if isinstance(flags, int) and flags & 2 and kind not in ("Popup", "Link") and "IRT" not in annot \
                and getattr(content, "name", content) not in (None, b"", "Off"):
            page.hidden_comment = True  # no reader shows it; an answer to a comment has the flag too, but stands in the list
        if kind in ("Movie", "Screen", "RichMedia", "Sound", "3D"):
            page.media = True
        kept = {key: annot[key] for key in ("Rect", "Subtype", "T", "TU", "V", "Contents", "RC", "QuadPoints") if key in annot}
        kept["Parent"] = annot  # its other values, such as a long list of choices that many fields share
        action = resolve1(annot.get("A"))
        if isinstance(action, dict) and "URI" in action:
            kept["A"] = {"URI": action["URI"]}
        file = resolve1(annot.get("FS"))
        if kind == "Link" and isinstance(action, dict) and "F" in action:  # a place in another file, or a program
            file = resolve1(action["F"])
            file = {"F": file} if isinstance(file, bytes) else file
        if isinstance(file, dict):
            kept["FS"] = {key: file[key] for key in ("UF", "F") if key in file} | {"EF": "EF" in file}  # not the file itself
        light.append({**kept, "Type": LIT("Annot")})  # pdfplumber leaves /Parent of an Annot alone
    page.page_obj.annots = light
    return page.annots


def annotations_to_markdown(annots, page):
    """List links, filled form fields and comments; they live outside the page text."""
    from html import unescape
    from pdfminer.pdftypes import PDFStream, resolve1
    from pdfminer.psparser import PSLiteral
    from .pdf_regions import read_rotated_text
    from .pdf_words import text_words

    def text(value):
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

    def inherited(field, key):
        """A value of a form field, or of the field that it is a part of."""
        for _ in range(20):
            if not isinstance(field, dict) or key in field:
                break
            field = resolve1(field.get("Parent"))
        return resolve1(field.get(key)) if isinstance(field, dict) else None

    told = {}

    def shown(field):
        """What a reader sees of the value of a form field; many fields can share one list."""
        value, choices = inherited(field, "V"), inherited(field, "Opt")
        key = id(value), id(choices)
        if key not in told:
            told[key] = value, choices, meaning(value, choices)
        return told[key][2]

    def meaning(value, choices):
        if isinstance(value, dict):  # a signature
            day = re.match(r"D:(\d{4})(\d\d)(\d\d)", text(value.get("M")))
            name = text(value.get("Name"))
            return ", ".join(filter(None, ("signed" + (f" by {name}" if name else ""), text(value.get("Reason")), day and "-".join(day.groups()))))
        texts = [text(part) for part in (value if isinstance(value, list) else [value])]
        names = {}
        for number, choice in enumerate(choices if any(texts) and isinstance(choices, list) else ()):
            choice = resolve1(choice)
            pair = choice if isinstance(choice, list) and len(choice) == 2 else None
            names[text(pair[0]) if pair else str(number)] = text(pair[1] if pair else choice)
            if not pair:
                names.setdefault(text(choice), text(choice))
        return ", ".join(names.get(part, part) for part in texts if part)

    def covered(chars, *boxes):
        return [c for c in chars if any(x0 <= (c["x0"] + c["x1"]) / 2 <= x1 and top <= (c["top"] + c["bottom"]) / 2 <= bottom
                                        for x0, x1, top, bottom in boxes)]

    escape = escape_inline_text
    words, written, room = None, "".join("".join(c["text"] for c in page.chars).split()), 2000
    links, fields, notes = [], [], []
    for annot in annots:
        data = resolve1(annot.get("data")) or {}
        if not isinstance(data, dict):
            continue
        kind = text(data.get("Subtype"))
        box = annot["x0"], annot["x1"], annot["top"], annot["bottom"]
        uri = annot.get("uri")
        file = resolve1(data.get("FS"))
        name = text(file.get("UF") or file.get("F")) if isinstance(file, dict) else ""
        if uri and description_without_path(str(uri)) != str(uri):
            name = unquote(str(uri))
        name = re.sub(r"(\.\w{2,5})#.*", r"\1", re.split(r"[\\/]", name)[-1])  # "a.ppt#264,9,Slide 9"
        if uri and markdown_link("", str(uri)) or kind == "Link" and name or kind == "StrikeOut":
            if words is None:
                words = [w for w in text_words(page.chars) if w["upright"]]
                sideways = [c for c in page.chars if not c.get("upright", True)]
            boxes = [box]
            if kind == "StrikeOut":
                corners = resolve1(data.get("QuadPoints"))
                corners = [number for number in map(resolve1, corners if isinstance(corners, list) else ()) if isinstance(number, (int, float))]
                quads = [corners[at:at + 8] for at in range(0, len(corners) - 7, 8)][:room]
                room -= len(quads)
                boxes = [(min(quad[::2]), max(quad[::2]), page.height - max(quad[1::2]), page.height - min(quad[1::2])) for quad in quads] or boxes
            anchor = " ".join(w["text"] for w in covered(words, *boxes))
            if not anchor and sideways:
                anchor = " ".join(read_rotated_text(covered(sideways, *boxes), page.width, page.height))
            if kind == "StrikeOut":
                struck = f"struck out: {anchor}" if anchor else ""
            elif uri and markdown_link("", str(uri)):
                links.append(markdown_link(anchor, str(uri)))
            else:
                links.append(escape((anchor + " " if anchor else "") + f"[Linked file: {name}]"))
        if kind == "Widget":
            value = shown(data)
            name = text(inherited(data, "TU") or inherited(data, "T")) or "Field"
            drawn = "".join(c["text"] for c in page.chars if annot["x0"] - 1 <= (c["x0"] + c["x1"]) / 2 <= annot["x1"] + 1
                            and annot["top"] - 1 <= (c["top"] + c["bottom"]) / 2 <= annot["bottom"] + 1).split()
            if value and value != "Off" and (len("".join(drawn)) < 2):
                fields.append(f"{escape(name)}: {escape(value)}")
        elif kind == "FileAttachment":
            about = description_without_path(text(data.get("Contents")))
            inside = isinstance(file, dict) and file.get("EF")  # then it is at the end of the result
            notes.append(f"Attached file{'' if inside else ', not converted'}: {escape(safe_file_name(name) or 'unnamed')}"
                         + (f" ({escape(about)})" if about not in {"", name} else ""))
        elif kind not in {"Popup", "Link"}:
            author = text(data.get("T"))
            comment = text(data.get("Contents")) or " ".join(unescape(re.sub("<[^<>]*>", " ", text(data.get("RC")))).split())
            bare = "".join(comment.split())
            if kind == "FreeText" and bare in written and bare in "".join(c["text"] for c in covered(page.chars, box)).replace(" ", ""):
                continue  # the page shows this text itself
            comment = "; ".join(filter(None, (struck if kind == "StrikeOut" else "", comment)))
            if comment:
                notes.append((escape(author) + ": " if author else "") + escape(comment))
    return titled_bullet_lists((("Links", links), ("Form fields", fields), ("Comments", notes)))


WORD_PATTERN = re.compile(r"[^\W_]{3,}")
_RTL = re.compile("[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc]")
_PRESENTATION = re.compile("[\ufb00-\ufdff\ufe70-\ufefe]+")
_LTR_RUN = re.compile(r"[0-9A-Za-z](?:[0-9A-Za-z.,:%/-]*[0-9A-Za-z])?")


def to_logical_order(text):
    """pdfminer returns right-to-left lines in visual order, often as presentation forms."""
    letters = [c for c in text if c.isalpha()]
    if letters and 2 * sum(1 for c in letters if _RTL.match(c)) >= len(letters):
        # Reverse into reading order, then turn Latin and digit runs back around.
        text = _LTR_RUN.sub(lambda match: match.group()[::-1], text[::-1])
    # After reversing: a lam-alef ligature expands to two letters already in order.
    return _PRESENTATION.sub(lambda match: unicodedata.normalize("NFKC", match.group()), text)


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
    return re.sub("\ufffe\n?", "-" + _HYPHEN, text)
