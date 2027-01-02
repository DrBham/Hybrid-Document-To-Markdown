"""PDF pages that are pictures of text, and tables in pictures: give them the text and the rules that they show.

``recognize_page_text`` puts characters and lines into the page object as pdfplumber would have read them from a PDF
with a text layer, so that ``pdf_converter`` reads such a page like any other.
"""
from __future__ import annotations

from bisect import bisect_right
from collections import Counter
from dataclasses import dataclass
from io import BytesIO
import math
import re
import unicodedata

from PIL import Image, ImageChops

from ..core import progress
from .pdf_text import pdfium_page_text

# Characters whose font does not tell what they mean.
_UNMAPPED_PATTERN = re.compile("\\(cid:\\d+\\)|[\x00-\x1f\ufffd\ue000-\uefff]")
# A word, a number or a sign as people write them: no "t,lnderst•nd", "2.4BE-0O2" or "preccdin~".
_SOUND_WORD_PATTERN = re.compile(
    r"""[(\[{"'“‘*«<]*(?:(?:[^\W\d_]?[^\W\d_A-Z]+|[A-ZÀ-Þ]+)(?:[-'’/.&][^\W\d_]+)*"""
    r"""|[-+$€£#]?[.,]?\d[\d.,:/–-]*(?:[eE][-+]?\d+|st|nd|rd|th|%|[A-Za-z])?|[A-Z]{1,5}[-/]?\d[\d/-]*[A-Za-z]?)"""
    r"""[)\]}"'”’»>*.,;:!?%·]*""")
MIN_SHARE_OF_SOUND_WORDS = 0.85
MIN_WORDS_TO_JUDGE = 100
MAX_STAMP_CHARACTERS = 150
POINTS_PER_INCH = 72
OCR_DOTS_PER_INCH = 300  # more does not read better
MIN_OCR_DOTS_PER_INCH = 150
MAX_OCR_PIXELS = 12_000_000
MAX_OCR_SIDE_PIXELS = 10_000
BODY_TEXT_POINTS = 10
MAX_TABLE_CELLS_IN_PICTURE = 2000  # more are the squares of graph paper
MAX_PICTURES_TO_SEARCH = 50  # on one page, for tables
MAX_RULES_IN_SCAN = 400  # more are a drawing or graph paper


def is_scan(page, chars, document):
    """True when a page shows text that its text layer does not hold."""
    mapped_text = "".join(char["text"] for char in chars if not _UNMAPPED_PATTERN.fullmatch(char["text"]))
    mapped_count = len("".join(mapped_text.split()))
    unmapped_count = sum(bool(_UNMAPPED_PATTERN.fullmatch(char["text"])) for char in chars)
    if unmapped_count > mapped_count:
        text = pdfium_page_text(document, page.page_number - 1) or ""  # PDFium knows more fonts
        return len(_UNMAPPED_PATTERN.sub("", "".join(text.split()))) < unmapped_count / 2
    if mapped_count:  # a stamp or a file number on a scan is no text layer
        if mapped_count < MAX_STAMP_CHARACTERS or not is_covered_by_pictures(page):
            return is_covered_by_pictures(page)
        share = _share_of_sound_words(pdfium_page_text(document, page.page_number - 1) or "")
        return share is not None and share < MIN_SHARE_OF_SOUND_WORDS
    return bool(page.images) or len(page.curves) > 50


def _share_of_sound_words(text):
    """How much of a text looks like words, from 0 to 1. An old scanner can leave a text layer that does not.

    None for a text that cannot be judged: a short one, one of mostly numbers, as in a chart or a table, and one in
    other than Latin letters.
    """
    text = "".join(char for char in unicodedata.normalize("NFD", text) if not unicodedata.combining(char))
    parts = text.replace("\ufffe", "").replace("\xad", "").split()
    words = [part.lower() if part.isupper() else part for part in parts if re.search(r"[^\W\d_]", part)]
    letters = [letter for word in words for letter in word if letter.isalpha()]
    if (len(words) < max(MIN_WORDS_TO_JUDGE, 0.6 * len(parts))
            or 2 * sum(letter < "\u0250" for letter in letters) < len(letters)):
        return None
    return sum(_SOUND_WORD_PATTERN.fullmatch(word) is not None for word in words) / len(words)


def is_covered_by_pictures(page):
    """True when one picture, or one cut into strips, covers the page."""
    area_by_sides = Counter()  # {(left, right) of the strips: their area}
    for image in page.images:
        visible_width = min(page.bbox[2], image["x1"]) - max(page.bbox[0], image["x0"])
        area_by_sides[round(image["x0"] / 5), round(image["x1"] / 5)] += max(0, visible_width) * image["height"]
    return max(area_by_sides.values(), default=0) > 0.85 * page.width * page.height


def recognize_page_text(page, document, index, counts):
    """Put the text and rules that OCR finds on a page into its objects; False when there are none."""
    from . import ocr

    rendered = _render_page(document, index, page)
    if rendered is None:
        counts["unread_pages"] += 1
        return False
    picture, pixels_per_point = rendered
    try:
        with progress.inside_embedded_file():
            reading = ocr.recognize_text(picture)
    except Exception:  # no memory left, or a model that will not load: the page keeps its picture
        counts["failed_pages"] += 1
        return False
    counts["unread_pages"] += reading.unread
    if not reading.lines:
        return False
    page_chars, keeps_size = _find_readable_chars(page), False
    if len(page_chars) >= MAX_STAMP_CHARACTERS and is_covered_by_pictures(page):
        old_share = _share_of_sound_words(pdfium_page_text(document, index) or "")
        new_share = _share_of_sound_words("\n".join(line.text for line in reading.lines))
        if (old_share is None or new_share is None or new_share < old_share + 0.05
                or sum(map(str.isalnum, "".join(line.text for line in reading.lines)))
                < 0.8 * sum(char["text"].isalnum() for char in page_chars)):
            return False
        page_chars = [] if reading.turned else _outside_lines(page_chars, reading.lines, pixels_per_point, *page.cropbox[:2])
        keeps_size = bool(page_chars)
    if sum(len(line.glyphs) for line in reading.lines) < 3 * len(page_chars):
        return False  # a slide with a picture behind it: the text layer holds what counts
    body_size = ocr.body_text_size(reading.lines) / pixels_per_point
    # Many scans give a wrong paper size.
    zoom = 1 if keeps_size or 6 < body_size < 18 else BODY_TEXT_POINTS / body_size
    left, top = page.cropbox[:2]
    if reading.turned or zoom != 1:
        page_chars, left, top = [], 0, 0
        page.bbox = page.mediabox = page.cropbox = (
            0, 0, reading.width / pixels_per_point * zoom, reading.height / pixels_per_point * zoom)
    factor = zoom / pixels_per_point
    row_sizes = _measure_row_sizes(reading.lines)
    chars = [char for line in reading.lines
             for char in _build_chars(line, row_sizes[line.direction, line.baseline], factor, left, top, page)
             if not _is_on_any_char(char, page_chars)]  # a stamp in the text layer stays as it is
    rules = [_build_rule(left + x0 * zoom / pixels_per_point, top + y0 * zoom / pixels_per_point,
                         left + x1 * zoom / pixels_per_point, top + y1 * zoom / pixels_per_point, page)
             for x0, y0, x1, y1 in reading.rules]
    page.flush_cache()
    page._objects = {"char": page_chars + chars, "line": rules}
    return True


@dataclass
class _Grid:
    """Rules of a picture that cross one another, as (x0, y0, x1, y1), and the places of the columns and rows."""

    rules: list[tuple[float, float, float, float]]
    xs: list[float]
    ys: list[float]

    def placed_at(self, left, top, pixels_per_point):
        """The same grid in points of the page, for a picture whose corner lies at (left, top)."""
        return _Grid([(left + x0 / pixels_per_point, top + y0 / pixels_per_point,
                       left + x1 / pixels_per_point, top + y1 / pixels_per_point) for x0, y0, x1, y1 in self.rules],
                     [left + x / pixels_per_point for x in self.xs], [top + y / pixels_per_point for y in self.ys])

    def cells(self):
        """(x0, y0, x1, y1) of every field between two neighbouring columns and two neighbouring rows."""
        return [(x0, y0, x1, y1) for y0, y1 in zip(self.ys, self.ys[1:]) for x0, x1 in zip(self.xs, self.xs[1:])]


def add_tables_in_pictures(page, document, index):
    """Put the tables that pictures on a page show into its objects: their rules, and their text if it has none.

    A scan with a text layer has the text, but its rules are only in the picture. A picture of a table has neither.
    Returns how many tables OCR has read.
    """
    from . import ocr

    boxes = [(max(image["x0"], page.bbox[0]), max(image["top"], page.bbox[1]),
              min(image["x1"], page.bbox[2]), min(image["bottom"], page.bbox[3])) for image in page.images]
    boxes = [box for box in boxes if box[2] - box[0] > 90 and box[3] - box[1] > 40]
    chars = [char for char in page.chars if char["text"].strip()]
    is_scan_with_text = is_covered_by_pictures(page)
    if not boxes or is_scan_with_text and not _has_rows_of_cells(chars):
        return 0  # most pages end here: to draw a scanned page takes half a second
    rendered = _render_page(document, index, page, ocr.DETECTION_SIDE / max(page.width, page.height))
    if rendered is None:
        return 0
    picture, pixels_per_point = rendered
    left, top = page.cropbox[:2]
    page_rules = page.objects.setdefault("line", [])
    if is_scan_with_text:
        rules = [(left + x0 / pixels_per_point, top + y0 / pixels_per_point,
                  left + x1 / pixels_per_point, top + y1 / pixels_per_point)
                 for x0, y0, x1, y1 in ocr.find_rules(picture)[0]]
        if len(rules) <= MAX_RULES_IN_SCAN:
            page.has_rules_of_picture = True
            page_rules += [_build_rule(*rule, page) for rule in rules if not _is_stroke_of_text(rule, chars)]
        return 0
    read_count = 0
    drawn_tables = None
    # Pictures that lie on one another show the same part of the page.
    for box in list({tuple(round(value / 5) for value in box): box for box in boxes}.values())[:MAX_PICTURES_TO_SEARCH]:
        progress.still_working()
        part = picture.crop([round((value - offset) * pixels_per_point)
                             for value, offset in zip(box, (left, top, left, top))])
        rules, dark_mask, scale = ocr.find_rules(part)
        for grid in _find_grids(rules):
            placed = grid.placed_at(box[0], box[1], pixels_per_point)
            if drawn_tables is None:  # a box around a picture is no table
                drawn_tables = [table for table in page.find_tables()
                                if any(sum(cell is not None for cell in row.cells) > 1 for row in table.rows)]
                page.flush_cache(["_edges"])  # the rules below are edges too
            if _is_in_cell(placed, drawn_tables):
                continue
            chars_by_cell = _chars_in_cells(placed, chars)
            if not chars_by_cell and _has_writing_in_cells(grid, dark_mask, scale):
                new_chars = _read_grid(page, document, index, placed)
                chars_by_cell = _chars_in_cells(placed, new_chars)
                if 3 * len(chars_by_cell) > len(placed.cells()):
                    page.objects.setdefault("char", []).extend(new_chars)
                    chars += new_chars
                    read_count += 1
            if 3 * len(chars_by_cell) > len(placed.cells()):
                page_rules += [_build_rule(*rule, page) for rule in placed.rules]
    return read_count


def _is_in_cell(grid, tables):
    """Whether a drawn table has the grid of a picture inside one of its cells: that cell keeps its picture."""
    return any(x0 - 3 < grid.xs[0] and top - 3 < grid.ys[0] and grid.xs[-1] < x1 + 3 and grid.ys[-1] < bottom + 3
               for table in tables for x0, top, x1, bottom in table.cells)


def _has_rows_of_cells(chars):
    """Whether three or more rows of a page have two or more wide gaps, as the rows of a table with three columns."""
    row, row_middle, count = [], None, 0
    for char in sorted(chars, key=lambda char: char["top"] + char["bottom"]) + [None]:
        middle = char and (char["top"] + char["bottom"]) / 2
        if row and (char is None or middle - row_middle > 0.6 * char["size"]):
            row.sort(key=lambda char: char["x0"])
            count += sum(right["x0"] - left["x1"] > 2.5 * left["size"] for left, right in zip(row, row[1:])) >= 2
            row = []
        if not row:
            row_middle = middle
        row.append(char)
    return count >= 3


def _is_stroke_of_text(rule, chars):
    """True for an underline and for letters that look like a rule."""
    x0, y0, x1, y1 = rule
    if y0 == y1:
        under = [char for char in chars if char["top"] < y0 < char["bottom"] + 0.15 * char["size"]
                 and char["x0"] < x1 and x0 < char["x1"]]
        return (bool(under) and 2 * sum(char["x1"] - char["x0"] for char in under) > x1 - x0
                and min(char["x0"] - char["size"] for char in under) < x0
                and x1 < max(char["x1"] + char["size"] for char in under))
    middle = (y0 + y1) / 2
    return any(char["x0"] - 1 < x0 < char["x1"] + 1 and char["top"] < middle < char["bottom"]
               and y1 - y0 < 1.5 * char["size"] for char in chars)


def _find_grids(rules):
    """The groups of rules that cross one another and make two or more columns and rows."""
    groups: list[list] = []
    for rule in _without_loose_ends(rules):
        touching = [group for group in groups if any(_do_touch(rule, other) for other in group)]
        groups = [group for group in groups if not any(group is other for other in touching)]
        groups.append([rule, *(other for group in touching for other in group)])
    grids = [_Grid(group, _join_close({x0 for x0, _y0, x1, _y1 in group if x0 == x1}),
                   _join_close({y0 for _x0, y0, _x1, y1 in group if y0 == y1})) for group in groups]
    return [grid for grid in grids if len(grid.xs) > 2 and len(grid.ys) > 2
            and (len(grid.xs) - 1) * (len(grid.ys) - 1) <= MAX_TABLE_CELLS_IN_PICTURE]


def _without_loose_ends(rules):
    """The rules that begin and end at another rule, as those of a table do and strokes of letters do not."""
    if len(rules) > MAX_RULES_IN_SCAN:
        return []
    while True:
        kept = [rule for rule in rules if all(
            any(_do_touch((x, y, x, y), other) for other in rules if (other[0] == other[2]) != (rule[0] == rule[2]))
            for x, y in (rule[:2], rule[2:]))]
        if len(kept) == len(rules):
            return kept
        rules = kept


def _do_touch(rule, other):
    """Whether two rules cross or meet, up to 8 pixels apart; a point touches rules of both directions."""
    is_point = rule[0] == rule[2] and rule[1] == rule[3]
    return ((is_point or (rule[0] == rule[2]) != (other[0] == other[2]))
            and rule[0] - 8 <= other[2] and other[0] - 8 <= rule[2]
            and rule[1] - 8 <= other[3] and other[1] - 8 <= rule[3])


def _join_close(places):
    """The places in order, without those less than 6 pixels behind another: both edges of one thick rule."""
    joined: list[float] = []
    for place in sorted(places):
        if not joined or place - joined[-1] > 6:
            joined.append(place)
    return joined


def _chars_in_cells(grid, chars):
    """{cell: how many characters have their centre in it}, for the cells of a grid that hold some."""
    counts = Counter()
    for char in chars:
        x, y = (char["x0"] + char["x1"]) / 2, (char["top"] + char["bottom"]) / 2
        if grid.xs[0] < x < grid.xs[-1] and grid.ys[0] < y < grid.ys[-1]:
            counts[bisect_right(grid.xs, x), bisect_right(grid.ys, y)] += 1
    return counts


def _has_writing_in_cells(grid, dark_mask, scale):
    """Whether the fields of a grid hold something that does not reach their edges, as text does and a curve does not."""
    written_count = crossed_count = 0
    for cell in grid.cells():
        x0, y0, x1, y1 = (round(value * scale) for value in cell)
        if x1 - x0 < 16 or y1 - y0 < 12:
            continue
        inside = dark_mask.crop((x0 + 4, y0 + 4, x1 - 3, y1 - 3))
        if not inside.getbbox():
            continue
        edge = ImageChops.subtract(inside, _inner_part(inside))
        if edge.getbbox():
            crossed_count += 1
        else:
            written_count += 1
    return written_count >= 4 and written_count > 2 * crossed_count and 3 * written_count > len(grid.cells())


def _inner_part(mask):
    """A mask without what lies on its outermost pixels."""
    inner = Image.new(mask.mode, mask.size)
    inner.paste(mask.crop((1, 1, mask.width - 1, mask.height - 1)), (1, 1))
    return inner


def _read_grid(page, document, index, grid):
    """The characters that OCR reads in a grid of a page."""
    from . import ocr

    rendered = _render_page(document, index, page)
    if rendered is None:
        return []
    picture, pixels_per_point = rendered
    left, top = page.cropbox[:2]
    x0, y0, x1, y1 = grid.xs[0] - 3, grid.ys[0] - 3, grid.xs[-1] + 3, grid.ys[-1] + 3
    part = picture.crop([round((value - offset) * pixels_per_point)
                         for value, offset in zip((x0, y0, x1, y1), (left, top, left, top))])
    try:
        with progress.inside_embedded_file():
            reading = ocr.recognize_text(part)
    except Exception:  # no memory left, or a model that will not load: the page keeps its picture
        return []
    if reading.turned:
        return []
    row_sizes = _measure_row_sizes(reading.lines)
    return [char for line in reading.lines
            for char in _build_chars(line, row_sizes[line.direction, line.baseline], 1 / pixels_per_point, x0, y0, page)]


def _outside_lines(chars, lines, pixels_per_point, left, top):
    """The characters of a text layer where OCR found no line, such as a faint one."""
    boxes = []
    for line in lines:
        start, end = min(glyph[1] for glyph in line.glyphs), max(glyph[2] for glyph in line.glyphs)
        along, across = (start - 2 * line.size, end + 2 * line.size), (line.baseline - 1.2 * line.size, line.baseline + line.size)
        boxes.append((along, across) if not line.direction else (across, along))
    return [char for char in chars if not any(
        x0 < ((char["x0"] + char["x1"]) / 2 - left) * pixels_per_point < x1
        and y0 < ((char["top"] + char["bottom"]) / 2 - top) * pixels_per_point < y1 for (x0, x1), (y0, y1) in boxes)]


def _find_readable_chars(page):
    """The characters of the text layer that have a meaning; none when most of them have not."""
    readable = [char for char in page.chars if char["text"].strip() and not _UNMAPPED_PATTERN.fullmatch(char["text"])]
    visible_count = sum(bool(char["text"].strip()) for char in page.chars)
    return readable if 2 * len(readable) >= visible_count else []


def _measure_row_sizes(lines):
    """{(direction, baseline): letter size} of the rows that OCR found.

    Pieces of one row get one box: a label and its value in another size stay on one line.
    """
    size_by_row: dict[tuple, float] = {}
    for line in lines:
        row = line.direction, line.baseline
        # It does not reach over the base line above it: two rows that stand close would be mixed.
        distance_above = min((
            line.baseline - other.baseline for other in lines
            if other.direction == line.direction == 0 and line.baseline - other.baseline > 0.3 * line.size
            and other.glyphs[0][1] < line.glyphs[-1][2] and line.glyphs[0][1] < other.glyphs[-1][2]
        ), default=math.inf)
        size_by_row[row] = min(line.size, distance_above / 0.8, size_by_row.get(row, line.size))
    return size_by_row


def _is_on_any_char(char, page_chars):
    """Whether the centre of a character lies on one of the text layer, or up to 2 points beside it."""
    x, y = (char["x0"] + char["x1"]) / 2, (char["top"] + char["bottom"]) / 2
    return any(other["x0"] - 2 < x < other["x1"] + 2 and other["top"] - 2 < y < other["bottom"] + 2
               for other in page_chars)


def _render_page(document, index, page, scale=None):
    """The page as a picture and its pixels per point, those for OCR if not given; None when PDFium cannot draw it."""
    import pypdfium2 as pdfium
    try:
        pdfium_page = document[index]
        try:
            width, height = pdfium_page.get_size()
            if min(width, height) <= 0 or not are_pictures_safe(pdfium_page):
                return None
            scale = scale or _choose_scale(page, width, height)
            bitmap = pdfium_page.render(scale=scale)
            try:
                return bitmap.to_pil().convert("RGB"), scale
            finally:
                bitmap.close()
        finally:
            pdfium_page.close()
    except (pdfium.PdfiumError, OSError, ValueError, MemoryError):
        return None


def _choose_scale(page, width, height):
    """The pixels per point for a page of this size in points.

    Its pictures decide, because a page may claim any paper size.
    """
    best_scale = OCR_DOTS_PER_INCH / POINTS_PER_INCH
    picture_scale = max(
        (max(image["srcsize"][0] / (image["x1"] - image["x0"]), image["srcsize"][1] / (image["bottom"] - image["top"]))
         for image in page.images if image["x1"] > image["x0"] and image["bottom"] > image["top"]
         and (image["x1"] - image["x0"]) > 0.4 * page.width), default=best_scale)
    if max(width, height) > 2000:
        scale = picture_scale
    else:
        scale = min(max(picture_scale, MIN_OCR_DOTS_PER_INCH / POINTS_PER_INCH), best_scale)
    return min(scale, (MAX_OCR_PIXELS / (width * height)) ** 0.5, MAX_OCR_SIDE_PIXELS / max(width, height))


def are_pictures_safe(pdfium_page):
    """Whether PDFium can draw the pictures of a page: False when one of them is damaged JPEG 2000 data.

    PDFium can end the process on such data, so Pillow tries each of these pictures first.
    """
    import pypdfium2.raw as raw
    for picture in pdfium_page.get_objects(filter=[raw.FPDF_PAGEOBJ_IMAGE]):
        if "JPXDecode" in picture.get_filters():
            try:
                with Image.open(BytesIO(bytes(picture.get_data())), formats=("JPEG2000",)) as image:
                    image.load()
            except Exception:  # whatever a damaged picture raises
                return False
    return True


def _build_chars(line, row_size, factor, left, top, page):
    """Yield the glyphs of an OCR line as pdfplumber characters.

    ``row_size`` is the letter size of the whole row, ``factor`` the points per pixel, and (``left``, ``top``)
    the place of the picture on the page. A direction of 1 reads upwards, -1 downwards.
    """
    size = line.size * factor
    for text, start, end in line.glyphs:
        if line.direction:
            char_top, char_bottom = sorted((top + start * factor, top + end * factor))
            baseline = left + line.baseline * factor
            reads_upwards = line.direction == 1
            if reads_upwards:
                x0, x1 = baseline - 0.8 * size, baseline + 0.2 * size
            else:
                x0, x1 = baseline - 0.2 * size, baseline + 0.8 * size
            start_y = char_bottom if reads_upwards else char_top
            matrix = (0, line.direction, -line.direction, 0, baseline, page.height - start_y)
        else:
            x0, x1 = left + start * factor, left + end * factor
            baseline = top + line.baseline * factor
            char_top, char_bottom = baseline - 0.8 * row_size * factor, baseline + 0.2 * row_size * factor
            matrix = (1, 0, 0, 1, x0, page.height - baseline)
        yield _build_object(
            "char", x0, char_top, x1, char_bottom, page, text=text, size=size,
            fontname="OCR-Bold" if line.bold else "OCR", upright=not line.direction, matrix=matrix, adv=x1 - x0,
            non_stroking_color=(0,), stroking_color=(0,))


def _build_rule(x0, top, x1, bottom, page):
    return _build_object("line", x0, top, x1, bottom, page, linewidth=1, stroke=True, fill=False,
                         stroking_color=(0,), non_stroking_color=(0,), pts=[(x0, top), (x1, bottom)])


def _build_object(kind, x0, top, x1, bottom, page, **more):
    """An object of a page with the keys that pdfplumber gives it."""
    return {"object_type": kind, "page_number": page.page_number, "x0": x0, "x1": x1, "top": top, "bottom": bottom,
            "doctop": page.initial_doctop + top, "y0": page.height - bottom, "y1": page.height - top,
            "width": x1 - x0, "height": bottom - top, **more}
