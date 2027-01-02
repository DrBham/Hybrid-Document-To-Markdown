"""PDF pages that are pictures of text: find them and give them the text that OCR reads.

``recognize_page_text`` puts characters and lines into the page object as pdfplumber would have read them from a PDF
with a text layer, so that ``pdf_converter`` reads such a page like any other.
"""
from __future__ import annotations

from collections import Counter
from io import BytesIO
import math
import re

from ..core import progress
from .pdf_text import pdfium_page_text

# Characters whose font does not tell what they mean.
_UNMAPPED_PATTERN = re.compile("\\(cid:\\d+\\)|[\x00-\x1f\ufffd\ue000-\uefff]")
MAX_STAMP_CHARACTERS = 150
POINTS_PER_INCH = 72
OCR_DOTS_PER_INCH = 300  # more does not read better
MIN_OCR_DOTS_PER_INCH = 150
MAX_OCR_PIXELS = 12_000_000
MAX_OCR_SIDE_PIXELS = 10_000
BODY_TEXT_POINTS = 10


def is_scan(page, chars, document):
    """True when a page shows text that its text layer does not hold."""
    mapped_text = "".join(char["text"] for char in chars if not _UNMAPPED_PATTERN.fullmatch(char["text"]))
    mapped_count = len("".join(mapped_text.split()))
    unmapped_count = sum(bool(_UNMAPPED_PATTERN.fullmatch(char["text"])) for char in chars)
    if unmapped_count > mapped_count:
        text = pdfium_page_text(document, page.page_number - 1) or ""  # PDFium knows more fonts
        return len(_UNMAPPED_PATTERN.sub("", "".join(text.split()))) < unmapped_count / 2
    if mapped_count:  # a stamp or a file number on a scan is no text layer
        return mapped_count < MAX_STAMP_CHARACTERS and is_covered_by_pictures(page)
    return bool(page.images) or len(page.curves) > 50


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
    page_chars = _find_readable_chars(page)
    if sum(len(line.glyphs) for line in reading.lines) < 3 * len(page_chars):
        return False  # a slide with a picture behind it: the text layer holds what counts
    body_size = ocr.body_text_size(reading.lines) / pixels_per_point
    zoom = 1 if 6 < body_size < 18 else BODY_TEXT_POINTS / body_size  # many scans give a wrong paper size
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


def _render_page(document, index, page):
    """The page as a picture and its pixels per point; None when PDFium cannot draw it."""
    import pypdfium2 as pdfium
    try:
        pdfium_page = document[index]
        try:
            width, height = pdfium_page.get_size()
            if min(width, height) <= 0 or not are_pictures_safe(pdfium_page):
                return None
            scale = _choose_scale(page, width, height)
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
    from PIL import Image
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
