"""PDF pages that are pictures of text: find them and give them the text that OCR reads."""
from __future__ import annotations

from collections import Counter
from io import BytesIO
import math
import re

from ..core import progress
from .pdf_text import pdfium_page_text

_UNMAPPED = re.compile("\\(cid:\\d+\\)|[\x00-\x1f\ufffd\ue000-\uefff]")
STAMP = 150  # characters
RESOLUTION = 300  # dots per inch: more does not read better
MAX_PIXELS = 12_000_000
BODY_SIZE = 10


def is_scan(page, chars, document):
    """True when a page shows text that its text layer does not hold."""
    inked = "".join(c["text"] for c in chars if not _UNMAPPED.fullmatch(c["text"])).split()
    inked = len("".join(inked))
    unmapped = sum(bool(_UNMAPPED.fullmatch(c["text"])) for c in chars)
    if unmapped > inked:
        text = pdfium_page_text(document, page.page_number - 1) or ""  # PDFium knows more fonts
        return len(_UNMAPPED.sub("", "".join(text.split()))) < unmapped / 2
    if inked:  # a stamp or a file number on a scan is no text layer
        return inked < STAMP and is_covered_by_pictures(page)
    return bool(page.images) or len(page.curves) > 50


def is_covered_by_pictures(page):
    """True when one picture, or one cut into strips, covers the page."""
    strips = Counter()
    for image in page.images:
        width = min(page.bbox[2], image["x1"]) - max(page.bbox[0], image["x0"])
        strips[round(image["x0"] / 5), round(image["x1"] / 5)] += max(0, width) * image["height"]
    return max(strips.values(), default=0) > 0.85 * page.width * page.height


def recognize_page_text(page, document, index, counts):
    """Put the text and rules that OCR finds on a page into its objects; False when there are none."""
    from . import ocr

    drawn = _render(document, index, page)
    if drawn is None:
        counts["unread_pages"] += 1
        return False
    picture, scale = drawn
    try:
        with progress.inside_embedded_file():
            reading = ocr.recognize_text(picture)
    except Exception:  # no memory left, or a model that will not load: the page keeps its picture
        counts["failed_pages"] += 1
        return False
    counts["unread_pages"] += reading.unread
    if not reading.lines:
        return False
    own = [c for c in page.chars if c["text"].strip() and not _UNMAPPED.fullmatch(c["text"])]
    if 2 * len(own) < sum(bool(c["text"].strip()) for c in page.chars):
        own = []
    if sum(len(line.glyphs) for line in reading.lines) < 3 * len(own):
        return False  # a slide with a picture behind it: the text layer holds what counts
    body = ocr.body_text_size(reading.lines) / scale
    zoom = 1 if 6 < body < 18 else BODY_SIZE / body  # many scans give a wrong paper size
    left, top = page.cropbox[:2]
    if reading.turned or zoom != 1:
        own, left, top = [], 0, 0
        page.bbox = page.mediabox = page.cropbox = (0, 0, reading.width / scale * zoom, reading.height / scale * zoom)
    # Pieces of one row get one box: a label and its value in another size stay on one line.
    tall: dict[tuple, float] = {}
    for line in reading.lines:
        # It does not reach over the base line above it: two rows that stand close would be mixed.
        room = min((line.baseline - other.baseline for other in reading.lines if other.direction == line.direction == 0
                    and line.baseline - other.baseline > 0.3 * line.size and other.glyphs[0][1] < line.glyphs[-1][2]
                    and line.glyphs[0][1] < other.glyphs[-1][2]), default=math.inf)
        tall[line.direction, line.baseline] = min(line.size, room / 0.8, tall.get((line.direction, line.baseline), line.size))
    chars = [char for line in reading.lines for char in _characters(line, tall[line.direction, line.baseline], zoom / scale, left, top, page)
             # A stamp in the text layer stays as it is.
             if not any(c["x0"] - 2 < (char["x0"] + char["x1"]) / 2 < c["x1"] + 2
                        and c["top"] - 2 < (char["top"] + char["bottom"]) / 2 < c["bottom"] + 2 for c in own)]
    rules = [_rule(left + x0 * zoom / scale, top + y0 * zoom / scale, left + x1 * zoom / scale, top + y1 * zoom / scale, page)
             for x0, y0, x1, y1 in reading.rules]
    page.flush_cache()
    page._objects = {"char": own + chars, "line": rules}
    return True


def _render(document, index, page):
    """The page as a picture and its pixels per point; None when PDFium cannot draw it."""
    import pypdfium2 as pdfium
    try:
        sheet = document[index]
        try:
            width, height = sheet.get_size()
            if min(width, height) <= 0 or not replace_dangerous_pictures(sheet):
                return None
            # The pictures decide: a page may claim any paper size.
            dense = max((max(image["srcsize"][0] / (image["x1"] - image["x0"]), image["srcsize"][1] / (image["bottom"] - image["top"]))
                         for image in page.images if image["x1"] > image["x0"] and image["bottom"] > image["top"]
                         and (image["x1"] - image["x0"]) > 0.4 * page.width), default=RESOLUTION / 72)
            scale = dense if max(width, height) > 2000 else min(max(dense, 150 / 72), RESOLUTION / 72)
            scale = min(scale, (MAX_PIXELS / (width * height)) ** 0.5, 10_000 / max(width, height))
            bitmap = sheet.render(scale=scale)
            try:
                return bitmap.to_pil().convert("RGB"), scale
            finally:
                bitmap.close()
        finally:
            sheet.close()
    except (pdfium.PdfiumError, OSError, ValueError, MemoryError):
        return None


def replace_dangerous_pictures(sheet):
    """PDFium can end the process on damaged JPEG 2000 data: let Pillow try each such picture first."""
    from PIL import Image
    import pypdfium2.raw as raw
    for picture in sheet.get_objects(filter=[raw.FPDF_PAGEOBJ_IMAGE]):
        if "JPXDecode" in picture.get_filters():
            try:
                with Image.open(BytesIO(bytes(picture.get_data())), formats=("JPEG2000",)) as image:
                    image.load()
            except Exception:  # whatever a damaged picture raises
                return False
    return True


def _characters(line, row, factor, left, top, page):
    """The glyphs of an OCR line as pdfplumber characters."""
    size = line.size * factor
    for text, start, end in line.glyphs:
        if line.direction:
            low, high = sorted((top + start * factor, top + end * factor))
            base = left + line.baseline * factor
            x0, x1 = (base - 0.8 * size, base + 0.2 * size) if line.direction == 1 else (base - 0.2 * size, base + 0.8 * size)
            matrix = (0, line.direction, -line.direction, 0, base, page.height - (high if line.direction == 1 else low))
        else:
            x0, x1 = left + start * factor, left + end * factor
            base = top + line.baseline * factor
            low, high = base - 0.8 * row * factor, base + 0.2 * row * factor
            matrix = (1, 0, 0, 1, x0, page.height - base)
        yield _object("char", x0, low, x1, high, page, text=text, size=size, fontname="OCR-Bold" if line.bold else "OCR",
                      upright=not line.direction, matrix=matrix, adv=x1 - x0, non_stroking_color=(0,), stroking_color=(0,))


def _rule(x0, top, x1, bottom, page):
    return _object("line", x0, top, x1, bottom, page, linewidth=1, stroke=True, fill=False,
                   stroking_color=(0,), non_stroking_color=(0,), pts=[(x0, top), (x1, bottom)])


def _object(kind, x0, top, x1, bottom, page, **more):
    return {"object_type": kind, "page_number": page.page_number, "x0": x0, "x1": x1, "top": top, "bottom": bottom,
            "doctop": page.initial_doctop + top, "y0": page.height - bottom, "y1": page.height - top,
            "width": x1 - x0, "height": bottom - top, **more}
