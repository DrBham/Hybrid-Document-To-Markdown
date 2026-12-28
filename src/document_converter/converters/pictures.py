"""Picture files: the text OCR reads in them, then the picture itself."""
from __future__ import annotations

from contextlib import suppress
from dataclasses import replace
from io import BytesIO
import math
from pathlib import Path
import re
import struct
from tempfile import TemporaryDirectory
import warnings
import zlib

from ..core.base_converter import BaseConverter
from ..core.models import ConversionResult, InlineImage, UnsupportedSource

_SHOWN = {"PNG": "image/png", "JPEG": "image/jpeg", "MPO": "image/jpeg", "GIF": "image/gif", "WEBP": "image/webp", "BMP": "image/bmp"}
# Not every format of Pillow: it hands PostScript, whatever the name of the file, to a Ghostscript in the current folder or on PATH.
_FORMATS = ("PNG", "JPEG", "GIF", "WEBP", "BMP", "TIFF", "JPEG2000")
MAX_PIXELS = 150_000_000
MAX_SIDE, READ_PIXELS = 6000, 16_000_000  # what is left of a larger picture for reading
DAMAGED = "This picture is damaged or incomplete. Try a fresh copy, or open it in a picture viewer and save it again."
# What Pillow raises on damaged data. UnsupportedSource is a ValueError too, so that one is left out.
_BROKEN = (OSError, SyntaxError, EOFError, IndexError, TypeError, OverflowError, struct.error, zlib.error)
TOO_LARGE = "This picture is too large. Save a smaller copy and convert again."


class PictureConverter(BaseConverter):
    def __init__(self, options):
        self.options = options

    def convert(self, file_path):
        from PIL import Image, ImageFile
        from .layout_pdf import LayoutPdfConverter

        notes = []
        with TemporaryDirectory(prefix="hybrid-picture-") as folder, warnings.catch_warnings():
            warnings.simplefilter("ignore", Image.DecompressionBombWarning)
            pdf = Path(folder) / "picture.pdf"
            try:
                shown, count, originals = self._prepare(file_path, pdf, notes)
            except _BROKEN:
                # Show and read what is there of a picture that breaks off.
                notes = ["This picture is damaged or incomplete; what could be read of it is below."]
                before, ImageFile.LOAD_TRUNCATED_IMAGES = ImageFile.LOAD_TRUNCATED_IMAGES, True
                try:
                    shown, count, originals = self._prepare(file_path, pdf, notes)
                except _BROKEN as exc:
                    raise UnsupportedSource(DAMAGED) from exc
                finally:
                    ImageFile.LOAD_TRUNCATED_IMAGES = before
            result = LayoutPdfConverter(replace(self.options, pdf_mode="images", pdf_columns="auto")).convert(pdf)
        if shown:
            originals = [(file_path.read_bytes(), shown)]
        text = result.markdown
        if count == 1:  # the only page needs no mark
            text = re.sub(r"\A(?:<!-- Page 1 -->|## Page 1)\n\n", "", text)
        images = tuple(InlineImage(slot.token, *originals[slot.page - 1], "Picture" if count == 1 else f"Page {slot.page}")
                       for slot in result.page_media_slots)
        return ConversionResult(file_path, file_path.suffix.lower()[1:], text, (*notes, *result.warnings), images)

    def _prepare(self, file_path, pdf, notes):
        """Write the pages of a picture as a PDF; returns its type for browsers, its page count and pictures to show."""
        from PIL import Image
        try:
            with Image.open(file_path, formats=_FORMATS) as picture:
                shown = _SHOWN.get(picture.format)
                # An animation is one picture; a TIFF holds the pages of a document.
                count = 1 if shown else _pages(picture, self.options.max_pdf_pages)
                if shown and picture.format != "MPO" and getattr(picture, "is_animated", False):  # an MPO is a photo with helper pictures
                    notes.append("This picture is an animation: only the text of its first frame was read.")
                return shown, count, _write_pdf(pdf, _frames(picture, count, notes), None if shown else [])
        except (Image.DecompressionBombError, MemoryError) as exc:
            raise UnsupportedSource(TOO_LARGE) from exc
        except ValueError as exc:
            if isinstance(exc, UnsupportedSource):
                raise
            raise OSError("damaged picture") from exc


def _pages(picture, most):
    """The pages of a TIFF, with the first damaged one. Pillow alone takes a minute to count 100,000 empty ones."""
    for number in range(most + 1):
        try:
            picture.seek(number)
        except EOFError:
            picture.seek(0)
            return number
        except (*_BROKEN, ValueError):
            picture.seek(0)
            return number + 1
    raise UnsupportedSource(f"This picture has more than {most} pages. Split it into smaller files.")


def _frames(picture, count, notes):
    """Every page of a picture, set upright and on white, small enough to read."""
    from PIL import Image, ImageOps
    for number in range(count):
        try:
            if number:
                picture.seek(number)
            if picture.width * picture.height > MAX_PIXELS:
                raise UnsupportedSource(TOO_LARGE)
            picture.draft("RGB", (4000, 4000))  # a large JPEG is read at a half or quarter of its size
            with suppress(OSError, SyntaxError, ValueError, struct.error):
                picture.getexif()  # damaged notes about a photo fail only once; the photo itself is sound
            page = ImageOps.exif_transpose(picture)
            page.load()
        except (*_BROKEN, ValueError):
            if not number:
                raise
            notes.append(f"Page {number + 1} and the pages after it are damaged and were left out.")
            return
        if page.mode.startswith("I;16"):  # Pillow would cut these to white
            page = page.point(lambda value: value / 256).convert("L")
        elif page.mode in {"I", "F"}:  # their numbers have no fixed range
            low, high = page.getextrema()
            scale = 255 / (high - low) if high > low else 1
            page = page.point(lambda value: value * scale - low * scale).convert("L")
        shrink = max(1, max(page.size) / MAX_SIDE, math.sqrt(page.width * page.height / READ_PIXELS))
        if shrink > 1 and page.mode != "1":
            if page.mode == "P":
                page = page.convert("RGBA" if "transparency" in page.info else "RGB")
            page = page.resize((max(1, round(page.width / shrink)), max(1, round(page.height / shrink))), Image.Resampling.BOX)
        if "A" in page.mode or "transparency" in page.info:
            page = page.convert("RGBA")
            paper = Image.alpha_composite(Image.new("RGBA", page.size, "white"), page).convert("RGB")
            if paper.convert("L").getextrema()[0] > 200:  # light drawing made for a dark ground
                paper = Image.alpha_composite(Image.new("RGBA", page.size, "black"), page).convert("RGB")
            page = paper
        elif page.mode not in {"1", "L", "RGB"}:
            page = page.convert("RGB")
        yield page


def _write_pdf(path, pages, originals):
    """Write each picture as one PDF page, 200 dots to the inch; keeps a PNG of each when a list is given."""
    from PIL import Image
    objects = [b"<</Type/Catalog/Pages 2 0 R>>", b""]
    kids = []
    for page in pages:
        if originals is not None:
            data = BytesIO()
            page.save(data, "PNG")
            originals.append((data.getvalue(), "image/png"))
        if page.mode == "1":
            page = page.convert("L")
            page.thumbnail((MAX_SIDE, MAX_SIDE), Image.Resampling.BOX)
        width, height = (max(3, side * 0.36) for side in page.size)
        draw = b"q %.3f 0 0 %.3f 0 0 cm /P Do Q" % (width, height)
        first = len(objects) + 1
        kids.append(b"%d 0 R" % first)
        objects += [
            b"<</Type/Page/Parent 2 0 R/MediaBox[0 0 %.3f %.3f]/Resources<</XObject<</P %d 0 R>>>>/Contents %d 0 R>>" % (
                width, height, first + 2, first + 1),
            b"<</Length %d>>stream\n%s\nendstream" % (len(draw), draw),
            _picture_object(page),
        ]
    objects[1] = b"<</Type/Pages/Count %d/Kids[%s]>>" % (len(kids), b" ".join(kids))
    with open(path, "wb") as file:
        file.write(b"%PDF-1.4\n")
        places = []
        for number, content in enumerate(objects, 1):
            places.append(file.tell())
            file.write(b"%d 0 obj\n%s\nendobj\n" % (number, content))
        start = file.tell()
        file.write(b"xref\n0 %d\n0000000000 65535 f \n" % (len(objects) + 1))
        file.write(b"".join(b"%010d 00000 n \n" % place for place in places))
        file.write(b"trailer<</Size %d/Root 1 0 R>>\nstartxref\n%d\n%%%%EOF" % (len(objects) + 1, start))
    return originals


def _picture_object(page):
    data = zlib.compress(page.tobytes(), 1)
    space = b"/DeviceGray" if page.mode == "L" else b"/DeviceRGB"
    return b"<</Type/XObject/Subtype/Image/Width %d/Height %d/ColorSpace%s/BitsPerComponent 8/Filter/FlateDecode/Length %d>>stream\n%s\nendstream" % (
        *page.size, space, len(data), data)
