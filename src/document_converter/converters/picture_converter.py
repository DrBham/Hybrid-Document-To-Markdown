"""Picture files: the text OCR reads in them, then the picture itself.

Every page of the picture becomes a page of a PDF in a temporary folder, which PdfConverter reads like a scan.
"""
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

# {format of Pillow: type}, for the pictures that a browser shows: these go into the result as they are.
_MIME_TYPE_BY_FORMAT = {
    "PNG": "image/png", "JPEG": "image/jpeg", "MPO": "image/jpeg", "GIF": "image/gif", "WEBP": "image/webp",
    "BMP": "image/bmp",
}
# Not every format of Pillow: it hands PostScript, whatever the name of the file, to a Ghostscript in the current
# folder or on PATH.
_READABLE_FORMATS = ("PNG", "JPEG", "GIF", "WEBP", "BMP", "TIFF", "JPEG2000")
MAX_PIXELS = 150_000_000  # a larger picture is refused
MAX_READ_SIDE, MAX_READ_PIXELS = 6000, 16_000_000  # a picture over these is made smaller for reading
PDF_POINTS_PER_PIXEL = 0.36  # 200 dots to the inch
DAMAGED_MESSAGE = (
    "This picture is damaged or incomplete. Try a fresh copy, or open it in a picture viewer and save it again.")
# What Pillow raises on damaged data. UnsupportedSource is a ValueError too, so that one is left out.
_DAMAGED_DATA_ERRORS = (OSError, SyntaxError, EOFError, IndexError, TypeError, OverflowError, struct.error, zlib.error)
TOO_LARGE_MESSAGE = "This picture is too large. Save a smaller copy and convert again."


class PictureConverter(BaseConverter):
    def __init__(self, options):
        self.options = options

    def convert(self, file_path):
        from PIL import Image, ImageFile
        from .pdf_converter import PdfConverter

        notes = []
        with TemporaryDirectory(prefix="hybrid-picture-") as folder, warnings.catch_warnings():
            warnings.simplefilter("ignore", Image.DecompressionBombWarning)
            pdf_path = Path(folder) / "picture.pdf"
            try:
                mime_type, page_count, page_pictures = self._write_as_pdf(file_path, pdf_path, notes)
            except _DAMAGED_DATA_ERRORS:
                # Show and read what is there of a picture that breaks off.
                notes = ["This picture is damaged or incomplete; what could be read of it is below."]
                loads_truncated, ImageFile.LOAD_TRUNCATED_IMAGES = ImageFile.LOAD_TRUNCATED_IMAGES, True
                try:
                    mime_type, page_count, page_pictures = self._write_as_pdf(file_path, pdf_path, notes)
                except _DAMAGED_DATA_ERRORS as error:
                    raise UnsupportedSource(DAMAGED_MESSAGE) from error
                finally:
                    ImageFile.LOAD_TRUNCATED_IMAGES = loads_truncated
            result = PdfConverter(replace(self.options, pdf_mode="images", pdf_columns="auto")).convert(pdf_path)
        if mime_type:
            page_pictures = [(file_path.read_bytes(), mime_type)]
        text = result.markdown
        if page_count == 1:  # the only page needs no mark
            text = re.sub(r"\A(?:<!-- Page 1 -->|## Page 1)\n\n", "", text)
        images = tuple(
            InlineImage(slot.token, *page_pictures[slot.page - 1],
                        "Picture" if page_count == 1 else f"Page {slot.page}")
            for slot in result.page_media_slots)
        return ConversionResult(file_path, file_path.suffix.lower()[1:], text, (*notes, *result.warnings), images)

    def _write_as_pdf(self, file_path, pdf_path, notes):
        """Write the pages of a picture as a PDF.

        Returns (its type when a browser shows the file itself, its page count, else a PNG of every page as
        (bytes, type)). Warnings for the user are added to ``notes``.
        """
        from PIL import Image
        try:
            with Image.open(file_path, formats=_READABLE_FORMATS) as picture:
                mime_type = _MIME_TYPE_BY_FORMAT.get(picture.format)
                # An animation is one picture; a TIFF holds the pages of a document.
                page_count = 1 if mime_type else _count_pages(picture, self.options.max_pdf_pages)
                # An MPO is a photo with helper pictures, which Pillow calls an animation too.
                if mime_type and picture.format != "MPO" and getattr(picture, "is_animated", False):
                    notes.append("This picture is an animation: only the text of its first frame was read.")
                pages = _read_frames(picture, page_count, notes)
                page_pictures = _write_pdf(pdf_path, pages, None if mime_type else [])
                return mime_type, page_count, page_pictures
        except (Image.DecompressionBombError, MemoryError) as error:
            raise UnsupportedSource(TOO_LARGE_MESSAGE) from error
        except ValueError as error:
            if isinstance(error, UnsupportedSource):
                raise
            raise OSError("damaged picture") from error


def _count_pages(picture, max_pages):
    """The pages of a TIFF, with the first damaged one. Pillow alone takes a minute to count 100,000 empty ones."""
    for number in range(max_pages + 1):
        try:
            picture.seek(number)
        except EOFError:
            picture.seek(0)
            return number
        except (*_DAMAGED_DATA_ERRORS, ValueError):
            picture.seek(0)
            return number + 1
    raise UnsupportedSource(f"This picture has more than {max_pages} pages. Split it into smaller files.")


def _read_frames(picture, page_count, notes):
    """Yield every page of a picture, set upright and on white, small enough to read."""
    from PIL import ImageOps
    for number in range(page_count):
        try:
            if number:
                picture.seek(number)
            if picture.width * picture.height > MAX_PIXELS:
                raise UnsupportedSource(TOO_LARGE_MESSAGE)
            picture.draft("RGB", (4000, 4000))  # a large JPEG is read at a half or quarter of its size
            with suppress(OSError, SyntaxError, ValueError, struct.error):
                picture.getexif()  # damaged Exif data fails only the first time; the photo itself is sound
            page = ImageOps.exif_transpose(picture)
            page.load()
        except (*_DAMAGED_DATA_ERRORS, ValueError):
            if not number:
                raise
            notes.append(f"Page {number + 1} and the pages after it are damaged and were left out.")
            return
        page = _reduce_to_8_bits(page)  # one step at a time: the larger picture is freed before the next
        page = _shrink(page)
        page = _simplify_colors(page)
        yield page


def _reduce_to_8_bits(page):
    """A page of 16-bit, 32-bit or floating-point greys with 256 greys; any other page as it is."""
    if page.mode.startswith("I;16"):  # Pillow would cut these to white
        return page.point(lambda value: value / 256).convert("L")
    if page.mode in {"I", "F"}:  # their numbers have no fixed range
        low, high = page.getextrema()
        scale = 255 / (high - low) if high > low else 1
        return page.point(lambda value: value * scale - low * scale).convert("L")
    return page


def _shrink(page):
    """A page no larger than what is read; one of black and white only is left to _write_pdf."""
    from PIL import Image
    shrink = max(1, max(page.size) / MAX_READ_SIDE, math.sqrt(page.width * page.height / MAX_READ_PIXELS))
    if shrink <= 1 or page.mode == "1":
        return page
    if page.mode == "P":  # colors of a palette cannot be mixed
        page = page.convert("RGBA" if "transparency" in page.info else "RGB")
    size = max(1, round(page.width / shrink)), max(1, round(page.height / shrink))
    return page.resize(size, Image.Resampling.BOX)


def _simplify_colors(page):
    """A page in black and white, grey or RGB, without transparency."""
    from PIL import Image
    if "A" in page.mode or "transparency" in page.info:
        page = page.convert("RGBA")
        on_paper = Image.alpha_composite(Image.new("RGBA", page.size, "white"), page).convert("RGB")
        if on_paper.convert("L").getextrema()[0] > 200:  # light drawing made for a dark ground
            on_paper = Image.alpha_composite(Image.new("RGBA", page.size, "black"), page).convert("RGB")
        return on_paper
    return page if page.mode in {"1", "L", "RGB"} else page.convert("RGB")


def _write_pdf(path, pages, page_pictures):
    """Write each picture as one PDF page; returns ``page_pictures``, with a PNG of each added unless it is None."""
    from PIL import Image
    objects = [b"<</Type/Catalog/Pages 2 0 R>>", b""]  # the second, the list of pages, follows at the end
    page_references = []
    for page in pages:
        if page_pictures is not None:
            png = BytesIO()
            page.save(png, "PNG")
            page_pictures.append((png.getvalue(), "image/png"))
        if page.mode == "1":
            page = page.convert("L")
            page.thumbnail((MAX_READ_SIDE, MAX_READ_SIDE), Image.Resampling.BOX)
        width, height = (max(3, side * PDF_POINTS_PER_PIXEL) for side in page.size)
        draw_commands = b"q %.3f 0 0 %.3f 0 0 cm /P Do Q" % (width, height)
        page_number = len(objects) + 1  # of the PDF object; its contents and its picture follow
        page_references.append(b"%d 0 R" % page_number)
        objects += [
            b"<</Type/Page/Parent 2 0 R/MediaBox[0 0 %.3f %.3f]/Resources<</XObject<</P %d 0 R>>>>/Contents %d 0 R>>"
            % (width, height, page_number + 2, page_number + 1),
            b"<</Length %d>>stream\n%s\nendstream" % (len(draw_commands), draw_commands),
            _build_image_object(page),
        ]
    objects[1] = b"<</Type/Pages/Count %d/Kids[%s]>>" % (len(page_references), b" ".join(page_references))
    path.write_bytes(join_pdf_objects(objects))
    return page_pictures


def join_pdf_objects(objects: list[bytes]) -> bytes:
    """A PDF file with these objects, numbered from 1; the first is its catalog."""
    file = BytesIO()
    file.write(b"%PDF-1.4\n")
    offsets = []
    for number, content in enumerate(objects, 1):
        offsets.append(file.tell())
        file.write(b"%d 0 obj\n%s\nendobj\n" % (number, content))
    xref_offset = file.tell()
    file.write(b"xref\n0 %d\n0000000000 65535 f \n" % (len(objects) + 1))
    file.write(b"".join(b"%010d 00000 n \n" % offset for offset in offsets))
    file.write(b"trailer<</Size %d/Root 1 0 R>>\nstartxref\n%d\n%%%%EOF" % (len(objects) + 1, xref_offset))
    return file.getvalue()


def _build_image_object(page):
    data = zlib.compress(page.tobytes(), 1)
    color_space = b"/DeviceGray" if page.mode == "L" else b"/DeviceRGB"
    return (b"<</Type/XObject/Subtype/Image/Width %d/Height %d/ColorSpace%s/BitsPerComponent 8"
            b"/Filter/FlateDecode/Length %d>>stream\n%s\nendstream") % (*page.size, color_space, len(data), data)
