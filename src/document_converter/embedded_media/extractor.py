"""Takes the pictures out of Word, PowerPoint, Excel and PDF files and writes them into a folder."""

from __future__ import annotations

import math
import re
import posixpath
import zlib
from collections.abc import Callable
from ctypes import create_string_buffer
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from typing import Any
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile, ZipFile
from ..converters.office_structure import parse_xml
from ..core import progress
from ..core.models import PageMediaSlot
from ..core.options import ConversionOptions
from ..core.markdown_escaping import description_without_path


SUPPORTED_IMAGE_FORMATS = frozenset(
    {".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp", ".tif", ".tiff", ".svg"}
)
_DAMAGED_PART_ERRORS = (ParseError, BadZipFile, zlib.error, EOFError)
_RELATIONSHIP_ATTRIBUTE = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

# The longest side of a scanned page in pixels: black and white needs more of them to stay readable, and stays small.
_MAX_SCAN_SIDE = 2000
_MAX_BLACK_AND_WHITE_SCAN_SIDE = 3500
# A picture counts as upright when its matrix turns or slants it less than this share of its width.
_MAX_SLANT = 0.05
_SMALLEST_PICTURE_POINTS = 5
# A chart or diagram made of lines is drawn with so many pixels per point, and no larger than this.
_DRAWING_SCALE = 3
_MAX_DRAWING_SIDE = 1600
_DRAWING_MARGIN = 3  # points; letters reach a little over their boxes
_MAX_TAG_CHILDREN = 2000
_MAX_TAGS = 5000
_MAX_TAG_DEPTH = 50
# What PDFium writes when it takes out a picture; the ending depends on how the picture is stored.
_ENDINGS_OF_EXTRACTED_PICTURES = (".jpg", ".jp2", ".png")


@dataclass(frozen=True, slots=True)
class ExtractedImage:
    """A picture in the folder; page and bbox say where a PDF shows it, in points from the top left corner."""

    path: Path
    context: str  # what the picture shows, or where it comes from
    page: int | None = None
    bbox: tuple[float, float, float, float] | None = None


def _save_scanned_page(page, path_without_ending: Path, max_pixels: int) -> Path | None:
    """Write a scanned page as one small picture; None when PDFium cannot draw it.

    A page that is one JPEG keeps the bytes of the scanner, black and white stays that.
    """
    import pypdfium2 as pdfium
    import pypdfium2.raw as raw
    from ..converters.pdf_scans import are_pictures_safe

    jpeg_path, png_path = path_without_ending.with_suffix(".jpg"), path_without_ending.with_suffix(".png")
    try:
        if not are_pictures_safe(page):
            return None
        pictures = list(page.get_objects(filter=[raw.FPDF_PAGEOBJ_IMAGE]))
        is_one_jpeg = (len(pictures) == 1 and pictures[0].get_filters() == ["DCTDecode"] and not page.get_rotation()
                       and _is_upright(pictures[0]) and math.prod(pictures[0].get_px_size()) <= max_pixels)
        if is_one_jpeg:
            pictures[0].extract(path_without_ending)
            return jpeg_path
        black_and_white = bool(pictures) and all(
            picture.get_metadata().bits_per_pixel == 1 for picture in pictures)
        width, height = page.get_size()
        longest_side = max((max(picture.get_px_size()) for picture in pictures), default=_MAX_SCAN_SIDE)
        longest_side = min(longest_side, _MAX_BLACK_AND_WHITE_SCAN_SIDE if black_and_white else _MAX_SCAN_SIDE)
        scale = min(longest_side / max(width, height), math.sqrt(max_pixels / (width * height)))
        bitmap = page.render(scale=scale)
        try:
            picture = bitmap.to_pil()
            if black_and_white:
                picture = picture.convert("L").point(lambda value: 255 * (value > 127)).convert("1")
                picture.save(png_path)
                return png_path
            picture.convert("RGB").save(jpeg_path, quality=80)
            return jpeg_path
        finally:
            bitmap.close()
    except (pdfium.PdfiumError, OSError, ValueError):
        return None


def _is_upright(picture_or_form) -> bool:
    """Whether it stands on the page neither turned nor mirrored nor slanted."""
    a, b, c, d, *_place = picture_or_form.get_matrix().get()
    return a > 0 and d > 0 and abs(b) + abs(c) < _MAX_SLANT * a


def _read_figure_descriptions(page, raw) -> dict[int, str]:
    """{number of the marked content: description} of the figures on a page of a tagged PDF."""
    tree = raw.FPDF_StructTree_GetForPage(page)
    descriptions: dict[int, str] = {}
    if not tree:
        return descriptions
    try:
        root_count = min(raw.FPDF_StructTree_CountChildren(tree), _MAX_TAG_CHILDREN)
        to_visit = [(raw.FPDF_StructTree_GetChildAtIndex(tree, index), "", 0) for index in range(root_count)]
        for _ in range(_MAX_TAGS):  # a damaged tree can lead in circles
            if not to_visit:
                break
            element, description, depth = to_visit.pop()
            if not element or depth > _MAX_TAG_DEPTH:
                continue
            description = _read_alternative_text(element, raw) or description
            if description:
                id_count = min(raw.FPDF_StructElement_GetMarkedContentIdCount(element), _MAX_TAG_CHILDREN)
                for index in range(id_count):
                    content_id = raw.FPDF_StructElement_GetMarkedContentIdAtIndex(element, index)
                    descriptions[content_id] = description
            child_count = min(raw.FPDF_StructElement_CountChildren(element), _MAX_TAG_CHILDREN)
            to_visit += ((raw.FPDF_StructElement_GetChildAtIndex(element, index), description, depth + 1)
                         for index in range(child_count))
    finally:
        raw.FPDF_StructTree_Close(tree)
    return descriptions


def _read_alternative_text(element, raw) -> str:
    byte_count = raw.FPDF_StructElement_GetAltText(element, None, 0)
    if not 2 < byte_count < 4000:  # two bytes are the end mark alone
        return ""
    buffer = create_string_buffer(byte_count)
    raw.FPDF_StructElement_GetAltText(element, buffer, byte_count)
    text = buffer.raw.decode("utf-16-le", "ignore").replace("\0", " ")
    return " ".join(description_without_path(text).split())


def _bounds_on_page(picture) -> tuple[float, float, float, float]:
    """Left, bottom, right and top of a picture on its page; inside a form PDFium counts in the units of the form."""
    bounds, form = picture.get_bounds(), picture.container
    while form is not None:
        bounds, form = form.get_matrix().on_rect(*bounds), form.container
    return bounds


def _to_layout_box(page, left, bottom, right, top) -> tuple[float, float, float, float]:
    """The same place as the layout reader counts it: on the turned page, from the top, cropped parts included."""
    x0, y0, x1, y1 = page.get_mediabox()
    rotation = page.get_rotation()
    if rotation == 90:
        return bottom, left, top, right
    if rotation == 180:
        return x0 + x1 - right, bottom, x0 + x1 - left, top
    if rotation == 270:
        return y0 + y1 - top, x0 + x1 - right, y0 + y1 - bottom, x0 + x1 - left
    return left, y0 + y1 - top, right, y0 + y1 - bottom


def _is_stored_as_shown(picture, page) -> bool:
    """Whether the bytes of the file are the picture that the page shows: an upright photo in RGB or grey."""
    if picture.get_filters() != ["DCTDecode"] or not _is_upright(picture) or page.get_rotation():
        return False
    form = picture.container
    while form is not None:
        if not _is_upright(form):
            return False
        form = form.container
    stored, shown = picture.get_bitmap(), picture.get_bitmap(render=True, scale_to_original=False)
    from PIL import Image

    try:  # a mask, /Decode or CMYK changes the look
        if stored.n_channels == 4 and stored.mode == "BGRA":
            return False
        stored.to_pil()  # raises when Pillow cannot read this form of picture
        shown_picture = shown.to_pil()
        if "A" in shown_picture.mode:
            lowest_opacity = shown_picture.getchannel("A").resize((8, 8)).getextrema()[0]
            if lowest_opacity < 250:
                return False
        with Image.open(BytesIO(bytes(picture.get_data()))) as jpeg:
            return jpeg.mode != "CMYK"
    finally:
        stored.close()
        shown.close()


def _can_be_drawn_in_full_size(picture) -> bool:
    """False for a colour run of a few pixels stretched over the page: it would grow to hundreds of megabytes."""
    pixel_width, pixel_height = picture.get_px_size()
    a, b, c, d, *_place = picture.get_matrix().get()
    shown_width, shown_height = math.hypot(a, b) or 1, math.hypot(c, d) or 1
    scale = max(pixel_width / shown_width, pixel_height / shown_height)
    return scale ** 2 * shown_width * shown_height < 4 * pixel_width * pixel_height


def _bitmap_to_picture(bitmap, page):
    """The rendered picture, turned as the page is shown; clear parts stay clear."""
    picture = bitmap.to_pil()
    has_clear_parts = "A" in picture.mode and picture.getchannel("A").getextrema()[0] < 255
    picture = picture.convert("RGBA" if has_clear_parts else "RGB")
    rotation = page.get_rotation()
    return picture.rotate(-rotation, expand=True) if rotation else picture


def _save_rendered_picture(picture, path_without_ending: Path, is_photo: bool) -> None:
    """A rendered picture always has three colours; without this a grey scan or a photo grows many times."""
    from PIL import Image, ImageChops

    if is_photo and picture.mode == "RGBA":  # the page behind it is white
        picture = Image.alpha_composite(Image.new("RGBA", picture.size, "white"), picture).convert("RGB")
    if picture.mode == "RGB":
        red, green, blue = picture.split()
        is_grey = (not ImageChops.difference(red, green).getbbox()
                   and not ImageChops.difference(green, blue).getbbox())
        if is_grey:
            picture = red
    if is_photo:
        picture.save(path_without_ending.with_suffix(".jpg"), format="JPEG", quality=90)
    else:
        picture.save(path_without_ending.with_suffix(".png"), format="PNG")


def _numbers_as_numbers(name: str) -> list:
    """Sorting key that puts slide2 before slide10."""
    return [int(part) if part.isdigit() else part for part in re.split(r"(\d+)", name)]


def _find_picture_owners(archive: ZipFile, pictures: list[str]) -> dict[str, list[str]]:
    """{picture: parts of the document that show it}, in the order of the document."""
    owners: dict[str, list[str]] = {}
    names = archive.namelist()
    for relationships_name in sorted(names, key=_numbers_as_numbers):
        if not relationships_name.endswith(".rels") or "/_rels/" not in relationships_name:
            continue
        folder, file_name = relationships_name.rsplit("/_rels/", 1)
        owner = folder + "/" + file_name.removesuffix(".rels")
        if owner not in names:
            continue
        # A damaged part costs its pictures their place in the order, and nothing else.
        try:
            relationships = parse_xml(archive.read(relationships_name))
        except _DAMAGED_PART_ERRORS:
            continue
        picture_by_id = {}
        for relationship in relationships:
            if relationship.get("TargetMode") == "External":
                continue
            target = posixpath.normpath(posixpath.join(folder, relationship.get("Target", ""))).lstrip("/")
            if target in pictures:
                picture_by_id[relationship.get("Id")] = target
        if not picture_by_id:
            continue
        try:
            owner_xml = parse_xml(archive.read(owner))
        except _DAMAGED_PART_ERRORS:
            continue
        for element in owner_xml.iter():
            for name, value in element.attrib.items():
                if name.startswith(_RELATIONSHIP_ATTRIBUTE) and value in picture_by_id:
                    owners.setdefault(picture_by_id[value], []).append(owner)
    return owners


class DocumentImageExtractor:
    """Writes the pictures of a document into a folder; the pages of a PDF as whole pictures when the options say so."""

    _MEDIA_FOLDERS = {
        ".docx": "word/media/",
        ".pptx": "ppt/media/",
        ".xlsx": "xl/media/",
    }

    def __init__(
        self,
        pdf_renderer: Callable[[Path, Path], tuple[ExtractedImage, ...]] | None = None,
        *, options: ConversionOptions | None = None,
    ):
        self.options = options or ConversionOptions()
        self._pdf_renderer = pdf_renderer or self._extract_from_pdf
        # Media left out of the last extract(); the text is still converted.
        self.warnings: list[str] = []
        self.scanned_pages: set[int] = set()  # pages of a PDF that go out as one picture
        self.drawings: list[PageMediaSlot] = []  # charts and diagrams made of lines that go out as pictures
        self._written_bytes = 0

    def extract(self, source: Path, output_directory: Path) -> tuple[ExtractedImage, ...]:
        self.warnings = []
        suffix = source.suffix.lower()
        output_directory.mkdir(parents=True, exist_ok=True)
        if suffix == ".pdf":
            if self.options.pdf_mode == "text":
                return ()
            return self._pdf_renderer(source, output_directory)
        media_folder = self._MEDIA_FOLDERS.get(suffix)
        if media_folder is None:
            return ()
        return self._extract_from_office_file(source, output_directory, media_folder)

    def _extract_from_office_file(
        self,
        source: Path,
        output_directory: Path,
        media_folder: str,
    ) -> tuple[ExtractedImage, ...]:
        try:
            with ZipFile(source) as archive:
                self._check_archive_size(archive)
                pictures = sorted(
                    name
                    for name in archive.namelist()
                    if name.lower().startswith(media_folder)
                    and Path(name).suffix.lower() in SUPPORTED_IMAGE_FORMATS
                )
                owners = _find_picture_owners(archive, pictures)
                in_document_order = [*owners, *(name for name in pictures if name not in owners)]
                extracted = []
                for number, name in enumerate(in_document_order, start=1):
                    image = self._write_office_picture(archive, name, number, output_directory, owners.get(name, []))
                    if image is not None:
                        extracted.append(image)
                return tuple(extracted)
        except BadZipFile as exc:
            raise ValueError(f"invalid {source.suffix.upper()} container") from exc

    def _check_archive_size(self, archive: ZipFile) -> None:
        entries = archive.infolist()
        if (len(entries) > self.options.max_archive_entries
                or sum(entry.file_size for entry in entries) > self.options.max_uncompressed_bytes):
            raise ValueError("Archive exceeds extraction budget")

    def _write_office_picture(self, archive: ZipFile, name: str, number: int, output_directory: Path,
                              owners: list[str]) -> ExtractedImage | None:
        original_name = Path(name).name
        # Shortened, because a longer name than Windows takes would cost the whole document.
        safe_name = re.sub(r"[^A-Za-z0-9._-]", "_", original_name)[-80:]
        try:
            data = archive.read(name)
        except _DAMAGED_PART_ERRORS:
            self.warnings.append(f"A picture is damaged and was left out: {safe_name}")
            return None
        path = output_directory / f"{number:04d}-{safe_name}"
        path.write_bytes(data)
        shown_in = " — " + ", ".join(dict.fromkeys(owners)) if owners else ""
        return ExtractedImage(path, f"Embedded image: {original_name}{shown_in}")

    def _extract_from_pdf(
        self,
        source: Path,
        output_directory: Path,
    ) -> tuple[ExtractedImage, ...]:
        try:
            import pypdfium2 as pdfium
        except ImportError as exc:
            raise RuntimeError(
                "PDF page embedding requires the installed PDF runtime"
            ) from exc

        document: Any = pdfium.PdfDocument(str(source))
        extracted: list[ExtractedImage] = []
        self._written_bytes = 0
        try:
            if len(document) > self.options.max_pdf_pages:
                raise ValueError("PDF exceeds max_pdf_pages")
            for page_number in range(1, len(document) + 1):
                try:
                    page = document[page_number - 1]
                except pdfium.PdfiumError:
                    self.warnings.append(f"PDF page {page_number} could not be loaded; its images were left out.")
                    continue
                try:
                    if self.options.pdf_mode == "images":
                        extracted += self._extract_page_pictures(page, page_number, output_directory)
                        extracted += self._render_drawings(page, page_number, output_directory)
                    else:
                        extracted += self._render_whole_page(page, page_number, output_directory)
                finally:
                    page.close()
        finally:
            document.close()
        return tuple(extracted)

    def _render_whole_page(self, page, page_number: int, output_directory: Path) -> list[ExtractedImage]:
        width, height = page.get_size()
        if math.ceil(width * 2) * math.ceil(height * 2) > self.options.max_page_pixels:
            self.warnings.append(f"PDF page {page_number} is too large to show as a picture.")
            return []
        path = output_directory / f"page-{page_number:04d}.png"
        bitmap = page.render(scale=2)
        try:
            picture = bitmap.to_pil()
            try:
                picture.save(path, format="PNG")
            finally:
                picture.close()
        finally:
            bitmap.close()
        self._written_bytes += path.stat().st_size
        if self._written_bytes > self.options.max_uncompressed_bytes:
            raise ValueError("Rendered PDF exceeds media budget")
        return [ExtractedImage(path, f"Rendered PDF page {page_number}", page_number)]

    def _render_drawings(self, page, page_number: int, output_directory: Path) -> list[ExtractedImage]:
        """Pictures of the parts of a page that show a chart or a diagram made of lines."""
        import pypdfium2 as pdfium
        from ..converters.pdf_scans import are_pictures_safe

        drawings = [slot for slot in self.drawings if slot.page == page_number and slot.bbox]
        if not drawings or not are_pictures_safe(page):
            return []
        left, top, right, bottom = _to_layout_box(page, *page.get_cropbox())
        extracted = []
        for number, drawing in enumerate(drawings, 1):
            progress.still_working()
            x0, y0, x1, y1 = drawing.bbox
            label = f"PDF page {page_number}, drawing {number}"
            path_without_ending = output_directory / f"page-{page_number:04d}-drawing-{number:04d}"
            cut_off = tuple(max(0, distance - _DRAWING_MARGIN)
                            for distance in (x0 - left, bottom - y1, right - x1, y0 - top))
            scale = min(_DRAWING_SCALE, _MAX_DRAWING_SIDE / max(x1 - x0, y1 - y0))
            try:
                _save_rendered_picture(page.render(scale=scale, crop=cut_off).to_pil(), path_without_ending, is_photo=False)
            except (pdfium.PdfiumError, OSError, ValueError):
                self.warnings.append(f"{label} could not be drawn and was left out.")
                continue
            description = f"{label}: {drawing.drawing_text}" if drawing.drawing_text else label
            extracted += [ExtractedImage(path, description, page_number, drawing.bbox)
                          for path in self._keep_usable_files(path_without_ending, label)]
        return extracted

    def _extract_page_pictures(self, page, page_number: int, output_directory: Path) -> list[ExtractedImage]:
        """The pictures on a page one by one; a scanned page as one picture."""
        import pypdfium2.raw as raw

        if page_number in self.scanned_pages:
            path = _save_scanned_page(page, output_directory / f"page-{page_number:04d}", self.options.max_page_pixels)
            if path is not None:
                return [ExtractedImage(path, f"Page {page_number}", page_number)]
        pictures = list(page.get_objects(filter=[raw.FPDF_PAGEOBJ_IMAGE]))
        descriptions = _read_figure_descriptions(page, raw) if pictures else {}
        extracted = []
        for number, picture in enumerate(pictures, 1):
            label = f"PDF page {page_number}, image {number}"
            reason = self._reason_to_leave_out(picture)
            if reason:
                self.warnings.append(f"{label} {reason}")
                continue
            progress.still_working()  # one large picture takes a second to unpack
            left, bottom, right, top = _bounds_on_page(picture)
            if right - left < _SMALLEST_PICTURE_POINTS and top - bottom < _SMALLEST_PICTURE_POINTS:
                continue  # smaller than a letter: a tile of a pattern, and a page can hold thousands
            path_without_ending = output_directory / f"page-{page_number:04d}-image-{number:04d}"
            if not self._write_page_picture(picture, page, path_without_ending):
                self.warnings.append(f"{label} could not be decoded and was left out.")
                continue
            # The marks inside a form have numbers of their own.
            description = picture.container is None and descriptions.get(raw.FPDFPageObj_GetMarkedContentID(picture))
            bbox = _to_layout_box(page, left, bottom, right, top)
            extracted += [ExtractedImage(path, description or label, page_number, bbox)
                          for path in self._keep_usable_files(path_without_ending, label)]
        return extracted

    def _reason_to_leave_out(self, picture) -> str | None:
        # JPEG 2000 is never embedded, and PDFium's JPX decoder can abort the
        # process on malformed data, so skip it before anything decodes it.
        if "JPXDecode" in picture.get_filters():
            return "uses an unsupported encoding (JPEG 2000) and was left out."
        width, height = picture.get_px_size()
        if width * height > self.options.max_page_pixels:
            return "is too large and was left out."
        if self._written_bytes >= self.options.max_uncompressed_bytes:
            return "was left out: the pictures of this file are too large."
        return None

    @staticmethod
    def _write_page_picture(picture, page, path_without_ending: Path) -> bool:
        """Write a picture as it is stored, or as the page shows it when that differs; False when PDFium cannot."""
        import pypdfium2 as pdfium

        errors = (pdfium.PdfiumError, OSError, ValueError)
        try:
            if _is_stored_as_shown(picture, page):
                picture.extract(path_without_ending, fb_format="png")
                return True
        except errors:
            # Pillow cannot save some raw forms (CMYK, low bit depth);
            # PDFium's own render turns them into plain RGB.
            for ending in _ENDINGS_OF_EXTRACTED_PICTURES:
                path_without_ending.with_suffix(ending).unlink(missing_ok=True)
        try:
            bitmap = picture.get_bitmap(render=True, scale_to_original=_can_be_drawn_in_full_size(picture))
            try:
                rendered = _bitmap_to_picture(bitmap, page)
                try:
                    _save_rendered_picture(rendered, path_without_ending, "DCTDecode" in picture.get_filters())
                finally:
                    rendered.close()
            finally:
                bitmap.close()
        except errors:
            return False
        return True

    def _keep_usable_files(self, path_without_ending: Path, label: str) -> list[Path]:
        """The files that were written for a picture, without those that no viewer shows or that are too much."""
        kept = []
        for path in map(path_without_ending.with_suffix, _ENDINGS_OF_EXTRACTED_PICTURES):
            if not path.exists():
                continue
            if path.suffix.lower() not in SUPPORTED_IMAGE_FORMATS:
                self.warnings.append(f"{label} uses an unsupported encoding ({path.suffix}) and was left out.")
                continue
            byte_count = path.stat().st_size
            if self._written_bytes + byte_count > self.options.max_uncompressed_bytes:
                self.warnings.append(f"{label} was left out: the pictures of this file are too large.")
                path.unlink()
                continue
            self._written_bytes += byte_count
            kept.append(path)
        return kept
