"""Extract images from local document containers for Markdown embedding."""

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
from ..core.options import ConversionOptions
from ..core.serialization import without_path


SUPPORTED_IMAGE_FORMATS = frozenset(
    {".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp", ".tif", ".tiff", ".svg"}
)
_DAMAGE = (ParseError, BadZipFile, zlib.error, EOFError)


@dataclass(frozen=True, slots=True)
class ExtractedImage:
    path: Path
    context: str
    page: int | None = None
    bbox: tuple[float, float, float, float] | None = None


def _scanned_page(page, prefix: Path, max_pixels: int) -> Path | None:
    """Write a scanned page as one small picture; None when PDFium cannot draw it.

    A page that is one JPEG keeps the bytes of the scanner, black and white stays that.
    """
    import pypdfium2 as pdfium
    import pypdfium2.raw as raw
    from ..converters.pdf_scans import safe_pictures

    try:
        if not safe_pictures(page):
            return None
        pictures = list(page.get_objects(filter=[raw.FPDF_PAGEOBJ_IMAGE]))
        a, b, c, d, *_place = pictures[0].get_matrix().get() if pictures else (0,) * 6
        if (len(pictures) == 1 and pictures[0].get_filters() == ["DCTDecode"] and not page.get_rotation()
                and min(a, d) > 0 and abs(b) + abs(c) < 0.05 * a and math.prod(pictures[0].get_px_size()) <= max_pixels):
            pictures[0].extract(prefix)
            return prefix.with_suffix(".jpg")
        ink_only = bool(pictures) and all(picture.get_metadata().bits_per_pixel == 1 for picture in pictures)
        width, height = page.get_size()
        longest = max((max(picture.get_px_size()) for picture in pictures), default=2000)
        scale = min(longest, 3500 if ink_only else 2000) / max(width, height)
        bitmap = page.render(scale=min(scale, math.sqrt(max_pixels / (width * height))))
        try:
            picture = bitmap.to_pil()
            if ink_only:
                picture.convert("L").point(lambda value: 255 * (value > 127)).convert("1").save(prefix.with_suffix(".png"))
                return prefix.with_suffix(".png")
            picture.convert("RGB").save(prefix.with_suffix(".jpg"), quality=80)
            return prefix.with_suffix(".jpg")
        finally:
            bitmap.close()
    except (pdfium.PdfiumError, OSError, ValueError):
        return None


def _descriptions(page, raw):
    """{number of the marked content: description} of the figures on a page of a tagged PDF."""
    tree, found = raw.FPDF_StructTree_GetForPage(page), {}
    if not tree:
        return found
    try:
        todo = [(raw.FPDF_StructTree_GetChildAtIndex(tree, index), "", 0) for index in range(min(raw.FPDF_StructTree_CountChildren(tree), 2000))]
        for _ in range(5000):  # a damaged tree can lead in circles
            if not todo:
                break
            element, text, depth = todo.pop()
            if not element or depth > 50:
                continue
            size = raw.FPDF_StructElement_GetAltText(element, None, 0)
            if 2 < size < 4000:
                buffer = create_string_buffer(size)
                raw.FPDF_StructElement_GetAltText(element, buffer, size)
                text = " ".join(without_path(buffer.raw.decode("utf-16-le", "ignore").replace("\0", " ")).split()) or text
            if text:
                for index in range(min(raw.FPDF_StructElement_GetMarkedContentIdCount(element), 2000)):
                    found[raw.FPDF_StructElement_GetMarkedContentIdAtIndex(element, index)] = text
            todo += ((raw.FPDF_StructElement_GetChildAtIndex(element, index), text, depth + 1)
                     for index in range(min(raw.FPDF_StructElement_CountChildren(element), 2000)))
    finally:
        raw.FPDF_StructTree_Close(tree)
    return found


def _on_page(obj):
    """Left, bottom, right and top of a picture on its page; inside a form PDFium counts in the units of the form."""
    box, form = obj.get_bounds(), obj.container
    while form is not None:
        box, form = form.get_matrix().on_rect(*box), form.container
    return box


def _as_shown(page, left, bottom, right, top):
    """A box of the file as the layout reader counts it: on the turned page, from the top, whatever part is cropped away."""
    x0, y0, x1, y1 = page.get_mediabox()
    return {90: (bottom, left, top, right), 180: (x0 + x1 - right, bottom, x0 + x1 - left, top),
            270: (y0 + y1 - top, x0 + x1 - right, y0 + y1 - bottom, x0 + x1 - left),
            }.get(page.get_rotation(), (left, y0 + y1 - top, right, y0 + y1 - bottom))


def _as_stored(obj, page):
    """Whether the bytes of the file are the picture that the page shows: an upright photo in RGB or grey."""
    a, b, c, d, *_place = obj.get_matrix().get()
    if not (obj.get_filters() == ["DCTDecode"] and a > 0 and d > 0 and abs(b) + abs(c) < 0.05 * a and not page.get_rotation()):
        return False
    form = obj.container
    while form is not None:
        a, b, c, d, *_place = form.get_matrix().get()
        if a <= 0 or d <= 0 or abs(b) + abs(c) >= 0.05 * a:
            return False
        form = form.container
    stored, shown = obj.get_bitmap(), obj.get_bitmap(render=True, scale_to_original=False)
    from PIL import Image

    try:  # a mask, /Decode or CMYK changes the look
        if stored.n_channels == 4 and stored.mode == "BGRA":
            return False
        one, two = (bitmap.to_pil() for bitmap in (stored, shown))
        if "A" in two.mode and two.getchannel("A").resize((8, 8)).getextrema()[0] < 250:
            return False
        with Image.open(BytesIO(bytes(obj.get_data()))) as raw:
            return raw.mode != "CMYK"
    finally:
        stored.close()
        shown.close()


def _worth_full_size(obj):
    """False for a colour run of a few pixels stretched over the page: it would grow to hundreds of megabytes."""
    wide, tall = obj.get_px_size()
    a, b, c, d, *_place = obj.get_matrix().get()
    across, down = math.hypot(a, b) or 1, math.hypot(c, d) or 1
    return max(wide / across, tall / down) ** 2 * across * down < 4 * wide * tall


def _drawn(bitmap, page):
    """The rendered picture, turned as the page is shown; clear parts stay clear."""
    picture = bitmap.to_pil()
    picture = picture.convert("RGBA" if "A" in picture.mode and picture.getchannel("A").getextrema()[0] < 255 else "RGB")
    turn = page.get_rotation()
    return picture.rotate(-turn, expand=True) if turn else picture


def _save_drawn(picture, prefix, photo):
    """A rendered picture always has three colours; without this a grey scan or a photo grows many times."""
    from PIL import Image, ImageChops

    if photo and picture.mode == "RGBA":  # the page behind it is white
        picture = Image.alpha_composite(Image.new("RGBA", picture.size, "white"), picture).convert("RGB")
    if picture.mode == "RGB":
        red, green, blue = picture.split()
        if not ImageChops.difference(red, green).getbbox() and not ImageChops.difference(green, blue).getbbox():
            picture = red
    if photo:
        picture.save(prefix.with_suffix(".jpg"), format="JPEG", quality=90)
    else:
        picture.save(prefix.with_suffix(".png"), format="PNG")


class DocumentImageExtractor:
    """Extract OOXML media or render PDF pages into a temporary directory."""

    _MEDIA_PREFIXES = {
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
        self._pdf_renderer = pdf_renderer or self._render_pdf_pages
        # Media left out of the last extract(); the text is still converted.
        self.warnings: list[str] = []
        self.scanned_pages: set[int] = set()  # pages of a PDF that go out as one picture

    def extract(self, source: Path, output_directory: Path) -> tuple[ExtractedImage, ...]:
        self.warnings = []
        suffix = source.suffix.lower()
        output_directory.mkdir(parents=True, exist_ok=True)
        if suffix == ".pdf":
            if self.options.pdf_mode == "text":
                return ()
            return self._pdf_renderer(source, output_directory)
        prefix = self._MEDIA_PREFIXES.get(suffix)
        if prefix is None:
            return ()
        return self._extract_ooxml(source, output_directory, prefix)

    def _extract_ooxml(
        self,
        source: Path,
        output_directory: Path,
        prefix: str,
    ) -> tuple[ExtractedImage, ...]:
        extracted: list[ExtractedImage] = []
        try:
            with ZipFile(source) as archive:
                if len(archive.infolist()) > self.options.max_archive_entries or sum(
                    item.file_size for item in archive.infolist()
                ) > self.options.max_uncompressed_bytes:
                    raise ValueError("Archive exceeds extraction budget")
                members = sorted(
                    name
                    for name in archive.namelist()
                    if name.lower().startswith(prefix)
                    and Path(name).suffix.lower() in SUPPORTED_IMAGE_FORMATS
                )
                contexts = {}
                ordered = []
                for rel_name in sorted(archive.namelist(), key=lambda name: [int(s) if s.isdigit() else s for s in re.split(r"(\d+)", name)]):
                    if not rel_name.endswith(".rels") or "/_rels/" not in rel_name:
                        continue
                    base, filename = rel_name.rsplit("/_rels/", 1)
                    owner = base + "/" + filename[:-5]
                    if owner not in archive.namelist():
                        continue
                    try:
                        relationships = parse_xml(archive.read(rel_name))
                    except _DAMAGE:  # costs the pictures of one part their place in the order
                        continue
                    lookup = {}
                    for relation in relationships:
                        if relation.get("TargetMode") == "External":
                            continue
                        target = posixpath.normpath(posixpath.join(base, relation.get("Target", ""))).lstrip("/")
                        if target in members:
                            lookup[relation.get("Id")] = target
                    if not lookup:
                        continue
                    try:
                        owner_xml = parse_xml(archive.read(owner))
                    except _DAMAGE:
                        continue
                    for element in owner_xml.iter():
                        for key, value in element.attrib.items():
                            if key.startswith("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}") and value in lookup:
                                target = lookup[value]
                                contexts.setdefault(target, []).append(owner)
                                if target not in ordered:
                                    ordered.append(target)
                members = ordered + [member for member in members if member not in ordered]
                for index, member in enumerate(members, start=1):
                    original = Path(member).name
                    safe_name = re.sub(r"[^A-Za-z0-9._-]", "_", original)[-80:]  # a longer one than Windows takes would cost the document
                    target = output_directory / f"{index:04d}-{safe_name}"
                    try:
                        data = archive.read(member)
                    except _DAMAGE:
                        self.warnings.append(f"A picture is damaged and was left out: {safe_name}")
                        continue
                    target.write_bytes(data)
                    extracted.append(
                        ExtractedImage(target, f"Embedded image: {original}" + (
                            " — " + ", ".join(dict.fromkeys(contexts[member])) if member in contexts else ""
                        ))
                    )
        except BadZipFile as exc:
            raise ValueError(f"invalid {source.suffix.upper()} container") from exc
        return tuple(extracted)

    def _render_pdf_pages(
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
        try:
            if len(document) > self.options.max_pdf_pages:
                raise ValueError("PDF exceeds max_pdf_pages")
            total_bytes = 0
            for page_index in range(len(document)):
                try:
                    page = document[page_index]
                except pdfium.PdfiumError:
                    self.warnings.append(f"PDF page {page_index + 1} could not be loaded; its images were left out.")
                    continue
                target = output_directory / f"page-{page_index + 1:04d}.png"
                bitmap = None
                try:
                    if self.options.pdf_mode == "images":
                        import pypdfium2.raw as raw
                        if page_index + 1 in self.scanned_pages:
                            picture_path = _scanned_page(page, target.with_suffix(""), self.options.max_page_pixels)
                            if picture_path is not None:
                                extracted.append(ExtractedImage(picture_path, f"Page {page_index + 1}", page_index + 1))
                                continue
                        described = _descriptions(page, raw)
                        for index, obj in enumerate(page.get_objects(filter=[raw.FPDF_PAGEOBJ_IMAGE]), 1):
                            label = f"PDF page {page_index + 1}, image {index}"
                            # JPEG 2000 is never embedded, and PDFium's JPX decoder can abort the
                            # process on malformed data, so skip it before anything decodes it.
                            if "JPXDecode" in obj.get_filters():
                                self.warnings.append(f"{label} uses an unsupported encoding (JPEG 2000) and was left out.")
                                continue
                            width, height = obj.get_px_size()
                            if width * height > self.options.max_page_pixels:
                                self.warnings.append(f"{label} is too large and was left out.")
                                continue
                            if total_bytes >= self.options.max_uncompressed_bytes:
                                self.warnings.append(f"{label} was left out: the pictures of this file are too large.")
                                continue
                            progress.alive()  # one large picture takes a second to unpack
                            left, bottom, right, top = _on_page(obj)
                            if right - left < 5 and top - bottom < 5:
                                continue  # smaller than a letter: a tile of a pattern, and a page can hold thousands
                            prefix = output_directory / f"page-{page_index + 1:04d}-image-{index:04d}"
                            written = (".jpg", ".jp2", ".png")
                            try:
                                if _as_stored(obj, page):
                                    obj.extract(prefix, fb_format="png")
                                else:
                                    raise ValueError("drawn differently")
                            except (pdfium.PdfiumError, OSError, ValueError):
                                # Pillow cannot save some raw forms (CMYK, low bit depth);
                                # PDFium's own render turns them into plain RGB.
                                for suffix in written:
                                    prefix.with_suffix(suffix).unlink(missing_ok=True)
                                try:
                                    bitmap = obj.get_bitmap(render=True, scale_to_original=_worth_full_size(obj))
                                    picture = _drawn(bitmap, page)
                                    try:
                                        _save_drawn(picture, prefix, "DCTDecode" in obj.get_filters())
                                    finally:
                                        picture.close()
                                        bitmap.close()
                                except (pdfium.PdfiumError, OSError, ValueError):
                                    self.warnings.append(f"{label} could not be decoded and was left out.")
                                    continue
                            candidates = [path for path in map(prefix.with_suffix, written) if path.exists()]
                            for image_path in candidates:
                                if image_path.suffix.lower() not in SUPPORTED_IMAGE_FORMATS:
                                    self.warnings.append(
                                        f"{label} uses an unsupported encoding ({image_path.suffix}) and was left out."
                                    )
                                    continue
                                if total_bytes + image_path.stat().st_size > self.options.max_uncompressed_bytes:
                                    self.warnings.append(f"{label} was left out: the pictures of this file are too large.")
                                    image_path.unlink()
                                    continue
                                total_bytes += image_path.stat().st_size
                                bbox = _as_shown(page, left, bottom, right, top)
                                extracted.append(ExtractedImage(
                                    image_path,
                                    # The marks inside a form have numbers of their own.
                                    obj.container is None and described.get(raw.FPDFPageObj_GetMarkedContentID(obj)) or label,
                                    page_index + 1,
                                    bbox,
                                ))
                        continue
                    width, height = page.get_size()
                    if math.ceil(width * 2) * math.ceil(height * 2) > self.options.max_page_pixels:
                        self.warnings.append(f"PDF page {page_index + 1} is too large to show as a picture.")
                        continue
                    bitmap = page.render(scale=2)
                    picture = bitmap.to_pil()
                    try:
                        picture.save(target, format="PNG")
                    finally:
                        picture.close()
                    total_bytes += target.stat().st_size
                    if total_bytes > self.options.max_uncompressed_bytes:
                        raise ValueError("Rendered PDF exceeds media budget")
                    extracted.append(ExtractedImage(target, f"Rendered PDF page {page_index + 1}", page_index + 1))
                finally:
                    if bitmap is not None:
                        bitmap.close()
                    page.close()
        finally:
            document.close()
        return tuple(extracted)
