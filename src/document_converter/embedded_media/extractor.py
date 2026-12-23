"""Extract images from local document containers for Markdown embedding."""

from __future__ import annotations

import re
import posixpath
import zlib
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile, ZipFile
from ..converters.office_structure import parse_xml
from ..core.options import ConversionOptions


SUPPORTED_IMAGE_FORMATS = frozenset(
    {".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp", ".tif", ".tiff", ".svg"}
)


@dataclass(frozen=True, slots=True)
class ExtractedImage:
    path: Path
    context: str
    page: int | None = None
    bbox: tuple[float, float, float, float] | None = None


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
                    except (ParseError, BadZipFile, zlib.error):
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
                    except (ParseError, BadZipFile, zlib.error):
                        continue  # a damaged part only costs its pictures their place in the order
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
                    safe_name = re.sub(r"[^A-Za-z0-9._-]", "_", original)
                    target = output_directory / f"{index:04d}-{safe_name}"
                    try:
                        target.write_bytes(archive.read(member))
                    except (BadZipFile, zlib.error):
                        continue  # a damaged picture costs only itself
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
                        for index, obj in enumerate(page.get_objects(filter=[raw.FPDF_PAGEOBJ_IMAGE]), 1):
                            label = f"PDF page {page_index + 1}, image {index}"
                            # JPEG 2000 is never embedded, and PDFium's JPX decoder can abort the
                            # process on malformed data, so skip it before anything decodes it.
                            if "JPXDecode" in obj.get_filters():
                                self.warnings.append(f"{label} uses an unsupported encoding (JPEG 2000) and was left out.")
                                continue
                            width, height = obj.get_px_size()
                            if width * height > self.options.max_page_pixels:
                                self.warnings.append(f"{label} exceeds max_page_pixels and was left out.")
                                continue
                            prefix = output_directory / f"page-{page_index + 1:04d}-image-{index:04d}"
                            written = (".jpg", ".jp2", ".png")
                            try:
                                obj.extract(prefix, fb_format="png")
                            except (pdfium.PdfiumError, OSError, ValueError):
                                # Pillow cannot save some raw forms (CMYK, low bit depth);
                                # PDFium's own render turns them into plain RGB.
                                for suffix in written:
                                    prefix.with_suffix(suffix).unlink(missing_ok=True)
                                try:
                                    bitmap = obj.get_bitmap(render=True)
                                    picture = bitmap.to_pil()
                                    try:
                                        picture.convert("RGBA" if "A" in picture.mode else "RGB").save(
                                            prefix.with_suffix(".png"), format="PNG")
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
                                total_bytes += image_path.stat().st_size
                                if total_bytes > self.options.max_uncompressed_bytes:
                                    raise ValueError("PDF images exceed media budget")
                                left, bottom, right, top = obj.get_bounds()
                                page_height = page.get_size()[1]
                                bbox = (
                                    left,
                                    page_height - top,
                                    right,
                                    page_height - bottom,
                                )
                                extracted.append(ExtractedImage(
                                    image_path,
                                    label,
                                    page_index + 1,
                                    bbox,
                                ))
                        continue
                    import math
                    width, height = page.get_size()
                    if math.ceil(width * 2) * math.ceil(height * 2) > self.options.max_page_pixels:
                        self.warnings.append(f"PDF page {page_index + 1} exceeds max_page_pixels; its image was left out.")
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
