"""Append document images to Markdown as Base64 data URIs."""

from __future__ import annotations

import base64
from collections import defaultdict
import hashlib
import html
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from urllib.parse import unquote_to_bytes

from ..core.base_converter import BaseConverter
from ..core.models import TOO_LARGE, ConversionResult, UnsupportedSource
from ..core.options import ConversionOptions
from ..core.serialization import escape_inline
from .extractor import DocumentImageExtractor, ExtractedImage
from .pictures import as_png, without_metadata


MIME_TYPES = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".gif": "image/gif",
    ".webp": "image/webp",
    ".bmp": "image/bmp",
    ".tif": "image/tiff",
    ".tiff": "image/tiff",
    ".svg": "image/svg+xml",
}


_RESERVE = 64 * 1024  # room for the names of the pictures
_PDF_NOTE = "Drawings made of lines, such as charts, are not in the result. Compare tables and the order of the text with the PDF."
_NO_PLACE = "Some pictures have no clear place in the text. They are at the end."
_NO_ROOM = "The Markdown file reached its size limit: the pictures that did not fit are named in their place."


def encode_image_data_uri(image_path: Path) -> str:
    """Encode one supported image as a self-contained data URI."""

    mime_type = MIME_TYPES.get(image_path.suffix.lower())
    if mime_type is None:
        raise ValueError(f"unsupported embedded image format: {image_path.suffix}")
    payload = base64.b64encode(without_metadata(image_path.read_bytes())).decode("ascii")
    return f"data:{mime_type};base64,{payload}"


def plain_data_uri(address: str) -> str:
    """A picture that a page holds as a data URI, cleaned like one from a file; "" when it cannot be read."""
    head, _, data = address.partition(",")
    kind, *more = head[len("data:"):].lower().split(";")
    if not kind.strip().startswith("image/"):
        return address
    try:
        data = unquote_to_bytes(data)
        if more and more[-1].strip() == "base64":
            data = base64.b64decode(b"".join(data.split()) + b"==")
    except ValueError:
        return ""
    return f"data:{kind.strip()};base64,{base64.b64encode(without_metadata(data)).decode('ascii')}"


def _safe_alt_text(value: str) -> str:
    return html.escape(value, quote=False).replace("\\", "\\\\").replace("[", "(").replace("]", ")").replace("\n", " ").replace("\r", " ")


def _render_image(image: ExtractedImage) -> str:
    alt_text = _safe_alt_text(image.context)
    return f"## {escape_inline(image.context)}\n\n![{alt_text}]({encode_image_data_uri(image.path)})"


class EmbeddedMediaDocumentConverter(BaseConverter):
    """Decorate document conversion with automatic single-file image embedding."""

    def __init__(
        self,
        base_converter: BaseConverter,
        extractor: DocumentImageExtractor | None = None,
        *, options: ConversionOptions | None = None,
    ):
        self.options = options or ConversionOptions()
        self._base_converter = base_converter
        self._extractor = extractor or DocumentImageExtractor(options=self.options)

    def convert(self, file_path: Path) -> ConversionResult:
        base_result = self._base_converter.convert(file_path)
        warnings = list(base_result.warnings)
        if base_result.inline_images or base_result.page_media_slots or base_result.replaced_images or (file_path.suffix.lower() == ".xlsx" and self.options.sheets):
            return self._place_media(file_path, base_result)
        if file_path.suffix.lower() == ".pdf":
            warnings.append(_PDF_NOTE)
        with TemporaryDirectory(prefix="hybrid-document-media-") as temporary:
            images = self._extractor.extract(file_path, Path(temporary))
            warnings.extend(getattr(self._extractor, "warnings", ()))
            sections = []
            used = len(base_result.markdown.encode("utf-8"))
            for image in images:
                expected = 4 * ((image.path.stat().st_size + 2) // 3)
                if used + expected > self.options.max_output_bytes - _RESERVE:
                    warnings.append(_NO_ROOM)
                    section = f"[Picture left out: {_safe_alt_text(image.context)}]"
                else:
                    section = _render_image(image)
                used += len(section.encode("utf-8"))
                sections.append(section)

        # Media embedding must not normalize text produced by the converter.
        # Trailing spaces can encode Markdown hard breaks or preformatted data.
        markdown = base_result.markdown
        if sections:
            if self.options.media_placement == "context":
                warnings.append(_NO_PLACE)
            separator = "" if markdown.endswith("\n\n") else (
                "\n" if markdown.endswith("\n") else "\n\n"
            )
            markdown += (
                separator + "---\n\n# Embedded document images\n\n"
                "> Images are stored inside this Markdown file as Base64 data URIs. "
                "A compatible Markdown or multimodal AI client can decode them.\n\n"
                + "\n\n".join(sections)
                + "\n"
            )

        return ConversionResult(
            source_path=base_result.source_path,
            source_format=base_result.source_format,
            markdown=markdown,
            warnings=tuple(warnings),
        )

    def _place_media(self, file_path, result):
        markdown = result.markdown
        warnings = list(result.warnings)
        definitions, uri_cache, appendix = {}, {}, []
        provenance = []
        seen, names, source_names = set(), set(), "[hybrid-media-" in markdown
        used = len(markdown.encode("utf-8"))
        written = {}  # what stands in for every token

        def render(data, mime, label, as_html=False):
            nonlocal used
            digest = hashlib.sha256(data).hexdigest()
            key = (digest, mime)
            if key not in uri_cache and (mime not in MIME_TYPES.values() or mime == "image/tiff"):
                drawn = as_png(data)
                if drawn is not None:
                    data, mime = drawn, "image/png"
                    warnings.append("Pictures that browsers cannot show (EMF, WMF, TIFF) were redrawn as PNG.")
                elif mime not in MIME_TYPES.values():
                    warnings.append(f"Unsupported embedded image type: {mime}. Image could not be rendered.")
                    return "[Unsupported image: " + _safe_alt_text(label) + "]"
            seen.add(digest)
            if key not in uri_cache:
                data = without_metadata(data)
                expected = 4 * ((len(data) + 2) // 3)
                if used + expected > self.options.max_output_bytes - _RESERVE:
                    warnings.append(_NO_ROOM)
                    return f"[Picture left out: {_safe_alt_text(label)}]"
                uri_cache[key] = f"data:{mime};base64," + base64.b64encode(data).decode("ascii")
                used += expected
            if as_html:
                return f'<img alt="{html.escape(label, quote=True)}" src="{uri_cache[key]}">'
            if key not in definitions:
                name = "hybrid-media-" + digest
                while name in names or source_names and f"[{name}]" in result.markdown:
                    name += "-image"
                names.add(name)
                definitions[key] = (name, uri_cache[key])
            return f"![{_safe_alt_text(label)}][{definitions[key][0]}]"

        for item in result.inline_images:
            rendered = render(item.data, item.mime_type, item.label, item.html and self.options.media_placement == "context")
            if item.token not in markdown:
                warnings.append("An image source position was unavailable; image preserved in appendix.")
                appendix.append(rendered)
            elif self.options.media_placement == "appendix":
                written[item.token] = ""
                appendix.append(rendered)
            else:
                written[item.token] = rendered

        if self.options.pdf_mode == "images":
            self._extractor.scanned_pages = {slot.page for slot in result.page_media_slots if slot.bbox is None}
        with TemporaryDirectory(prefix="hybrid-document-media-") as temporary:
            images = self._extractor.extract(file_path, Path(temporary))
            warnings.extend(getattr(self._extractor, "warnings", ()))
            positioned_images = []
            for image in images:
                data = image.path.read_bytes()
                digest = hashlib.sha256(data).hexdigest()
                if digest in result.replaced_images and digest not in seen:
                    continue
                if image.page is None and digest in seen:
                    provenance.append("<!-- Source media: " + html.escape(image.context).replace("--", "—") + " -->")
                    continue
                # Selected-sheet conversion must never append other sheets' assets.
                if file_path.suffix.lower() == ".xlsx" and self.options.sheets and image.page is None:
                    continue
                mime = MIME_TYPES.get(image.path.suffix.lower(), "application/octet-stream")
                if image.page is not None and self.options.media_placement == "context":
                    positioned_images.append((image, data, mime))
                else:
                    rendered = render(data, mime, image.context)
                    appendix.append(rendered)
                    if self.options.media_placement == "context":
                        warnings.append(_NO_PLACE)

            used_positions = set()
            places = defaultdict(list)  # by page, and by page and corner in steps of 4 points
            for index, (image, _data, _mime) in enumerate(positioned_images):
                places[image.page].append(index)
                if image.bbox is not None:
                    places[image.page, image.bbox[0] // 4, image.bbox[1] // 4].append(index)
            standing = set(re.findall("HYBRIDPAGE[0-9A-F]{32}", markdown))
            for slot in result.page_media_slots:
                if slot.token not in standing:
                    continue  # the reader left the mark out: the picture goes to the end
                if slot.bbox is None:
                    candidates = [index for index in places[slot.page] if index not in used_positions]
                else:
                    column, row = slot.bbox[0] // 4, slot.bbox[1] // 4
                    candidates = sorted(
                        index for x in (-1, 0, 1) for y in (-1, 0, 1)
                        for index in places.get((slot.page, column + x, row + y), ())
                        if index not in used_positions and max(abs(left - right) for left, right in zip(
                            positioned_images[index][0].bbox, slot.bbox)) <= 2.0
                    )[:1]
                rendered = []
                for index in candidates:
                    image, data, mime = positioned_images[index]
                    used_positions.add(index)
                    rendered.append(render(
                        data,
                        mime,
                        image.context,
                        as_html=slot.html,
                    ))
                written[slot.token] = "\n\n".join(rendered)
            if written:
                def put(token):  # "(" behind "[Picture left out: x]" would make it a link
                    text, after = written[token[1]], token[2] or ""
                    if not text:
                        return ""  # and no empty paragraph
                    return text + ("\\" if text[0] == "[" and markdown[token.end(1):token.end(1) + 1] in {"(", ":"} else "") + after

                markdown = re.sub(f"({'|'.join(map(re.escape, written))})(\\n\\n)?", put, markdown)

            remaining = [
                render(data, mime, image.context)
                for index, (image, data, mime) in enumerate(positioned_images)
                if index not in used_positions
            ]
            if remaining:
                appendix.extend(remaining)
                warnings.append(_NO_PLACE)

        if appendix or definitions:
            separator = "" if markdown.endswith("\n\n") else ("\n" if markdown.endswith("\n") else "\n\n")
            markdown += separator
            if appendix:  # the data of pictures that stand in the text shows nothing here and needs no title
                markdown += "---\n\n# Embedded document images\n\n"
            if provenance and self.options.metadata_mode == "embedded":
                markdown += "\n".join(dict.fromkeys(provenance)) + "\n\n"
            if appendix:
                markdown += "\n\n".join(appendix) + "\n\n"
            markdown += "\n".join(f"[{name}]: {uri}" for name, uri in definitions.values()) + "\n"
        if len(markdown.encode("utf-8")) > self.options.max_output_bytes:
            raise UnsupportedSource(TOO_LARGE)
        if file_path.suffix.lower() == ".pdf" and self.options.pdf_mode == "images":
            warnings.append(_PDF_NOTE)
        return ConversionResult(result.source_path, result.source_format, markdown, tuple(dict.fromkeys(warnings)))
