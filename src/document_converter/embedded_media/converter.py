"""Puts the pictures of a document into its Markdown, as Base64 text in the same file."""

from __future__ import annotations

import base64
from collections import defaultdict
from dataclasses import replace
import hashlib
import html
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from textwrap import indent
from typing import NamedTuple
from urllib.parse import unquote_to_bytes

from ..core.base_converter import BaseConverter
from ..core.models import TOO_LARGE_MESSAGE, ConversionResult, PageMediaSlot, UnsupportedSource
from ..core.options import ConversionOptions
from ..core.markdown_escaping import escape_inline_text
from .extractor import DocumentImageExtractor, ExtractedImage
from .picture_formats import convert_to_png, remove_metadata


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


PDF_DRAWINGS_WARNING = ("Small drawings made of lines, such as icons, are not in the result. Compare tables and the "
                        "order of the text with the PDF.")
_NO_PLACE_WARNING = "Some pictures have no clear place in the text. They are at the end."
_NO_ROOM_WARNING = "The Markdown file reached its size limit: the pictures that did not fit are named in their place."
_APPENDIX_START = "---\n\n# Embedded document images\n\n"
_BYTES_KEPT_FOR_PICTURE_NAMES = 64 * 1024
# A picture belongs to a place of the page when every side of it is this close: the two readers of a PDF round
# differently.
_PLACE_TOLERANCE_POINTS = 2.0
_GRID_POINTS = 4  # places are looked up by the corner of their picture, in squares of this size


def encode_image_data_uri(image_path: Path) -> str:
    """Encode one supported image as a self-contained data URI."""

    mime_type = MIME_TYPES.get(image_path.suffix.lower())
    if mime_type is None:
        raise ValueError(f"unsupported embedded image format: {image_path.suffix}")
    payload = base64.b64encode(remove_metadata(image_path.read_bytes())).decode("ascii")
    return f"data:{mime_type};base64,{payload}"


def clean_data_uri(address: str) -> str:
    """A picture that a page holds as a data URI, cleaned like one from a file; "" when it cannot be read."""
    description, _, data = address.partition(",")
    mime_type, *parameters = description[len("data:"):].lower().split(";")
    if not mime_type.strip().startswith("image/"):
        return address
    try:
        data = unquote_to_bytes(data)
        if parameters and parameters[-1].strip() == "base64":
            data = base64.b64decode(b"".join(data.split()) + b"==")
    except ValueError:
        return ""
    return f"data:{mime_type.strip()};base64,{base64.b64encode(remove_metadata(data)).decode('ascii')}"


def _escape_alt_text(text: str) -> str:
    text = html.escape(text, quote=False).replace("\\", "\\\\").replace("[", "(").replace("]", ")")
    return text.replace("\n", " ").replace("\r", " ")


def _left_out_note(label: str) -> str:
    return f"[Picture left out: {_escape_alt_text(label)}]"


def _base64_length(byte_count: int) -> int:
    return 4 * ((byte_count + 2) // 3)


def _blank_line_after(markdown: str) -> str:
    """What is missing at the end of the text for a blank line."""
    if markdown.endswith("\n\n"):
        return ""
    return "\n" if markdown.endswith("\n") else "\n\n"


class _PagePicture(NamedTuple):
    """A picture from a page of a PDF that waits for its place in the text."""

    image: ExtractedImage
    data: bytes
    mime_type: str


class _PagePictures:
    """The pictures of the pages, each of which is given out once."""

    def __init__(self, pictures: list[_PagePicture]):
        self._pictures = pictures
        self._used: set[int] = set()
        self._indexes: dict = defaultdict(list)  # by page, and by page, column and row of the grid
        for index, (image, _data, _mime_type) in enumerate(pictures):
            self._indexes[image.page].append(index)
            if image.bbox is not None:
                self._indexes[image.page, *self._grid_square(image.bbox)].append(index)

    @staticmethod
    def _grid_square(bbox) -> tuple[float, float]:
        return bbox[0] // _GRID_POINTS, bbox[1] // _GRID_POINTS

    def take(self, slot: PageMediaSlot) -> list[_PagePicture]:
        """The picture at this place of the page, or all that are left of the page when the slot names no place."""
        if slot.bbox is None:
            indexes = [index for index in self._indexes[slot.page] if index not in self._used]
        else:
            indexes = self._find_at(slot.page, slot.bbox)[:1]
        self._used.update(indexes)
        return [self._pictures[index] for index in indexes]

    def _find_at(self, page: int, bbox) -> list[int]:
        column, row = self._grid_square(bbox)
        return sorted(
            index for x in (-1, 0, 1) for y in (-1, 0, 1)
            for index in self._indexes.get((page, column + x, row + y), ())
            if index not in self._used and max(
                abs(side - wanted) for side, wanted in zip(self._pictures[index].image.bbox, bbox)
            ) <= _PLACE_TOLERANCE_POINTS
        )

    def take_rest(self) -> list[_PagePicture]:
        return [picture for index, picture in enumerate(self._pictures) if index not in self._used]


class _PictureWriter:
    """Writes pictures as Markdown. The data of each one stands once, at the end, however often it is shown."""

    def __init__(self, markdown: str, warnings: list[str], max_output_bytes: int):
        self.written_hashes: set[str] = set()
        self._warnings = warnings
        self._data_uris: dict[tuple[str, str], str] = {}  # by hash and type of the picture
        self._definitions: dict[tuple[str, str], tuple[str, str]] = {}  # the same key: (name, data URI)
        self._names: set[str] = set()
        self._document = markdown
        self._document_has_similar_names = "[hybrid-media-" in markdown
        self._used_bytes = len(markdown.encode("utf-8"))
        self._max_bytes = max_output_bytes - _BYTES_KEPT_FOR_PICTURE_NAMES

    def write(self, data: bytes, mime_type: str, label: str, as_html: bool = False) -> str:
        """The Markdown or HTML that shows this picture, or a note where it cannot be shown."""
        digest = hashlib.sha256(data).hexdigest()
        key = (digest, mime_type)
        if key not in self._data_uris and (mime_type not in MIME_TYPES.values() or mime_type == "image/tiff"):
            png = convert_to_png(data)
            if png is not None:
                data, mime_type = png, "image/png"
                self._warnings.append("Pictures that browsers cannot show (EMF, WMF, TIFF) were redrawn as PNG.")
            elif mime_type not in MIME_TYPES.values():
                self._warnings.append(f"Unsupported embedded image type: {mime_type}. Image could not be rendered.")
                return "[Unsupported image: " + _escape_alt_text(label) + "]"
        self.written_hashes.add(digest)
        if key not in self._data_uris:
            data = remove_metadata(data)
            length = _base64_length(len(data))
            if self._used_bytes + length > self._max_bytes:
                self._warnings.append(_NO_ROOM_WARNING)
                return _left_out_note(label)
            self._data_uris[key] = f"data:{mime_type};base64," + base64.b64encode(data).decode("ascii")
            self._used_bytes += length
        if as_html:
            return f'<img alt="{html.escape(label, quote=True)}" src="{self._data_uris[key]}">'
        if key not in self._definitions:
            self._definitions[key] = (self._new_name(digest), self._data_uris[key])
        return f"![{_escape_alt_text(label)}][{self._definitions[key][0]}]"

    def _new_name(self, digest: str) -> str:
        """A name for the data of a picture that neither another picture nor the document itself uses."""
        name = "hybrid-media-" + digest
        while name in self._names or self._document_has_similar_names and f"[{name}]" in self._document:
            name += "-image"
        self._names.add(name)
        return name

    def definition_lines(self) -> list[str]:
        """The data of every picture that Markdown shows, as "[name]: data" lines."""
        return [f"[{name}]: {data_uri}" for name, data_uri in self._definitions.values()]


class EmbeddedMediaDocumentConverter(BaseConverter):
    """Wraps the converter of a document and adds the pictures to its result."""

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
        result = self._base_converter.convert(file_path)
        knows_places = result.inline_images or result.page_media_slots or result.replaced_images
        if knows_places or self._has_chosen_sheets(file_path):
            return self._place_pictures(file_path, result)
        return self._append_all_pictures(file_path, result)

    def _has_chosen_sheets(self, file_path: Path) -> bool:
        return file_path.suffix.lower() == ".xlsx" and bool(self.options.sheets)

    def _extract(self, file_path: Path, folder: str, warnings: list[str]) -> tuple[ExtractedImage, ...]:
        images = self._extractor.extract(file_path, Path(folder))
        warnings.extend(getattr(self._extractor, "warnings", ()))
        return images

    # A document whose reader does not say where the pictures stand

    def _append_all_pictures(self, file_path: Path, result: ConversionResult) -> ConversionResult:
        """Put all pictures at the end, each with a heading of its own."""
        warnings = list(result.warnings)
        if file_path.suffix.lower() == ".pdf":
            warnings.append(PDF_DRAWINGS_WARNING)
        sections = []
        used_bytes = len(result.markdown.encode("utf-8"))
        with TemporaryDirectory(prefix="hybrid-document-media-") as folder:
            for image in self._extract(file_path, folder, warnings):
                length = _base64_length(image.path.stat().st_size)
                if used_bytes + length > self.options.max_output_bytes - _BYTES_KEPT_FOR_PICTURE_NAMES:
                    warnings.append(_NO_ROOM_WARNING)
                    section = _left_out_note(image.context)
                else:
                    section = (f"## {escape_inline_text(image.context)}\n\n"
                               f"![{_escape_alt_text(image.context)}]({encode_image_data_uri(image.path)})")
                used_bytes += len(section.encode("utf-8"))
                sections.append(section)

        # The text stays as the reader wrote it: spaces at the end of a line can be a line break or data.
        markdown = result.markdown
        if sections:
            if self.options.media_placement == "context":
                warnings.append(_NO_PLACE_WARNING)
            markdown += (
                _blank_line_after(markdown) + _APPENDIX_START +
                "> Images are stored inside this Markdown file as Base64 data URIs. "
                "A compatible Markdown or multimodal AI client can decode them.\n\n"
                + "\n\n".join(sections)
                + "\n"
            )
        return ConversionResult(result.source_path, result.source_format, markdown, tuple(warnings))

    # A document whose reader left a mark, a token, in the text wherever a picture stands

    def _place_pictures(self, file_path: Path, result: ConversionResult) -> ConversionResult:
        """Put every picture where it stands in the document, and those without a clear place at the end."""
        warnings = list(result.warnings)
        writer = _PictureWriter(result.markdown, warnings, self.options.max_output_bytes)
        appendix: list[str] = []
        markdown_by_token = self._write_inline_images(result, writer, appendix, warnings)

        if self.options.pdf_mode == "images":
            self._extractor.scanned_pages = {slot.page for slot in result.page_media_slots if slot.bbox is None}
            self._extractor.drawings = [slot for slot in result.page_media_slots if slot.drawing_text is not None]
        with TemporaryDirectory(prefix="hybrid-document-media-") as folder:
            images = self._extract(file_path, folder, warnings)
            page_pictures, source_notes = self._sort_extracted_images(
                images, file_path, result, writer, appendix, warnings)
        self._fill_page_slots(result, page_pictures, writer, markdown_by_token)
        markdown = self._replace_tokens(result.markdown, markdown_by_token)
        rest = [writer.write(data, mime_type, image.context) for image, data, mime_type in page_pictures.take_rest()]
        if rest:
            appendix.extend(rest)
            warnings.append(_NO_PLACE_WARNING)

        markdown = self._add_appendix(markdown, appendix, source_notes, writer.definition_lines())
        if len(markdown.encode("utf-8")) > self.options.max_output_bytes:
            raise UnsupportedSource(TOO_LARGE_MESSAGE)
        if file_path.suffix.lower() == ".pdf" and self.options.pdf_mode == "images":
            warnings.append(PDF_DRAWINGS_WARNING)
        return ConversionResult(result.source_path, result.source_format, markdown, tuple(dict.fromkeys(warnings)))

    def _write_inline_images(self, result, writer, appendix, warnings) -> dict[str, str]:
        """{token: Markdown} of the pictures whose data the reader handed over."""
        from ..converters.drawing_text import read_drawing
        in_context = self.options.media_placement == "context"
        markdown_by_token = {}
        drawings = {}  # {picture: (its tables, its words)}
        for item in result.inline_images:
            is_first = item.data not in drawings
            if is_first:
                drawings[item.data] = read_drawing(item.data, self.options)
            tables, words = drawings[item.data]
            own_line = re.search(rf"(?m)^( *){item.token}$", result.markdown)
            if words and not (tables and own_line):
                item = replace(item, label=f"{item.label}: {words}")
            written = writer.write(item.data, item.mime_type, item.label, item.html and in_context)
            if tables and own_line and is_first:
                written += "\n\n" + indent(tables, own_line[1])  # it may belong to an item of a list
            if item.token not in result.markdown:
                warnings.append("An image source position was unavailable; image preserved in appendix.")
                appendix.append(written)
            elif self.options.media_placement == "appendix":
                markdown_by_token[item.token] = ""
                appendix.append(written)
            else:
                markdown_by_token[item.token] = written
        return markdown_by_token

    def _sort_extracted_images(self, images, file_path, result, writer, appendix,
                               warnings) -> tuple[_PagePictures, list[str]]:
        """(the pictures of PDF pages, which wait for their place, comments about pictures that the text shows already).

        The others go to the appendix.
        """
        in_context = self.options.media_placement == "context"
        page_pictures, source_notes = [], []
        for image in images:
            data = image.path.read_bytes()
            digest = hashlib.sha256(data).hexdigest()
            if digest in result.replaced_images and digest not in writer.written_hashes:
                continue
            if image.page is None and digest in writer.written_hashes:
                source_notes.append("<!-- Source media: " + html.escape(image.context).replace("--", "—") + " -->")
                continue
            if image.page is None and self._has_chosen_sheets(file_path):
                continue  # it may stand on a sheet that the user did not choose
            mime_type = MIME_TYPES.get(image.path.suffix.lower(), "application/octet-stream")
            if image.page is not None and in_context:
                page_pictures.append(_PagePicture(image, data, mime_type))
            else:
                appendix.append(writer.write(data, mime_type, image.context))
                if in_context:
                    warnings.append(_NO_PLACE_WARNING)
        return _PagePictures(page_pictures), source_notes

    @staticmethod
    def _fill_page_slots(result, page_pictures, writer, markdown_by_token) -> None:
        """Write the pictures of PDF pages for the tokens that the reader left for them."""
        tokens_in_text = set(re.findall("HYBRIDPAGE[0-9A-F]{32}", result.markdown))
        for slot in result.page_media_slots:
            if slot.token not in tokens_in_text:
                continue  # the reader dropped that part of the page: the picture goes to the end
            markdown_by_token[slot.token] = "\n\n".join(
                writer.write(data, mime_type, image.context, as_html=slot.html)
                for image, data, mime_type in page_pictures.take(slot)) or (
                    _left_out_note(slot.drawing_text) if slot.drawing_text else "")

    @staticmethod
    def _replace_tokens(markdown: str, markdown_by_token: dict[str, str]) -> str:
        if not markdown_by_token:
            return markdown

        def replace_token(match):
            written, blank_line = markdown_by_token[match[1]], match[2] or ""
            if not written:
                return ""  # and no empty paragraph
            # "(" behind "[Picture left out: x]" would make it a link.
            next_sign = markdown[match.end(1):match.end(1) + 1]
            would_be_link = written[0] == "[" and next_sign in {"(", ":"}
            return written + ("\\" if would_be_link else "") + blank_line

        return re.sub(f"({'|'.join(map(re.escape, markdown_by_token))})(\\n\\n)?", replace_token, markdown)

    def _add_appendix(self, markdown: str, appendix: list[str], source_notes: list[str], definitions: list[str]) -> str:
        """The text with the pictures that have no place in it, and the data of all pictures, at the end."""
        if not appendix and not definitions:
            return markdown
        markdown += _blank_line_after(markdown)
        if appendix:  # the data of pictures that stand in the text shows nothing here and needs no title
            markdown += _APPENDIX_START
        if source_notes and self.options.metadata_mode == "embedded":
            markdown += "\n".join(dict.fromkeys(source_notes)) + "\n\n"
        if appendix:
            markdown += "\n\n".join(appendix) + "\n\n"
        return markdown + "\n".join(definitions) + "\n"
