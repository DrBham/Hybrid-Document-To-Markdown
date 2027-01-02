"""Makes pictures ready for the Markdown: turns those that browsers cannot show into PNG, and removes hidden data.

Office stores charts, formulas and drawings as EMF or WMF, which only Windows itself can draw.
"""
from contextlib import suppress
from io import BytesIO
import math
import re
import struct
import zlib

MAX_DRAWN_PIXELS = 4_000_000
MAX_UNZIPPED_BYTES = 64 * 1024 * 1024
# The first bytes of a WMF: with a header that holds its size, and the two kinds without one.
_WMF_WITH_SIZE = b"\xd7\xcd\xc6\x9a"
_WMF_WITHOUT_SIZE = (b"\1\0\x09\0", b"\2\0\x09\0")
_GZIP_START = b"\x1f\x8b"
_GZIP_WINDOW_BITS = 31  # tells zlib to expect a gzip header
_FORMATS_TO_CONVERT = ("WMF", "TIFF", "PCX", "DIB", "TGA", "PPM", "JPEG2000", "ICO")


def convert_to_png(data: bytes) -> bytes | None:
    """The picture as PNG; None when it is damaged or of a kind Pillow does not read (Windows draws EMF and WMF)."""
    from PIL import Image

    try:
        if data[:2] == _GZIP_START:  # .emz and .wmz
            data = zlib.decompressobj(_GZIP_WINDOW_BITS).decompress(data, MAX_UNZIPPED_BYTES)
        if data[:4] in {_WMF_WITH_SIZE, *_WMF_WITHOUT_SIZE}:
            data = _prepare_wmf_for_drawing(data)
        with Image.open(BytesIO(data), formats=_FORMATS_TO_CONVERT) as picture:
            if picture.format == "WMF":
                dpi = picture.info["dpi"]
                x_dpi, y_dpi = dpi if isinstance(dpi, tuple) else (dpi, dpi)
                square_inches = picture.width / x_dpi * picture.height / y_dpi
                picture.load(dpi=min(150, math.sqrt(MAX_DRAWN_PIXELS / square_inches)))
                is_blank = all(darkest == lightest for darkest, lightest in picture.getextrema())
                if is_blank:  # the drawing uses records that Windows leaves out
                    return None
            elif picture.mode not in {"1", "L", "LA", "P", "RGB", "RGBA", "I;16"}:
                picture = picture.convert("RGB")
            output = BytesIO()
            picture.save(output, "PNG")
            return output.getvalue()
    except Exception:  # damaged or hostile picture data must not stop the document around it
        return None


_EMPTY_SVG = b'<svg xmlns="http://www.w3.org/2000/svg"/>'


def remove_metadata(data: bytes) -> bytes:
    """The picture without what nobody sees in it: place, camera, author, comments, scripts, a second picture behind it.

    Pixels, colour profile and the way a photo is turned stay as they are. A damaged picture comes back unchanged,
    a damaged drawing empty: it could hold a script.
    """
    try:
        if data[:2] == b"\xff\xd8":
            return _clean_jpeg(data)
        if data[:8] == b"\x89PNG\r\n\x1a\n":
            return _clean_png(data)
        if data[:4] == b"RIFF" and data[8:12] == b"WEBP":
            return _clean_webp(data)
        if re.match(rb"(?:\xef\xbb\xbf)?\s*<|\xff\xfe|\xfe\xff", data):  # XML, in UTF-8 or UTF-16
            from lxml import etree
            with suppress(ValueError, etree.LxmlError):
                return _clean_svg(data)
            return _EMPTY_SVG
    except (struct.error, IndexError, AttributeError):
        pass
    return data


_JPEG_START = b"\xff\xd8"
_JPEG_END = 0xD9
_JPEG_PIXELS = 0xDA
_JPEG_EXIF_OR_XMP = 0xE1
_JPEG_PHOTOSHOP = 0xED
_JPEG_COMMENT = 0xFE
# Inside the pixels 0xFF is followed by 0 or by a restart mark; anything else begins the next part.
_JPEG_NEXT_PART_PATTERN = re.compile(rb"\xff[^\x00\xd0-\xd7\xff]")
_UPRIGHT = 1  # the value of the EXIF tag "orientation" for a photo that is not turned
_ORIENTATION_TAG = 0x0112


def _clean_jpeg(data: bytes) -> bytes:
    kept, position = [_JPEG_START], len(_JPEG_START)
    while data[position + 1] != _JPEG_END:
        marker, length = struct.unpack_from(">xBH", data, position)
        if data[position] != 0xFF or length < 2:
            return data
        end = position + 2 + length
        part = data[position:end]
        if marker == _JPEG_EXIF_OR_XMP and part[4:10] == b"Exif\0\0":
            orientation = _read_orientation(part[10:])
            if orientation != _UPRIGHT:
                kept.append(b"\xff\xe1\x00\x22Exif\0\0" + _write_orientation(orientation))
        elif marker not in {_JPEG_EXIF_OR_XMP, _JPEG_PHOTOSHOP, _JPEG_COMMENT} and part[4:8] != b"MPF\0":
            kept.append(part)  # "MPF" lists the other pictures behind this one
        if marker == _JPEG_PIXELS:
            position, end = end, _JPEG_NEXT_PART_PATTERN.search(data, end).start()
            kept.append(data[position:end])
        position = end
    return b"".join(kept) + bytes([0xFF, _JPEG_END])


def _write_orientation(orientation: int) -> bytes:
    """EXIF data that says how the photo is turned, and nothing else."""
    return b"MM\0*\0\0\0\x08\0\x01\x01\x12\0\x03\0\0\0\x01" + struct.pack(">HHI", orientation, 0, 0)


def _read_orientation(exif: bytes) -> int:
    """How a photo is turned, from 1 (upright) to 8."""
    byte_order = "<" if exif[:2] == b"II" else ">"
    start, = struct.unpack_from(byte_order + "I", exif, 4)
    count, = struct.unpack_from(byte_order + "H", exif, start)
    for index in range(count):
        tag, _type, _count, value = struct.unpack_from(byte_order + "HHIH", exif, start + 2 + 12 * index)
        if tag == _ORIENTATION_TAG:
            return value if 1 <= value <= 8 else _UPRIGHT
    return _UPRIGHT


def _clean_png(data: bytes) -> bytes:
    kept, position, kind = [data[:8]], 8, b""
    while kind != b"IEND":
        length, kind = struct.unpack_from(">I4s", data, position)
        end = position + 12 + length
        if end > len(data):
            return data
        if kind not in {b"tEXt", b"zTXt", b"iTXt", b"eXIf", b"tIME"}:
            kept.append(data[position:end])
        position = end
    return b"".join(kept)


def _clean_webp(data: bytes) -> bytes:
    has_exif, has_exif_or_xmp = 0x08, 0x0C  # flags in the first byte of the part "VP8X"
    kept, position = [], 12
    while position < len(data):
        kind, length = struct.unpack_from("<4sI", data, position)
        content, position = data[position + 8:position + 8 + length], position + 8 + length + length % 2
        if len(content) < length:
            return data
        if kind == b"VP8X":
            content = bytes([content[0] & ~has_exif_or_xmp]) + content[1:]
        elif kind == b"EXIF":
            orientation = _read_orientation(content.removeprefix(b"Exif\0\0"))
            if orientation == _UPRIGHT or not kept or kept[0][:4] != b"VP8X":
                continue
            content = _write_orientation(orientation)
            kept[0] = kept[0][:8] + bytes([kept[0][8] | has_exif]) + kept[0][9:]
        elif kind == b"XMP ":
            continue
        kept.append(struct.pack("<4sI", kind, len(content)) + content + b"\0" * (len(content) % 2))
    body = b"WEBP" + b"".join(kept)
    return b"RIFF" + struct.pack("<I", len(body)) + body


# Elements of a drawing that run something, load something, or hold what nobody sees.
_ACTIVE_ELEMENTS = {"script", "handler", "listener", "metadata", "namedview", "iframe", "object", "embed", "link",
                    "meta", "base", "form"}
_ADDRESS_ATTRIBUTES = {"href", "src", "srcset", "srcdoc"}
# Ways to load something without writing "url(": "u\72l(...)" is url(...) as well.
_DISGUISED_CSS_LOAD_PATTERN = re.compile(r"\\|image-set\(|\bsrc\(|\bimage\(", re.I)
_CSS_LOAD_PATTERN = re.compile(r"@import[^;]*;?|url\((?!\s*[\"']?(?:#|data:))[^)]*(?:\)|$)", re.I)
_ADDRESS_INSIDE_DRAWING = r"#|data:image/(?:png|jpe?g|gif|webp|bmp)[;,]"


def _clean_svg(data: bytes) -> bytes:
    """A drawing that runs and loads nothing when a browser opens it, without the paths that Inkscape writes into it."""
    from lxml import etree

    settings = {"resolve_entities": "internal", "no_network": True, "remove_comments": True, "remove_pis": True,
                "huge_tree": b"<!ENTITY" not in data}  # large embedded pictures, but no text that grows without end
    try:
        root = etree.fromstring(data, etree.XMLParser(**settings))
    except etree.XMLSyntaxError:
        root = etree.fromstring(data, etree.XMLParser(**settings, recover=True))
    if root is None:
        return data
    if etree.QName(root).localname != "svg":  # a page would run as one, whatever its file is called
        return _EMPTY_SVG
    for element in list(root.iter()):
        if not isinstance(element.tag, str):  # an entity of another file
            continue
        element_name = etree.QName(element).localname
        animated_attribute = element.get("attributeName", "").lower()
        if (element_name.lower() in _ACTIVE_ELEMENTS or animated_attribute.startswith("on")
                or animated_attribute.endswith("href")):
            element.clear(keep_tail=True)
            element.tag = "g"  # an empty group; to take many out of one text is slow
            continue
        for name, value in element.items():
            _clean_svg_attribute(element, name, value, is_link=element_name == "a")
        if element_name.lower() == "style" and element.text:
            is_disguised = _DISGUISED_CSS_LOAD_PATTERN.search(element.text)
            element.text = "" if is_disguised else _CSS_LOAD_PATTERN.sub("", element.text)
    return etree.tostring(root)


def _clean_svg_attribute(element, name: str, value: str, is_link: bool) -> None:
    namespace, _, local_name = name.rpartition("}")
    address = re.sub(r"[\0-\x20]", "", value).lower()
    allowed_address = _ADDRESS_INSIDE_DRAWING + ("|https?:|mailto:" if is_link else "")
    is_event = local_name.lower().startswith("on")
    is_editor_note = "inkscape" in namespace or "sodipodi" in namespace
    loads_address = local_name.lower() in _ADDRESS_ATTRIBUTES and not re.match(allowed_address, address)
    if is_event or is_editor_note or loads_address:
        del element.attrib[name]
    elif (local_name.lower() != "d" and _DISGUISED_CSS_LOAD_PATTERN.search(value)
            and (local_name == "style" or "(" in value)):
        del element.attrib[name]
    elif "url(" in address:
        element.set(name, _CSS_LOAD_PATTERN.sub("none", value))


_WMF_HEADER_LENGTH = 18
_WMF_SIZE_HEADER_LENGTH = 22
_WMF_SET_WINDOW_ORIGIN = 0x020B
_WMF_SET_WINDOW_SIZE = 0x020C
_WMF_PAINT_RECTANGLE = 0x061D
_PAINT_WHITE = 0x00FF0062


def _prepare_wmf_for_drawing(data: bytes) -> bytes:
    """A WMF with its size in front and its window painted white first.

    Office drops the header that holds the size; the window the drawing sets has the same
    proportions. Windows stretches the painted part over the whole picture, so all of it is painted.
    """
    has_size = data[:4] == _WMF_WITH_SIZE
    size_header = data[:_WMF_SIZE_HEADER_LENGTH] if has_size else b""
    body = data[len(size_header):]
    left, top, width, height, records_start = _read_wmf_window(body)
    if not width or not height:
        return data
    if b"WMFC" not in body[:64]:  # that mark starts an EMF of the same drawing, which has its own frame
        paint_white = struct.pack("<IHIhhhh", 9, _WMF_PAINT_RECTANGLE, _PAINT_WHITE, height, width, top, left)
        longest_record = max(9, struct.unpack_from("<I", body, 12)[0])
        new_length = (len(body) + len(paint_white)) // 2  # in words of two bytes
        body = (body[:6] + struct.pack("<I", new_length) + body[10:12] + struct.pack("<I", longest_record)
                + body[16:records_start] + paint_white + body[records_start:])
    return (size_header or _write_wmf_size_header(left, top, width, height)) + body


def _read_wmf_window(body: bytes) -> tuple[int, int, int, int, int]:
    """(left, top, width, height of the window that the drawing sets, where the records behind it start)."""
    left = top = width = height = 0
    position = _WMF_HEADER_LENGTH
    while position + 10 <= len(body):
        word_count, function, y, x = struct.unpack_from("<IHhh", body, position)
        if word_count < 3:
            break
        position += 2 * word_count
        if function == _WMF_SET_WINDOW_ORIGIN:
            left, top = x, y
        elif function == _WMF_SET_WINDOW_SIZE:
            width, height = x, y
            break
    return left, top, width, height, position


def _write_wmf_size_header(left: int, top: int, width: int, height: int) -> bytes:
    (x0, x1), (y0, y1) = sorted((left, left + width)), sorted((top, top + height))
    units_per_inch = max(1, max(x1 - x0, y1 - y0) // 4)  # no real size is known: show it four inches wide
    header = _WMF_WITH_SIZE + struct.pack("<HhhhhHI", 0, x0, y0, x1, y1, units_per_inch, 0)
    checksum = 0
    for word in struct.unpack("<10H", header):
        checksum ^= word
    return header + struct.pack("<H", checksum)
