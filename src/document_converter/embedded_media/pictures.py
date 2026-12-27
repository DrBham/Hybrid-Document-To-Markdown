"""Turn pictures that browsers cannot show into PNG: Office stores charts, formulas and drawings as EMF or WMF."""
from io import BytesIO
import math
import re
import struct
import zlib

MAX_DRAWN_PIXELS = 4_000_000
MAX_UNZIPPED_BYTES = 64 * 1024 * 1024
_PLACEABLE = b"\xd7\xcd\xc6\x9a"
_FORMATS = ("WMF", "TIFF", "PCX", "DIB", "TGA", "PPM", "JPEG2000", "ICO")


def as_png(data: bytes) -> bytes | None:
    """The picture as PNG; None when it is damaged or of a kind Pillow does not read (Windows draws EMF and WMF)."""
    from PIL import Image

    try:
        if data[:2] == b"\x1f\x8b":  # .emz and .wmz
            data = zlib.decompressobj(31).decompress(data, MAX_UNZIPPED_BYTES)
        if data[:4] in {_PLACEABLE, b"\1\0\x09\0", b"\2\0\x09\0"}:
            data = _with_frame(data)
        with Image.open(BytesIO(data), formats=_FORMATS) as picture:
            if picture.format == "WMF":
                dpi = picture.info["dpi"]
                x_dpi, y_dpi = dpi if isinstance(dpi, tuple) else (dpi, dpi)
                area = picture.width / x_dpi * picture.height / y_dpi
                picture.load(dpi=min(150, math.sqrt(MAX_DRAWN_PIXELS / area)))
                if all(low == high for low, high in picture.getextrema()):
                    return None  # blank: the drawing uses records Windows leaves out
            elif picture.mode not in {"1", "L", "LA", "P", "RGB", "RGBA", "I;16"}:
                picture = picture.convert("RGB")
            output = BytesIO()
            picture.save(output, "PNG")
            return output.getvalue()
    except Exception:  # damaged or hostile picture data must not stop the document around it
        return None


def without_metadata(data: bytes) -> bytes:
    """A picture without what nobody sees in it: place, camera, author, comments, scripts, a second picture behind the first.

    Pixels, colour profile and the way a photo is turned stay as they are. A damaged picture comes back unchanged.
    """
    try:
        if data[:2] == b"\xff\xd8":
            return _plain_jpeg(data)
        if data[:8] == b"\x89PNG\r\n\x1a\n":
            return _plain_png(data)
        if data[:4] == b"RIFF" and data[8:12] == b"WEBP":
            return _plain_webp(data)
        if re.match(rb"(?:\xef\xbb\xbf)?\s*<|\xff\xfe|\xfe\xff", data):
            return _plain_svg(data)
    except (struct.error, IndexError, AttributeError):
        pass
    return data


def _plain_jpeg(data):
    kept, position = [data[:2]], 2
    while data[position + 1] != 0xD9:
        marker, length = struct.unpack_from(">xBH", data, position)
        if data[position] != 0xFF or length < 2:
            return data
        end = position + 2 + length
        segment = data[position:end]
        if marker == 0xE1 and segment[4:10] == b"Exif\0\0":
            turned = _orientation(segment[10:])
            if turned > 1:
                kept.append(b"\xff\xe1\x00\x22Exif\0\0" + _only_turned(turned))
        elif marker not in {0xE1, 0xED, 0xFE} and segment[4:8] != b"MPF\0":
            kept.append(segment)
        if marker == 0xDA:  # the pixels go on to the next marker
            position, end = end, re.compile(rb"\xff[^\x00\xd0-\xd7\xff]").search(data, end).start()
            kept.append(data[position:end])
        position = end
    return b"".join(kept) + b"\xff\xd9"


def _only_turned(turned):
    return b"MM\0*\0\0\0\x08\0\x01\x01\x12\0\x03\0\0\0\x01" + struct.pack(">HHI", turned, 0, 0)


def _orientation(tiff):
    order = "<" if tiff[:2] == b"II" else ">"
    start, = struct.unpack_from(order + "I", tiff, 4)
    count, = struct.unpack_from(order + "H", tiff, start)
    entries = (struct.unpack_from(order + "HHIH", tiff, start + 2 + 12 * index) for index in range(count))
    value = next((value for tag, _kind, _count, value in entries if tag == 0x0112), 1)
    return value if value <= 8 else 1


def _plain_png(data):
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


def _plain_webp(data):
    kept, position = [], 12
    while position < len(data):
        kind, length = struct.unpack_from("<4sI", data, position)
        content, position = data[position + 8:position + 8 + length], position + 8 + length + length % 2
        if len(content) < length:
            return data
        if kind == b"VP8X":
            content = bytes([content[0] & ~0x0C]) + content[1:]  # says that a photo's data and its author's follow
        elif kind == b"EXIF":
            turned = _orientation(content.removeprefix(b"Exif\0\0"))
            if turned < 2 or not kept or kept[0][:4] != b"VP8X":
                continue
            content, kept[0] = _only_turned(turned), kept[0][:8] + bytes([kept[0][8] | 0x08]) + kept[0][9:]
        elif kind == b"XMP ":
            continue
        kept.append(struct.pack("<4sI", kind, len(content)) + content + b"\0" * (len(content) % 2))
    body = b"WEBP" + b"".join(kept)
    return b"RIFF" + struct.pack("<I", len(body)) + body


_LIVE_PARTS = {"script", "handler", "listener", "metadata", "namedview", "iframe", "object", "embed", "link", "meta", "base", "form"}
_HIDDEN_LOADS = re.compile(r"\\|image-set\(|\bsrc\(|\bimage\(", re.I)  # u\72l(...) is url(...) as well
_CSS_LOADS = re.compile(r"@import[^;]*;?|url\((?!\s*[\"']?(?:#|data:))[^)]*(?:\)|$)", re.I)


def _plain_svg(data):
    """A drawing that runs and loads nothing when a browser opens its file, without the paths Inkscape writes into it."""
    from lxml import etree

    how = {"resolve_entities": "internal", "no_network": True, "remove_comments": True, "remove_pis": True,
           "huge_tree": b"<!ENTITY" not in data}  # large embedded pictures, but no text that grows without end
    try:
        root = etree.fromstring(data, etree.XMLParser(**how))
    except etree.XMLSyntaxError:
        root = etree.fromstring(data, etree.XMLParser(**how, recover=True))
    if root is None:
        return data
    if etree.QName(root).localname != "svg":  # a page would run as one, whatever its file is called
        return b'<svg xmlns="http://www.w3.org/2000/svg"/>'
    for node in list(root.iter()):
        if not isinstance(node.tag, str):  # an entity of another file
            continue
        moves = node.get("attributeName", "").lower()
        if etree.QName(node).localname.lower() in _LIVE_PARTS or moves.startswith("on") or moves.endswith("href"):
            node.clear(keep_tail=True)
            node.tag = "g"  # an empty group; to take many out of one text is slow
            continue
        for name, value in node.items():
            space, _, local = name.rpartition("}")
            address = re.sub(r"[\0-\x20]", "", value).lower()
            if (local.lower().startswith("on") or "inkscape" in space or "sodipodi" in space or local.lower() in {"href", "src", "srcset", "srcdoc"}
                    and not re.match("#|data:image/(?:png|jpe?g|gif|webp|bmp)[;,]" + ("|https?:|mailto:" if etree.QName(node).localname == "a" else ""), address)):
                del node.attrib[name]
            elif local.lower() != "d" and _HIDDEN_LOADS.search(value) and (local == "style" or "(" in value):
                del node.attrib[name]
            elif "url(" in address:
                node.set(name, _CSS_LOADS.sub("none", value))
        if etree.QName(node).localname.lower() == "style" and node.text:
            node.text = "" if _HIDDEN_LOADS.search(node.text) else _CSS_LOADS.sub("", node.text)
    return etree.tostring(root)


def _with_frame(data):
    """A WMF with its size in front and its window painted white first.

    Office drops the header that holds the size; the window the drawing sets has the same
    proportions. Windows stretches the painted part over the whole picture, so all of it is painted.
    """
    head, body = (data[:22], data[22:]) if data[:4] == _PLACEABLE else (b"", data)
    left = top = width = height = 0
    position = 18
    while position + 10 <= len(body):
        words, function, y, x = struct.unpack_from("<IHhh", body, position)
        if words < 3:
            break
        position += 2 * words
        if function == 0x020B:
            left, top = x, y
        elif function == 0x020C:
            width, height = x, y
            break
    if not width or not height:
        return data
    if b"WMFC" not in body[:64]:  # that mark starts an EMF of the same drawing, which has its own frame
        white = struct.pack("<IHIhhhh", 9, 0x061D, 0x00FF0062, height, width, top, left)
        longest = max(9, struct.unpack_from("<I", body, 12)[0])
        body = (body[:6] + struct.pack("<I", (len(body) + len(white)) // 2) + body[10:12] + struct.pack("<I", longest)
                + body[16:position] + white + body[position:])
    if not head:
        (x0, x1), (y0, y1) = sorted((left, left + width)), sorted((top, top + height))
        inch = max(1, max(x1 - x0, y1 - y0) // 4)  # no real size is known: show it four inches wide
        head = _PLACEABLE + struct.pack("<HhhhhHI", 0, x0, y0, x1, y1, inch, 0)
        checksum = 0
        for word in struct.unpack("<10H", head):
            checksum ^= word
        head += struct.pack("<H", checksum)
    return head + body


_MARKS = ((b"\x89PNG", ".png"), (b"\xff\xd8\xff", ".jpg"), (b"GIF8", ".gif"), (b"BM", ".bmp"))


def save_picture(data: bytes, folder, number: int) -> str | None:
    """Write a picture as ``image<number>`` with the suffix its bytes show; None when browsers could not show it."""
    suffix = next((suffix for mark, suffix in _MARKS if data.startswith(mark)), None)
    if data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        suffix = ".webp"
    elif suffix is None and b"<svg" in data[:4096]:
        suffix = ".svg"
    elif suffix is None:
        data, suffix = as_png(data), ".png"
    if not data:
        return None
    name = f"image{number}{suffix}"
    (folder / name).write_bytes(data)
    return name
