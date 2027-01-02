"""Reads the text inside a Windows drawing (EMF), such as a part of an Excel sheet that was pasted as a picture.

The drawing names the place of every text. It is written as one PDF page and read like any other, so that its tables
come out as tables.
"""
from __future__ import annotations

from contextlib import suppress
from dataclasses import dataclass, replace
from pathlib import Path
import re
from statistics import median
import struct
from tempfile import TemporaryDirectory
import zlib

from ..core import progress

_MAX_UNZIPPED_BYTES = 64 * 1024 * 1024
_MAX_TEXTS = 20_000
_MAX_PAGE_SIDE = 14_000  # points
_TEXT_SIZE = 10  # points, for the usual text of a drawing on its page
_MAX_RULE_WIDTH = 3  # pixels; a wider box is a background
_MAX_DESCRIPTION_LENGTH = 1000
_IDENTITY = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)

# Kinds of records, under the names of the EMF format.
_SET_WINDOW_SIZE, _SET_WINDOW_ORIGIN, _SET_VIEWPORT_SIZE, _SET_VIEWPORT_ORIGIN = 9, 10, 11, 12
_END_OF_FILE, _SET_MAP_MODE, _SET_TEXT_ALIGN, _MOVE_TO, _SAVE, _RESTORE = 14, 17, 22, 27, 33, 34
_SET_WORLD_TRANSFORM, _MODIFY_WORLD_TRANSFORM, _SELECT_OBJECT, _RECTANGLE, _LINE_TO = 35, 36, 37, 43, 54
_COPY_BITS, _CREATE_FONT, _TEXT_LATIN1, _TEXT_UTF16, _SMALL_TEXT = 76, 82, 83, 84, 88
_MAP_MODES_WITH_SIZES = {7, 8}
_FILL_WITH_BRUSH = 0x00F00021
_GLYPH_NUMBERS, _NO_BOX, _ONE_BYTE_CHARS = 0x10, 0x100, 0x200  # options of a text
_ALIGN_RIGHT, _ALIGN_CENTER, _ALIGN_BOTTOM, _ALIGN_BASELINE = 2, 6, 8, 24


@dataclass(frozen=True)
class _Font:
    size: float = 12.0
    is_bold: bool = False
    angle: int = 0  # tenths of a degree


@dataclass(frozen=True)
class _State:
    """What the next records draw with."""

    font: _Font = _Font()
    align: int = 0
    position: tuple[int, int] = (0, 0)
    world: tuple[float, ...] = _IDENTITY
    has_sizes: bool = False
    window: tuple[int, int, int, int] = (0, 0, 1, 1)  # x, y, width, height
    viewport: tuple[int, int, int, int] = (0, 0, 1, 1)

    def scale(self) -> tuple[float, float]:
        if not self.has_sizes or not self.window[2] or not self.window[3]:
            return 1.0, 1.0
        return self.viewport[2] / self.window[2], self.viewport[3] / self.window[3]

    def place(self, x, y) -> tuple[float, float]:
        """A point of the drawing in pixels."""
        a, b, c, d, move_x, move_y = self.world
        x, y = a * x + c * y + move_x, b * x + d * y + move_y
        x_scale, y_scale = self.scale()
        return (x - self.window[0]) * x_scale + self.viewport[0], (y - self.window[1]) * y_scale + self.viewport[1]


@dataclass(frozen=True)
class _Text:
    text: str
    x: float  # of its left end
    baseline: float
    size: float
    widths: tuple[float, ...]  # of its characters
    is_bold: bool


class _Drawing:
    """The texts and the straight rules of a drawing, in pixels."""

    def __init__(self, data: bytes):
        self.texts: list[_Text] = []
        self.turned_texts: list[str] = []
        self.rules: list[tuple[float, float, float, float]] = []  # x0, top, x1, bottom
        self._data = data
        self._fonts: dict[int, _Font] = {}
        self._state = _State()
        with suppress(struct.error, OverflowError):  # what comes before the damage counts
            self._read_records(data)

    def _read_records(self, data):
        saved: list[_State] = []
        position = 0
        while position + 8 <= len(data):
            kind, size = struct.unpack_from("<II", data, position)
            if size < 8 or kind == _END_OF_FILE or len(self.texts) > _MAX_TEXTS:
                break
            if kind == _SAVE:
                saved.append(self._state)
            elif kind == _RESTORE:
                steps = -struct.unpack_from("<i", data, position + 8)[0]
                if 0 < steps <= len(saved):
                    self._state = saved[-steps]
                    del saved[-steps:]
            else:
                self._read_record(kind, position)
            position += size

    def _numbers(self, layout, position):
        return struct.unpack_from("<" + layout, self._data, position)

    def _read_record(self, kind, start):
        state, numbers = self._state, self._numbers
        if kind in (_TEXT_UTF16, _TEXT_LATIN1):
            self._read_text(start, kind == _TEXT_LATIN1)
        elif kind == _SMALL_TEXT:
            self._read_small_text(start)
        elif kind == _CREATE_FONT:
            number, height, _width, angle, _orientation, weight = numbers("Iiiiii", start + 8)
            # A height above 0 includes the space between lines.
            self._fonts[number] = _Font(-height if height < 0 else height / 1.17 or 12, weight >= 600, angle % 3600)
        elif kind == _SELECT_OBJECT:
            self._state = replace(state, font=self._fonts.get(numbers("I", start + 8)[0], state.font))
        elif kind == _SET_TEXT_ALIGN:
            self._state = replace(state, align=numbers("I", start + 8)[0])
        elif kind == _SET_MAP_MODE:
            self._state = replace(state, has_sizes=numbers("I", start + 8)[0] in _MAP_MODES_WITH_SIZES)
        elif kind in (_SET_WINDOW_SIZE, _SET_WINDOW_ORIGIN):
            pair = numbers("ii", start + 8)
            self._state = replace(state, window=(
                state.window[:2] + pair if kind == _SET_WINDOW_SIZE else pair + state.window[2:]))
        elif kind in (_SET_VIEWPORT_SIZE, _SET_VIEWPORT_ORIGIN):
            pair = numbers("ii", start + 8)
            self._state = replace(state, viewport=(
                state.viewport[:2] + pair if kind == _SET_VIEWPORT_SIZE else pair + state.viewport[2:]))
        elif kind == _SET_WORLD_TRANSFORM:
            self._state = replace(state, world=numbers("6f", start + 8))
        elif kind == _MODIFY_WORLD_TRANSFORM:
            self._state = replace(state, world=_join_transforms(
                state.world, numbers("6f", start + 8), numbers("I", start + 32)[0]))
        elif kind == _MOVE_TO:
            self._state = replace(state, position=numbers("ii", start + 8))
        elif kind == _LINE_TO:
            end = numbers("ii", start + 8)
            self._add_rule(*state.position, *end)
            self._state = replace(state, position=end)
        elif kind == _RECTANGLE:
            x0, top, x1, bottom = numbers("4i", start + 8)
            for side in ((x0, top, x1, top), (x0, bottom, x1, bottom), (x0, top, x0, bottom), (x1, top, x1, bottom)):
                self._add_rule(*side)
        elif kind == _COPY_BITS:
            x, y, width, height, action = numbers("iiiiI", start + 24)
            if action == _FILL_WITH_BRUSH:
                self._add_rule(x, y, x + width, y + height)

    def _add_rule(self, x0, y0, x1, y1):
        (x0, y0), (x1, y1) = self._state.place(x0, y0), self._state.place(x1, y1)
        width, height = abs(x1 - x0), abs(y1 - y0)
        if min(width, height) <= _MAX_RULE_WIDTH < max(width, height) and len(self.rules) < _MAX_TEXTS:
            self.rules.append((min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1)))

    def _read_text(self, start, is_latin1):
        x, y, count, text_start, options = self._numbers("iiIII", start + 36)
        widths_start, = self._numbers("I", start + 72)
        if options & _GLYPH_NUMBERS or not 0 < count < 10_000:
            return
        raw = self._data[start + text_start:start + text_start + count * (1 if is_latin1 else 2)]
        text = raw.decode("cp1252" if is_latin1 else "utf-16-le", "replace")
        widths = self._numbers(f"{count}i", start + widths_start) if widths_start else ()
        self._add_text(text, x, y, widths)

    def _read_small_text(self, start):
        x, y, count, options = self._numbers("iiII", start + 8)
        if options & _GLYPH_NUMBERS or not 0 < count < 10_000:
            return
        text_start = start + (36 if options & _NO_BOX else 52)
        is_latin1 = bool(options & _ONE_BYTE_CHARS)
        raw = self._data[text_start:text_start + count * (1 if is_latin1 else 2)]
        self._add_text(raw.decode("cp1252" if is_latin1 else "utf-16-le", "replace"), x, y, ())

    def _add_text(self, text, x, y, widths):
        state, font = self._state, self._state.font
        if not text.strip():
            return
        if font.angle or abs(state.world[1]) > 0.01 * abs(state.world[0]):
            self.turned_texts.append(text.strip())
            return
        x_scale, y_scale = state.scale()
        x_scale, y_scale = abs(x_scale * state.world[0]), abs(y_scale * state.world[3])
        size = font.size * y_scale
        if len(widths) == len(text):
            widths = tuple(max(0.0, width * x_scale) for width in widths)
        else:
            widths = (0.5 * size,) * len(text)
        x, y = state.place(x, y)
        align = state.align
        if align & _ALIGN_CENTER == _ALIGN_CENTER:
            x -= sum(widths) / 2
        elif align & _ALIGN_RIGHT:
            x -= sum(widths)
        if align & _ALIGN_BASELINE != _ALIGN_BASELINE:
            y += -0.2 * size if align & _ALIGN_BOTTOM else 0.9 * size
        if size > 0:
            self.texts.append(_Text(text, x, y, size, widths, font.is_bold))


def _join_transforms(world, change, mode):
    """The new world transform; the modes are: 1 none at all, 2 the change first, 3 the change last, 4 only the change."""
    if mode == 1:
        return _IDENTITY
    if mode not in (2, 3):
        return change
    (a, b, c, d, e, f), (g, h, i, j, k, m) = (change, world) if mode == 2 else (world, change)
    return (a * g + b * i, a * h + b * j, c * g + d * i, c * h + d * j, e * g + f * i + k, e * h + f * j + m)


def read_drawing(data: bytes, options) -> tuple[str, str]:
    """(Markdown of the tables in a drawing and the text around them, or "" without a table; all of its words)."""
    try:
        if data[:2] == b"\x1f\x8b":  # .emz
            data = zlib.decompressobj(31).decompress(data, _MAX_UNZIPPED_BYTES)
        if data[:4] != b"\1\0\0\0" or data[40:44] != b" EMF":
            return "", ""
        drawing = _Drawing(data)
    except zlib.error:
        return "", ""
    words = " ".join(" ".join([text.text for text in drawing.texts] + drawing.turned_texts).split())
    if len(words) > _MAX_DESCRIPTION_LENGTH:
        words = words[:_MAX_DESCRIPTION_LENGTH].rpartition(" ")[0] + " …"
    page = _write_page(drawing) if 4 <= len(drawing.texts) <= _MAX_TEXTS else None
    if page is None:
        return "", words
    from .pdf_converter import PdfConverter
    with TemporaryDirectory(prefix="hybrid-drawing-") as folder, progress.inside_embedded_file():
        path = Path(folder) / "drawing.pdf"
        path.write_bytes(page)
        try:
            markdown = PdfConverter(replace(options, pdf_mode="text", pdf_columns=1)).convert(path).markdown
        except Exception:  # the picture is there; its text is an extra
            return "", words
    in_tables = "".join(re.findall(r"(?m)^\|.*\|$|(?s:<table.*?</table>)", markdown))
    letters_in_tables = len(re.findall(r"\w", re.sub(r"<[^>]*>|&\w+;", "", in_tables)))
    if 2 * letters_in_tables < sum(len(re.findall(r"\w", text.text)) for text in drawing.texts):
        return "", words  # a chart or a diagram
    markdown = re.sub(r"\A<!-- Page 1 -->\s*", "", markdown).strip()
    # A title inside a picture is no heading of the document around it.
    return re.sub(r"(?m)^#{1,6} +(?:\*\*)?(.+?)(?:\*\*)?$", r"**\1**", markdown), words


def _write_page(drawing) -> bytes | None:
    """The drawing as a PDF with one page, or None when its size makes no sense."""
    from .picture_converter import join_pdf_objects
    points = _TEXT_SIZE / median(text.size for text in drawing.texts)  # of a pixel
    left = min(text.x for text in drawing.texts) - 20 / points
    top = min(text.baseline - text.size for text in drawing.texts) - 20 / points
    width = (max(text.x + sum(text.widths) for text in drawing.texts) - left) * points + 20
    height = (max(text.baseline for text in drawing.texts) - top) * points + 20
    if not (0 < width <= _MAX_PAGE_SIDE and 0 < height <= _MAX_PAGE_SIDE):
        return None
    numbers: dict[tuple[str, int], int] = {}  # every character with every width it has is a letter of the font
    commands = []
    for x0, rule_top, x1, rule_bottom in drawing.rules:
        x0, x1 = max(0.0, (x0 - left) * points), min(width, (x1 - left) * points)
        rule_top, rule_bottom = max(0.0, (rule_top - top) * points), min(height, (rule_bottom - top) * points)
        if x0 <= x1 and rule_top <= rule_bottom:
            commands.append("%.2f %.2f %.2f %.2f re f" % (
                x0, height - rule_bottom, max(0.4, x1 - x0), max(0.4, rule_bottom - rule_top)))
    for text in drawing.texts:
        letters = "".join("%04X" % numbers.setdefault(
            (char, min(9999, round(1000 * char_width / text.size))), len(numbers) + 1)
            for char, char_width in zip(text.text, text.widths))
        commands.append("BT /%s %.2f Tf %.2f %.2f Td <%s> Tj ET" % (
            "B" if text.is_bold else "R", text.size * points, (text.x - left) * points,
            height - (text.baseline - top) * points, letters))
    if len(numbers) > 0xFFF0:
        return None
    names = ["<%04X> <%s>" % (number, char.encode("utf-16-be", "replace").hex())
             for (char, _width), number in numbers.items()]
    unicode_map = "begincmap\n1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n" + "".join(
        "%d beginbfchar\n%s\nendbfchar\n" % (len(names[start:start + 100]), "\n".join(names[start:start + 100]))
        for start in range(0, len(names), 100)) + "endcmap"
    widths = " ".join(str(char_width) for _char, char_width in numbers)
    objects = [
        "<</Type/Catalog/Pages 2 0 R>>", "<</Type/Pages/Count 1/Kids[3 0 R]>>",
        "<</Type/Page/Parent 2 0 R/MediaBox[0 0 %.2f %.2f]/Resources<</Font<</R 5 0 R/B 6 0 R>>>>/Contents 4 0 R>>"
        % (width, height), _stream("\n".join(commands))]
    for number, name in ((7, "Helvetica"), (8, "Helvetica-Bold")):
        objects.append("<</Type/Font/Subtype/Type0/BaseFont/%s/Encoding/Identity-H/DescendantFonts[%d 0 R]"
                       "/ToUnicode 9 0 R>>" % (name, number))
    for name in ("Helvetica", "Helvetica-Bold"):
        objects.append("<</Type/Font/Subtype/CIDFontType2/BaseFont/%s/CIDSystemInfo<</Registry(Adobe)"
                       "/Ordering(Identity)/Supplement 0>>/FontDescriptor 10 0 R/DW 500/W[1[%s]]>>" % (name, widths))
    objects += [_stream(unicode_map), "<</Type/FontDescriptor/FontName/Helvetica/Flags 32/FontBBox[0 -200 1000 800]"
                "/ItalicAngle 0/Ascent 800/Descent -200/CapHeight 700/StemV 80>>"]
    return join_pdf_objects([item.encode("ascii") for item in objects])


def _stream(text: str) -> str:
    return f"<</Length {len(text)}>>stream\n{text}\nendstream"
