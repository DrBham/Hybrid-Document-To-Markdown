"""Read PowerPoint 97-2003 presentations (.ppt, .pps) as one local HTML page.

The page then goes through HtmlConverter. Order, wording and warnings follow
pptx_reader.SlideWriter, so a deck reads the same in both formats.
"""
from bisect import bisect_left, bisect_right
from dataclasses import dataclass, field, replace
from functools import cached_property
from html import escape
from io import BytesIO
from pathlib import PureWindowsPath
import re
import struct
import zlib

import olefile

from ..core import progress
from ..core.models import UnsupportedSource
from ..core.markdown_escaping import description_without_path
from ..embedded_media.picture_formats import convert_to_png
from .docx_structure import CODE_FONTS
from .embedded_files import convert_embedded_file, new_placeholder_block
from .office_crypto import rc4_cipher, rc4_key_function
from .office_package import DAMAGED_MESSAGE, open_compound_file
from .cell_format import BUILTIN_NUMBER_FORMATS, format_number
from .epub_reader import write_html_page
from .pptx_reader import HIDDEN_SLIDES_WARNING, list_number_text, safe_web_address, shapes_in_reading_order, join_inline_pieces, symbol_text

# Record types of [MS-PPT] and [MS-ODRAW] that lead to something a reader sees.
DOCUMENT, SLIDE, SLIDE_ATOM, NOTES, ENVIRONMENT, SLIDE_PERSIST = 0x3E8, 0x3EE, 0x3EF, 0x3F0, 0x3F2, 0x3F3
MASTER, SHOW_INFO = 0x3F8, 0x3F9
EXTERNALS, DRAWING_GROUP, DRAWING, FONTS, FONT = 0x409, 0x40B, 0x40C, 0x7D5, 0xFB7
OUTLINE_REF, TEXT_HEADER, TEXT_CHARS, TEXT_STYLE = 0xF9E, 0xF9F, 0xFA0, 0xFA1
MASTER_STYLE, TEXT_BYTES, NUMBERING = 0xFA3, 0xFA8, 0xFAC
STRING, HYPERLINK, HYPERLINK_ID, HEADERS, HEADERS_FLAGS, LINK_RANGE = 0xFBA, 0xFD7, 0xFD3, 0xFD9, 0xFDA, 0xFDF
SLIDE_LIST, ACTION, ACTION_ATOM, USER_EDIT, PERSIST_DIRECTORY, LOCK = 0xFF0, 0xFF2, 0xFF3, 0xFF5, 0x1772, 0x2F14
OBJECT_REF, PLACEHOLDER, NEW_PLACEHOLDER = 0xBC1, 0xBC3, 0x420
OBJECT_ATOM, MEDIA_ATOM, STORAGE = 0xFC3, 0x1004, 0x1011
TAGS, BINARY_TAG, TAG_DATA, COMMENT = 0x1388, 0x138A, 0x138B, 0x2EE0
BLIP_LIST, BLIP_ENTRY, SHAPE_GROUP, SHAPE = 0xF001, 0xF007, 0xF003, 0xF004
GROUP_SPACE, SHAPE_ATOM, TEXT_BOX, CHILD_ANCHOR, ANCHOR, SHAPE_DATA = 0xF009, 0xF00A, 0xF00D, 0xF00F, 0xF010, 0xF011
PROPERTIES = {0xF00B, 0xF121, 0xF122}
SLIDE_NUMBER = 0xFD8
MEDIA = {0x1005, 0x1006, 0x1007, 0x100D, 0x100E, 0x100F, 0x1010}  # film, sound, disc
FIELDS = {SLIDE_NUMBER, 0xFF7, 0xFF8, 0xFF9, 0xFFA, 0x1015}  # the others are dates, headers and footers
PLAIN = 0, None, 0, None  # the format of characters without a run
# Placeholders and shape types.
TITLES, EDGES, FOOTER, LINE = {13, 15, 17}, {7, 9, 10}, 9, 20
# Properties of a shape.
WORDART, PICTURE, PICTURE_NAME, NAME, DESCRIPTION, TABLE, HIDDEN = 0xC0, 0x104, 0x105, 0x380, 0x381, 0x39F, 0x3BF
FILL_KIND, FILL_PICTURE, FILLED = 0x180, 0x186, 0x1BF
ARRAYS = {0x145, 0x146, 0x151, 0x152, 0x155, 0x156, 0x157, 0x197, 0x1CF, 0x383, 0x3A0}
UNIT = 1587.5  # EMU in a master unit, 1/576 inch
MAX_GROUPS = 30  # nested
MAX_GRID = 6000  # cells of a table; PowerPoint stops at 75 rows and columns
OBJECTS_WARNING = "Embedded objects such as Excel sheets were not converted."
# Programs whose objects are nothing but a picture, and the types of a Microsoft Graph workbook.
PICTURE_PROGRAMS = {"Paint.Picture", "PBrush", "MSPhotoEd.3", "MSImager.1",
                    "MS_ClipArt_Gallery", "MS_ClipArt_Gallery.2", "MS_ClipArt_Gallery.5"}
GRAPH_BOOKS = {b"\x80\6\5\0", b"\x80\5\5\0"}
# PowerPoint 95: placeholders of titles and notes, and the records on the way to a text.
TITLES_95, NOTES_BODY_95, GROUPS_95 = {12, 15}, 14, {0xBC0, 0xBB8, 0xBC2, TEXT_STYLE, 0xFA2, 0xFE0}
WARNING_95 = "This file was saved by PowerPoint 95. Its text was read; pictures, tables and formatting were left out."
NUMBER_TYPES = ("alphaLcPeriod", "alphaUcPeriod", "arabicParenR", "arabicPeriod", "romanLcParenBoth", "romanLcParenR",
                "romanLcPeriod", "romanUcPeriod", "alphaLcParenBoth", "alphaLcParenR", "alphaUcParenBoth", "alphaUcParenR",
                "arabicParenBoth", "arabicPlain", "romanUcParenBoth", "romanUcParenR", "arabicPeriod", "arabicPeriod",
                "circleNumDbPlain", "circleNumWdWhitePlain", "circleNumWdBlackPlain")
# Control characters go; 0x80 to 0x9F are cp1252 letters that some programs stored without converting them.
CLEAN = {code: None for code in (*range(9), 12, 14, 15, *range(16, 32), 127, *range(0xF000, 0xF020))}
CLEAN.update({code: bytes([code]).decode("cp1252", "ignore") for code in range(0x80, 0xA0)})
CLEAN.update({10: "\v", 13: "\v", 0xFFFE: None, 0xFFFF: None})


class _Record:
    """The body of one record; looping over it gives the records it holds."""

    __slots__ = "data", "kind", "instance", "start", "end"

    def __init__(self, data=b"", kind=0, instance=0, start=0, end=0):
        self.data, self.kind, self.instance, self.start, self.end = data, kind, instance, start, end

    def __iter__(self):
        position = self.start
        while position + 8 <= self.end:
            head, kind, size = struct.unpack_from("<HHI", self.data, position)
            position += 8
            yield _Record(self.data, kind, head >> 4, position, min(position + size, self.end))
            position += size

    def __len__(self):
        return self.end - self.start

    def __bool__(self):
        return self.kind != 0

    def find(self, *path):
        """The first record at the end of a path of types, or an empty one."""
        record = self
        for kind in path:
            record = next((child for child in record if child.kind == kind), _Record())
        return record

    def number(self, offset=0, form="<I"):
        """A number in the body, 0 where a damaged record ends too early."""
        position = self.start + offset
        return struct.unpack_from(form, self.data, position)[0] if position + struct.calcsize(form) <= self.end else 0

    def body(self):
        return self.data[self.start:self.end]

    def text(self):
        """One character per code unit, because formats count those."""
        if self.kind == TEXT_BYTES:
            return self.body().decode("latin-1")
        return "".join(map(chr, struct.unpack_from(f"<{len(self) // 2}H", self.data, self.start)))


def _clean(text):
    """Text as Markdown can hold it; a line break inside a paragraph stays as a vertical tab."""
    if any("\ud800" <= character <= "\udfff" for character in text):
        text = text.encode("utf-16-le", "surrogatepass").decode("utf-16-le", "replace")
    return text.translate(CLEAN)


def _string(data):
    """A text that ends at its first NUL."""
    return _clean(data[:len(data) // 2 * 2].decode("utf-16-le", "replace").split("\0")[0]).strip()


def _paragraph_format(record, at):
    """(whether a bullet shows, None when the master decides; the next position) of a TextPFException."""
    masks, bullet = record.number(at), None
    at += 4
    if masks & 0xF:
        bullet = bool(record.number(at, "<H") & 1) if masks & 1 else None
        at += 2
    for bit, size in ((7, 2), (4, 2), (6, 2), (5, 4), (11, 2), (12, 2), (13, 2), (14, 2), (8, 2), (10, 2), (15, 2)):
        at += size * (masks >> bit & 1)
    if masks >> 20 & 1:
        at += 2 + 4 * record.number(at, "<H")
    return bullet, at + 2 * (masks >> 16 & 1) + 2 * bool(masks & 0xE0000) + 2 * (masks >> 21 & 1)


def _character_format(record, at):
    """((style bits, font number or None, raised or lowered, font number for symbols), next position) of a TextCFException."""
    masks, style, font, position, symbols = record.number(at), 0, None, 0, None
    at += 4
    if masks & 0xFFFF:
        style = record.number(at, "<H")
        at += 2
    if masks >> 16 & 1:
        font = record.number(at, "<H")
        at += 2
    at += 2 * (masks >> 21 & 1) + 2 * (masks >> 22 & 1)
    if masks >> 23 & 1:
        symbols = record.number(at, "<H")
        at += 2
    at += 2 * (masks >> 17 & 1) + 4 * (masks >> 18 & 1)
    if masks >> 19 & 1:
        position = record.number(at, "<h")
        at += 2
    return (style & masks & 3 | style & 0x3C00, font, position, symbols), at


def _numbering(record):
    """(number type, first number) or None for each run of a StyleTextProp9Atom."""
    runs, at = [], 0
    while at + 12 <= len(record):
        masks, automatic, scheme = record.number(at), 0, (3, 1)
        at += 4 + 2 * (masks >> 23 & 1)
        if masks >> 25 & 1:
            automatic = record.number(at, "<H")
            at += 2
        if masks >> 24 & 1:
            scheme = record.number(at, "<H"), record.number(at + 2, "<H")
            at += 4
        at += 4 + 4 * (record.number(at) >> 20 & 1)
        special = record.number(at)
        at += 4 + 2 * ((special & 7).bit_count() + (special >> 6 & 1)) + 4 * (special >> 5 & 1)
        if special >> 9 & 1:
            at += 4 + 4 * record.number(at)
        runs.append(scheme if automatic else None)
    return runs


@dataclass(eq=False)
class _Text:
    """One text body: its characters and the runs that format them, each run as (first character, ...)."""
    kind: int = 4  # 0 title, 1 body, 2 notes, 4 other, 5 centred body, 6 centred title, 7 half body, 8 quarter body
    text: str = ""
    paragraphs: list = field(default_factory=list)
    runs: list = field(default_factory=list)
    links: list = field(default_factory=list)
    fields: dict = field(default_factory=dict)
    numbering: list = field(default_factory=list)
    link: int | None = None  # of the whole shape

    @cached_property
    def boundaries(self):
        """Every position where the look of a character may change, in order."""
        points = {run[0] for run in self.runs} | set(self.fields) | {position + 1 for position in self.fields}
        return sorted(points.union(*(link[:2] for link in self.links)))

    def changes(self, start, end):
        """The start and the boundaries before the end."""
        return [start, *self.boundaries[bisect_right(self.boundaries, start):bisect_left(self.boundaries, end)]]

    def style(self, record):
        total, at, done = len(self.text) + 1, 0, 0
        while done < total and at + 10 <= len(record):
            count, level = record.number(at), record.number(at + 4, "<H")
            bullet, at = _paragraph_format(record, at + 6)
            self.paragraphs.append((done, min(level, 4), bullet))
            done += count
        done = 0
        while done < total and at + 8 <= len(record):
            count = record.number(at)
            character, at = _character_format(record, at + 4)
            self.runs.append((done, *character))
            done += count


def _at(runs, position, default):
    """The format of a character: the run that holds it."""
    index = bisect_right(runs, position, key=lambda run: run[0]) - 1
    return runs[index][1:] if index >= 0 else default


def _hyperlink(record):
    """The hyperlink number of a mouse click; None for other actions and for the mouse passing over."""
    atom = record.find(ACTION_ATOM)
    return atom.number(4) if record.instance == 0 and atom.number(8, "<B") == 4 else None


def _texts(records):
    """The text bodies in a row of records; each starts with its header."""
    texts, target = [], None
    for record in records:
        if record.kind == TEXT_HEADER or record.kind in {TEXT_CHARS, TEXT_BYTES} and not texts:
            texts.append(_Text(record.number() if record.kind == TEXT_HEADER else 4))
        if not texts:
            continue
        text = texts[-1]
        if record.kind in {TEXT_CHARS, TEXT_BYTES}:
            text.text = record.text()
        elif record.kind == TEXT_STYLE:
            text.style(record)
        elif record.kind in FIELDS:
            text.fields[record.number()] = record.kind
        elif record.kind == ACTION:
            target = _hyperlink(record)
        elif record.kind == LINK_RANGE:
            if target:
                text.links.append((record.number(), record.number(4), target))
            target = None
    for text in texts:
        text.links.sort()
    return texts


def _unbold(content):
    """Drop bold around all of a header cell, which is emphasized already."""
    bold = re.search("<strong>(.*?)</strong>", content)
    whole = bold and re.sub("<[^>]*>", "", bold[1]).strip() == re.sub("<[^>]*>", "", content).strip()
    return re.sub("</?strong>", "", content) if whole else content


def _number_type(bullet):
    return NUMBER_TYPES[bullet[0]] if bullet[0] < len(NUMBER_TYPES) else "arabicPeriod"


def _tags(record, name):
    """The records a later PowerPoint version stored under its name inside this record."""
    for tag in record.find(TAGS):
        if tag.kind == BINARY_TAG and tag.find(STRING).text() == name:
            yield from tag.find(TAG_DATA)


def _properties(record):
    """{number: (value, data)} of a shape's property table."""
    table, count = {}, min(record.instance, len(record) // 6)
    at = 6 * count
    for index in range(count):
        number, value = record.number(6 * index, "<H"), record.number(6 * index + 2)
        data = b""
        if number & 0x8000:
            size = value
            if number & 0x3FFF in ARRAYS and size:
                each = record.number(at + 4, "<H")
                each = 4 if each == 0xFFF0 else each
                size += 6 * (record.number(at, "<H") * each == size)  # some programs do not count the array's head
            data = record.data[record.start + at:min(record.start + at + size, record.end)]
            at += size
        table[number & 0x3FFF] = value, data
    return table


@dataclass(eq=False)
class _Shape:
    kind: int = 0
    left: float = 0  # these four in EMU on the slide, as shapes_in_reading_order compares them
    top: float = 0
    right: float = 0
    bottom: float = 0
    placeholder: int = 0
    link: int | None = None
    object: int = 0
    text: _Text | None = None
    properties: dict = field(default_factory=dict)
    children: list | None = None

    def string(self, key):
        return _string(self.properties.get(key, (0, b""))[1])

    def on(self, key, bits):
        return self.properties.get(key, (0,))[0] & bits == bits


class _Deck:
    """The live records of one presentation."""

    def __init__(self, streams, folder, options, password=None):
        self.folder, self.options = folder, options
        self.stream, self.pictures, user = (
            _Record(streams[name], end=len(streams[name])) for name in ("PowerPoint Document", "Pictures", "Current User"))
        self.key = None
        self.places, document = self.directory(user.number(16))
        if user.number(12) == 0xF3D1C4DF:
            self.key = rc4_key_function(self.live(self.record(user.number(16)).number(28), LOCK).body(), password)
            self.sealed = self.stream.end + self.pictures.end  # bytes still to open: no record of a sound file is in two places
        self.document = self.live(document, DOCUMENT)
        if not self.document:
            raise UnsupportedSource(DAMAGED_MESSAGE)
        environment = self.document.find(ENVIRONMENT)
        self.fonts = [_string(font.body()[:64]).lower() for font in environment.find(FONTS) if font.kind == FONT]
        externals = self.document.find(EXTERNALS)
        self.links = dict(filter(None, map(self.address, externals)))
        self.objects = {record.find(OBJECT_ATOM).number(8): record for record in externals if record.find(OBJECT_ATOM)}
        self.media = {atom.number() for record in externals if record.kind in MEDIA
                      for atom in (record.find(MEDIA_ATOM), record.find(0x1005, MEDIA_ATOM)) if atom}
        self.parts = {}  # finished Markdown by token
        # What pictures may still take in the Markdown, and compressed data in memory.
        self.room = min(options.max_uncompressed_bytes, options.max_output_bytes // 2)
        self.unpacked = options.max_uncompressed_bytes
        self.footers, self.converted, self.backdrops = {}, set(), set()
        self.blips = [entry for entry in self.document.find(DRAWING_GROUP, 0xF000, BLIP_LIST)]
        self.defaults = self.bullets(environment)
        self.saved, self.warnings, self.edges, self.comments = {}, [], [], []
        lists = {record.instance: list(self.pages(record)) for record in self.document if record.kind == SLIDE_LIST}
        self.slides = lists.get(0, [])
        self.masters = {slide: self.live(place, MASTER, SLIDE) for place, slide, _ in lists.get(1, [])}
        self.notes = {slide: place for place, slide, _ in lists.get(2, [])}
        self.styles = {}
        self.headers = {record.instance: record for record in self.document if record.kind == HEADERS}

    def warn(self, message):
        if message not in self.warnings:
            self.warnings.append(message)

    # The file ----------------------------------------------------------------------

    def record(self, position):
        """The record at a position of the main stream."""
        return next(iter(_Record(self.stream.data, start=position, end=self.stream.end)), _Record())

    def live(self, number, *kinds):
        """The newest version of a persist object, or an empty record."""
        if number not in self.places:
            return _Record()
        record = self.opened(self.stream, self.places[number], number) if self.key else self.record(self.places[number])
        return record if record.kind in kinds else _Record()

    def opened(self, stream, place, number, picture=False):
        """A locked record. A picture is locked in parts: its head, each digest, what stands before its content, and the content."""
        key = self.key(number)
        head = rc4_cipher(key, stream.data[place:place + 8])
        data = stream.data[place:place + 8 + int.from_bytes(head[4:], "little")]
        if len(data) > self.sealed or len(head) < 8:
            return _Record()
        self.sealed -= len(data)
        cuts = [0, len(data)]
        if picture:
            digests = 8, 24, *((40,) if head[0] & 16 else ())
            cuts[1:1] = *digests, digests[-1] + (34 if head[2] in {0x1A, 0x1B, 0x1C} else 1)
        data = b"".join(rc4_cipher(key, data[start:end]) for start, end in zip(cuts, cuts[1:]))
        return next(iter(_Record(data, end=len(data))), _Record())

    def unzip(self, data):
        """Unpacked data, empty where it is damaged or the file unpacks to more than the app allows."""
        try:
            data = zlib.decompressobj().decompress(data, self.unpacked) if self.unpacked > 0 else b""
        except zlib.error:
            return b""
        self.unpacked -= len(data)
        return data

    def directory(self, position):
        """{object number: position} from the chain of edits, newest first, and the number of the document."""
        places, document, seen = {}, 0, set()
        while position and position not in seen:
            seen.add(position)
            edit = self.record(position)
            if edit.kind != USER_EDIT:
                break
            document = document or edit.number(16)
            for number, place in self.entries(self.record(edit.number(12))):
                places.setdefault(number, place)
            position = edit.number(8)
        if position or document not in places:  # a damaged chain; edits are appended in order
            found = {}
            for record in self.stream:
                found.update(self.entries(record))
                document = document or record.kind == USER_EDIT and record.number(16)
            places = found | places
        return places, document

    @staticmethod
    def entries(table):
        at = 0
        while table.kind == PERSIST_DIRECTORY and at + 4 <= len(table):
            head = table.number(at)
            count = min(head >> 20, (len(table) - at - 4) // 4)
            for index in range(count):
                yield (head & 0xFFFFF) + index, table.number(at + 4 + 4 * index)
            at += 4 + 4 * count

    def pages(self, record):
        """(object number, slide number, texts of the outline) of each entry in a list of slides, each page once."""
        entries, used = [], set()
        for part in record:
            if part.kind == SLIDE_PERSIST:
                entries.append((part.number(), part.number(12), []))
            elif entries:
                entries[-1][2].append(part)
        for place, slide, parts in entries:
            position = self.places.get(place, f"missing {place}")
            if position not in used:
                used.add(position)
                yield place, slide, parts

    @staticmethod
    def address(record):
        """(number, address) of a hyperlink in the list of external objects."""
        texts = {part.instance: _clean(part.text()).strip("\0 ") for part in record if part.kind == STRING}
        if record.kind != HYPERLINK or not texts.get(1):
            return None  # another object, or a place inside this deck
        place = texts.get(3)
        address = texts[1] + ("#" + place if place and "#" not in texts[1] else "")
        return (record.find(HYPERLINK_ID).number(), address) if len(address) < 4096 else None

    @staticmethod
    def bullets(record):
        """{text type: whether each level has a bullet} of the text styles in a master or in the document."""
        styles = {}
        for atom in record:
            if atom.kind != MASTER_STYLE:
                continue
            at, bullet, levels = 2, None, []
            for _ in range(min(atom.number(0, "<H"), 5)):
                at += 2 * (atom.instance >= 5)
                own, at = _paragraph_format(atom, at)
                _, at = _character_format(atom, at)
                bullet = bullet if own is None else own
                levels.append(bullet)
            styles[atom.instance] = levels
        return styles

    def master(self, page):
        """The text styles of the page's master; a title master passes on to its main master."""
        number = page.find(SLIDE_ATOM).number(12)
        master = self.masters.get(number, _Record())
        if master.kind == SLIDE:
            number = master.find(SLIDE_ATOM).number(12)
            master = self.masters.get(number, _Record())
        if number not in self.styles:
            self.styles[number] = self.bullets(master)
        return self.styles[number]

    # Shapes -------------------------------------------------------------------------

    def shapes(self, page, outline):
        """The shapes on a slide or notes page, groups with their members inside."""
        root = page.find(DRAWING, 0xF002, SHAPE_GROUP)
        return self.group(root, None, outline, 0).children if root else []

    def group(self, record, space, outline, depth):
        group, inner = _Shape(children=[]), None
        for index, part in enumerate(record):
            if index == 0:  # the group itself
                group = self.shape(part, space, outline) or group
                group.children = []
                left, top, right, bottom = (part.find(GROUP_SPACE).number(at, "<i") for at in (0, 4, 8, 12))
                if depth and right > left and bottom > top:
                    wide, high = (group.right - group.left) / (right - left), (group.bottom - group.top) / (bottom - top)
                    inner = group.left - left * wide, wide, group.top - top * high, high
                continue
            member = None
            if part.kind == SHAPE:
                member = self.shape(part, inner, outline)
            elif part.kind == SHAPE_GROUP and depth < MAX_GROUPS:
                member = self.group(part, inner, outline, depth + 1)
            elif part.kind == SHAPE_GROUP:
                self.warn("Shapes in too many nested groups were left out.")
            if member is not None:
                group.children.append(member)
        return group

    def shape(self, record, space, outline):
        shape, numbering = _Shape(), []
        for part in record:
            if part.kind == SHAPE_ATOM:
                shape.kind = part.instance
                if part.number(4) & 8:
                    return None  # deleted
            elif part.kind in PROPERTIES:
                shape.properties.update(_properties(part))
            elif part.kind == ANCHOR:
                form, step = ("<h", 2) if len(part) < 16 else ("<i", 4)
                shape.top, shape.left, shape.right, shape.bottom = (part.number(step * at, form) * UNIT for at in range(4))
            elif part.kind == CHILD_ANCHOR:
                x, wide, y, high = space or (0, UNIT, 0, UNIT)
                left, top, right, bottom = (part.number(at, "<i") for at in (0, 4, 8, 12))
                shape.left, shape.right = x + left * wide, x + right * wide
                shape.top, shape.bottom = y + top * high, y + bottom * high
            elif part.kind == TEXT_BOX:
                reference = part.find(OUTLINE_REF)
                texts, index = (outline, reference.number()) if reference else (_texts(part), 0)
                if index < len(texts):
                    shape.text, texts[index] = texts[index], None  # each text has one shape
            elif part.kind == SHAPE_DATA:
                for data in part:
                    if data.kind in {PLACEHOLDER, NEW_PLACEHOLDER}:
                        shape.placeholder = data.number(4 if data.kind == PLACEHOLDER else 0, "<B")
                    elif data.kind == OBJECT_REF:
                        shape.object = data.number()
                    elif data.kind == ACTION:
                        shape.link = _hyperlink(data) or shape.link
                numbering = next((_numbering(data) for data in _tags(part, "___PPT9") if data.kind == NUMBERING), [])
        if shape.text is not None:
            shape.text.numbering, shape.text.link = numbering, shape.link
        return shape

    # Text ---------------------------------------------------------------------------

    def runs(self, text, start, end, plain=False):
        """Inline HTML of the characters of one paragraph; ``plain`` drops emphasis, for titles."""
        points, pieces = text.changes(start, end) + [end], []
        for left, right in zip(points, points[1:]):
            style, font, position, symbols = _at(text.runs, left, PLAIN)
            if left in text.fields and text.text[left] == "*":
                content = str(self.number) if text.fields[left] == SLIDE_NUMBER else ""
            else:
                content = _clean(text.text[left:right])
                fonts = (self.fonts[number] for number in (symbols, font) if number is not None and number < len(self.fonts))
                content = symbol_text(content, *fonts)
            tags = [("sup" if position > 0 else "sub")] if position and content.strip() else []
            if not plain:
                tags += [tag for tag, bit in (("strong", 1), ("em", 2)) if style & bit]
            index = bisect_right(text.links, (left, float("inf"))) - 1
            link = text.links[index][2] if index >= 0 and left < text.links[index][1] else text.link
            pieces.append((tags, self.links.get(link), escape(content, quote=False).replace("\v", "<br>")))
        return join_inline_pieces(pieces)

    def paragraphs(self, text):
        """(first character, last character + 1, level, bullet) of each paragraph with something in it.

        The bullet is None, "bullet" or (number type, first number).
        """
        kind, start = text.kind, 0
        inherited = [None] * 5
        for style in (self.defaults.get(4), self.style.get({5: 1, 6: 0, 7: 1, 8: 1}.get(kind)), self.style.get(kind)):
            for level, bullet in enumerate(style or ()):
                inherited[level] = inherited[level] if bullet is None else bullet
        for line in text.text.split("\r"):
            level, bullet = _at(text.paragraphs, start, (0, None))
            bullet = "bullet" if (inherited[level] if bullet is None else bullet) else None
            if bullet and text.numbering:
                run = _at(text.runs, start, PLAIN)[0] >> 10
                bullet = run < len(text.numbering) and text.numbering[run] or bullet
            if _clean(line).strip():
                yield start, start + len(line), level, bullet
            start += len(line) + 1

    def body(self, text):
        """Paragraphs, nested lists and code of one text body, as SlideWriter.text writes them."""
        output, stack, counters, kinds = [], [], {}, {}  # stack: (level, list tag)

        def close(level=-1):
            while stack and stack[-1][0] > level:
                output.append(f"</li></{stack.pop()[1]}>")

        for start, end, level, bullet in self.paragraphs(text):
            content = self.runs(text, start, end)
            if not re.sub(r"<[^>]*>|\s", "", content):
                continue
            if bullet is None:
                close()
                if self.is_code(text, start, end):
                    line = self.runs(text, start, end, plain=True)
                    if output and output[-1] == "</pre>":
                        output[-1:] = ["\n", line, "</pre>"]
                    else:
                        output += ["<pre>", line, "</pre>"]
                else:
                    output.append(f"<p>{content}</p>")
                continue
            label, kind, name = "", "ul", ""
            if bullet != "bullet":
                name = _number_type(bullet)
                kind = "ol" if name.startswith("arabic") else "ul"
            close(level)
            if stack and stack[-1][0] == level:
                output.append("</li>")
                if kinds[level] != bullet:  # another kind of number, or another start
                    output.append(f"</{stack.pop()[1]}>")
            if not stack or stack[-1][0] < level:
                output.append(f'<ol start="{bullet[1]}">' if kind == "ol" else "<ul>")
                stack.append((level, kind))
                counters[level] = 0
            kinds[level] = bullet
            if kind == "ul" and name:
                value = counters[level] + bullet[1]
                counters[level] += 1
                label = list_number_text(name, value)
            output.append(f"<li>{label}{content}")
        close()
        return "".join(output)

    def is_code(self, text, start, end):
        fonts = {_at(text.runs, position, PLAIN)[1] for position in text.changes(start, end)}
        return all(font is not None and font < len(self.fonts) and self.fonts[font] in CODE_FONTS for font in fonts)

    def heading(self, text):
        lines = [self.runs(text, start, end, plain=True) for start, end, *_ in self.paragraphs(text)]
        return " ".join(line.replace("<br>", " ") for line in lines).strip()

    # Slides -------------------------------------------------------------------------

    def table(self, group):
        """A table is a group: a shape per cell, and lines for the borders."""
        cells = [shape for shape in group.children if shape.kind != LINE and shape.children is None]
        tops, lefts = sorted({round(cell.top) for cell in cells}), sorted({round(cell.left) for cell in cells})
        if max(len(cells), len(tops) * len(lefts)) > MAX_GRID:
            return "".join(self.drawn(cell) for cell in shapes_in_reading_order(cells))
        rows, columns = ({place: index for index, place in enumerate(places)} for places in (tops, lefts))
        grid, covered = {}, set()
        for cell in cells:
            row, column = rows[round(cell.top)], columns[round(cell.left)]
            down = max(1, bisect_right(tops, round(cell.bottom) - 1) - row)
            across = max(1, bisect_right(lefts, round(cell.right) - 1) - column)
            lines, counted = [], {}
            for start, end, level, bullet in self.paragraphs(cell.text) if cell.text else ():
                line = self.runs(cell.text, start, end)
                if isinstance(bullet, tuple):
                    line = list_number_text(_number_type(bullet), bullet[1] + counted.setdefault((level, bullet), 0)) + line
                    counted[level, bullet] += 1
                lines.append(line)
            content = grid.get((row, column), (0, 0, ""))[2] + "".join(f"<p>{line}</p>" for line in lines)
            grid[row, column] = down, across, content
            covered |= {(row + y, column + x) for y in range(down) for x in range(across)} - {(row, column)}
        covered -= grid.keys()  # cells that overlap keep their text
        merged, output = bool(covered), ""
        for row in range(len(rows)):
            output += "<tr>"
            for column in range(len(columns)):
                if (row, column) in covered:
                    continue
                down, across, content = grid.get((row, column), (1, 1, ""))
                if row or merged:
                    spans = (f' colspan="{across}"' if across > 1 else "") + (f' rowspan="{down}"' if down > 1 else "")
                    output += f"<td{spans}>{content}</td>"
                else:
                    output += f"<th>{_unbold(content)}</th>"
            output += "</tr>" + "\n" * merged
        return f'<table role="table">{output}</table>' if cells else ""

    def hidden(self, shape):
        return shape.on(HIDDEN, 0x20002) and not self.options.include_hidden

    def drawn(self, shape):
        """The HTML of one shape that is not a title."""
        if self.hidden(shape):
            self.warn("Hidden slide objects were skipped.")
            return ""
        if shape.children is not None:
            if shape.on(TABLE, 1):
                return self.table(shape)
            return self.description(shape) + "".join(self.drawn(child) for child in shapes_in_reading_order(shape.children)) + self.click(shape)
        output, number = "", shape.properties.get(PICTURE, (0,))[0]
        if not number and shape.properties.get(FILL_KIND, (0,))[0] == 3 and shape.properties.get(FILLED, (0x10,))[0] & 0x10:
            number = shape.properties.get(FILL_PICTURE, (0,))[0]  # a picture stretched over the shape, not tiles
        if shape.object in self.objects:
            output = self.embedded(shape, number)
        elif number:
            output = f"<p>{self.picture(number, shape)}</p>"
        if shape.object in self.media:
            self.warn("Embedded audio and video were left out.")
        text = shape.text
        if text is None or not text.text.strip():
            art = shape.string(WORDART)
            if not output and not art.strip():
                return self.description(shape) + self.click(shape)
            return output + "".join(f"<p>{escape(line)}</p>" for line in re.split(r"[\r\n\v]+", art) if line.strip())
        if shape.placeholder in EDGES:
            words = " ".join(self.heading(text).split())
            self.edges += [words] if words else []
            return output
        if set(text.fields.values()) == {SLIDE_NUMBER} and re.fullmatch(r"\W*\d*\W*", _clean(text.text)):
            return output  # the slide marker already carries the number
        return output + self.body(text)

    def click(self, shape):
        """The address that a click on a shape without text opens."""
        url = self.links.get(shape.link)
        return safe_web_address(url) if url else ""

    @staticmethod
    def description(shape):
        """The alternative text that a person wrote for a drawing."""
        text = " ".join(description_without_path(_clean(shape.string(DESCRIPTION))).split())
        return f"<p>{escape(f'[Alternative text: {text}]', quote=False)}</p>" if text else ""

    def embedded(self, shape, picture):
        """An object of another program: its own content, else its picture, else its name."""
        record = self.objects[shape.object]
        names = {part.instance: _string(part.body()) for part in record if part.kind == STRING}
        label = names.get(1) or names.get(2) or "object"
        place = record.find(OBJECT_ATOM).number(16)
        chart, content = False, ""
        if self.places.get(place) not in self.converted:  # a copy on another slide is shown as its picture
            self.converted.add(self.places.get(place))
            chart, content = self.content(self.live(place, STORAGE), label, names.get(2, ""))
        if content and not (chart and picture):
            return content
        if not content and names.get(2) not in PICTURE_PROGRAMS:
            self.warn(OBJECTS_WARNING)
        if picture:
            return f"<p>{self.picture(picture, shape, label)}</p>" + content
        return f"<p>{escape(f'[Embedded object: {label}]')}</p>"

    def content(self, record, label, program):
        """(whether it is a chart, HTML) of a stored object; no HTML for a program whose files the app cannot read."""
        data = record.body()
        if record.instance == 1:  # compressed behind its size
            data = self.unzip(data[4:])
        try:
            with open_compound_file(BytesIO(data)) as container:
                def stream(*names):
                    return next((container.openstream(name).read() for name in names if container.exists(name)
                                 and container.get_type(name) == olefile.STGTY_STREAM), b"")

                book, package, native = stream("Workbook", "Book"), stream("Package"), stream("\x01Ole10Native")
                kind = (".xls" if book else ".doc" if container.exists("WordDocument")
                        else ".ppt" if container.exists("PowerPoint Document") else "")
        except Exception:  # olefile has no common error for damaged files
            return False, ""
        if program.startswith("MSGraph") or book[4:8] in GRAPH_BOOKS:
            return True, _graph(book)
        name = label + kind
        if package:
            data, name = package, label + {"Word": ".docx", "Powe": ".pptx"}.get(program[:4], ".xlsx")
        elif not kind and program == "Package":
            name, data = _attachment(native)
        elif not kind:
            return False, ""
        # A slide shows the results of a sheet, never its formulas.
        markdown, warnings = convert_embedded_file(data, name, replace(self.options, spreadsheet_view="cached"))
        for warning in warnings:
            self.warn(warning)
        if not markdown:
            return False, f"<p>{escape(f'[Embedded object: {name}]')}</p>" if data is not package and not kind else ""
        if name.endswith((".ppt", ".pptx")):
            markdown = re.sub(r"^<!-- Slide number: \d+ -->\n*", "", markdown, flags=re.M)
        token = new_placeholder_block()
        self.parts[token] = markdown
        return "Chart" in program, f"<div>{token}</div>"

    def picture(self, number, shape, name=""):
        """An <img> for picture ``number`` of the deck, or its name where it cannot be shown."""
        label = shape.string(DESCRIPTION) or name or shape.string(PICTURE_NAME) or shape.string(NAME) or "Picture"
        if re.match(r"[A-Za-z]:\\|\\\\", label):  # the path on the author's computer
            label = PureWindowsPath(label).name or "Picture"
        label = re.split(r"\s+[0-9A-F]{8}\S", label)[0]  # Macs wrote the disk behind the file name
        entry = self.blips[number - 1] if number <= len(self.blips) else _Record()
        place = entry.number(28) if entry.kind == BLIP_ENTRY else None  # some programs list a picture once per use
        first = place not in self.saved
        if first:
            data, suffix = self.blip(place)
            if data:
                (self.folder / f"image{number}{suffix}").write_bytes(data)
            self.saved[place] = (f"image{number}{suffix}", len(data)) if data else ("", 0)
        name, size = self.saved[place]
        if not name or size > (self.room if first else self.room // 2):  # new pictures go before copies of old ones
            self.warn("Some pictures are missing or in a format Markdown viewers cannot show." if not name else
                      "Some pictures were left out because the Markdown would become too large.")
            return escape(f"[Picture not included: {label}]")
        self.room -= size
        image = f'<img src="{name}" alt="{escape(label)}">'
        url = self.links.get(shape.link)
        return f'<a href="{escape(url)}">{image}</a>' if url else image

    def blip(self, place):
        """(data, suffix) of the picture at a place in its stream, or (None, "")."""
        if place is None:
            return None, ""
        record = (self.opened(self.pictures, place, 0, picture=True) if self.key
                  else next(iter(_Record(self.pictures.data, start=place, end=self.pictures.end)), _Record()))
        if not 0xF01A <= record.kind <= 0xF02A:
            return None, ""
        at = record.start + (32 if record.instance & 1 else 16)
        if record.kind in {0xF01A, 0xF01B, 0xF01C}:  # EMF, WMF, PICT behind a header of 34 bytes
            data = record.data[at + 34:record.end]
            if record.data[at + 32:at + 33] == b"\0":
                data = self.unzip(data)
        else:
            data = record.data[at + 1:record.end]
        if data.startswith(b"\x89PNG"):
            return data, ".png"
        if data.startswith(b"\xff\xd8"):
            return data, ".jpg"
        if data.startswith(b"GIF8"):
            return data, ".gif"
        data = convert_to_png(data)
        return data, ".png"

    def slide(self, page, outline):
        """One slide as HTML: title, shapes from top to bottom, notes."""
        self.style = self.master(page)
        shapes = shapes_in_reading_order(self.shapes(page, outline))
        texts = [shape for shape in shapes if shape.text is not None and not self.hidden(shape)]
        titles = [shape for shape in texts if shape.placeholder in TITLES]
        if not titles:  # a title that lost its placeholder keeps its kind of text
            loose = [shape for shape in texts if shape.text.kind in {0, 6}]
            titles = loose if len(loose) == 1 else []
        headings = [self.heading(shape.text) for shape in titles]
        output = "".join(f"<h1>{heading}</h1>" for heading in headings if heading)
        output += "".join(self.drawn(shape) for shape in shapes if shape not in titles)
        self.backdrop(page)
        self.furniture(page.find(HEADERS) or self.headers.get(3, _Record()),
                       self.masters.get(page.find(SLIDE_ATOM).number(12)))
        notes = self.live(self.notes.pop(page.find(SLIDE_ATOM).number(16), None), NOTES)
        if not notes:
            return output
        self.furniture(notes.find(HEADERS) or self.headers.get(4, _Record()))
        body = "".join(map(self.drawn, shapes_in_reading_order(self.shapes(notes, []))))
        return output + ("<h3>Notes:</h3>" + body if body else "")

    def backdrop(self, page):
        """Text that the masters put on every slide, such as "Confidential"."""
        def collect(shapes):
            for shape in shapes:
                if self.hidden(shape) or shape.placeholder:
                    continue
                collect(shapes_in_reading_order(shape.children or ()))
                text = shape.text.text if shape.text else shape.string(WORDART)
                fields = shape.text.fields if shape.text else {}
                words = " ".join(_clean("".join(sign for at, sign in enumerate(text) if at not in fields)).split())
                number = SLIDE_NUMBER in fields.values() and re.fullmatch(r"\W*\w*\W*", words)  # "Page 3"
                self.edges += [escape(words, quote=False)] if re.search(r"\w", words) and not number else []

        for _ in range(2):  # a title master shows what is on its main master
            atom = page.find(SLIDE_ATOM)
            page = self.masters.get(atom.number(12))
            if not page or not atom.number(20, "<H") & 1:
                return
            if page not in self.backdrops:
                self.backdrops.add(page)
                collect(shapes_in_reading_order(self.shapes(page, [])))

    def furniture(self, headers, master=None):
        """Header, footer and fixed date of a page; a footer without a text of its own shows the master's."""
        flags = headers.find(HEADERS_FLAGS).number(2, "<H")
        texts = {part.instance: _clean(part.text()) for part in headers if part.kind == STRING}
        if master and flags & 32 and not texts.get(2):
            if master not in self.footers:
                self.footers[master] = next((
                    _clean(shape.text.text) for shape in self.shapes(master, [])
                    if shape.placeholder == FOOTER and shape.text is not None and not shape.text.fields), "")
            texts[2] = self.footers[master]
        for which, flag in ((0, 4), (1, 16), (2, 32)):
            words = " ".join(texts.get(which, "").split())
            self.edges += [escape(words, quote=False)] if words and flags & flag else []

    def slide_comments(self, page, number):
        for record in _tags(page, "___PPT10"):
            parts = {part.instance: " ".join(_clean(part.text()).split()) for part in record if part.kind == STRING}
            author, text = parts.get(0), parts.get(1)
            if record.kind == COMMENT and text:
                self.comments.append(escape(f"Slide {number}" + (f" ({author})" if author else "") + f": {text}", quote=False))

    def convert(self):
        blocks, hidden = [], []
        for number, (place, _, outline) in enumerate(self.slides, 1):
            token = new_placeholder_block()
            self.parts[token] = f"<!-- Slide number: {number} -->"
            blocks.append(f"<div>{token}</div>")
            page, self.number = self.live(place, SLIDE), number
            if page.find(SHOW_INFO).number(10, "<H") & 4 and not self.options.include_hidden:
                hidden.append(number)
            elif page:
                blocks.append(self.slide(page, _texts(outline)))
                self.slide_comments(page, number)
            else:
                self.style = {}
                blocks += (f"<h1>{self.heading(text)}</h1>" if text.kind in {0, 6} else self.body(text)
                           for text in _texts(outline))
                self.warn("Some slides are damaged; at most their outline could be read.")
            progress.report(number, len(self.slides))
        if hidden:
            self.warnings.insert(0, HIDDEN_SLIDES_WARNING.format(", ".join(map(str, hidden))))
        extras = ""
        for title, items, notice in (
            ("Headers and footers", self.edges, "Slide headers, footers and dates are listed at the end."),
            ("Comments", self.comments, "Slide comments are listed at the end."),
        ):
            if items:
                extras += f"<h2>{title}</h2><ul>" + "".join(f"<li>{item}</li>" for item in dict.fromkeys(items)) + "</ul>"
                self.warn(notice)
        return blocks + (["<hr>", extras] if extras else [])


def _graph(data):
    """The title and data sheet of a Microsoft Graph chart; its records follow [MS-OGRAPH]."""
    book, cells, title, text, formats = _Biff(data), {}, "", "", dict(BUILTIN_NUMBER_FORMATS)
    for kind, body in book:
        if kind in {3, 4} and len(body) >= 8:  # a number or a text of the data sheet
            place = struct.unpack_from("<HH", body)
            if kind == 4:
                cells[place] = book.string(body, 7)
            elif len(body) >= 15:
                value, shown = struct.unpack_from("<d", body, 7)[0], formats.get(int.from_bytes(body[5:7], "little"))
                cells[place] = format_number(value, shown)
        elif kind == 0x41E:
            formats[int.from_bytes(body[:2], "little")] = book.string(body, 2)
        elif kind == 0x100D:
            text = book.string(body, 2)
        elif kind == 0x1027 and body[:2] == b"\1\0":  # the text before belongs to the chart's title
            title = " ".join(text.split())
    cells = {place: text.strip() for place, text in cells.items() if text.strip()}
    rows, columns = (sorted(set(places)) for places in (zip(*cells) if cells else ((), ())))
    if not cells or len(rows) * len(columns) > 10_000 + 4 * len(cells):
        return ""
    lines = ("".join(f"<td>{escape(cells.get((row, column), ''), quote=False)}</td>" for column in columns) for row in rows)
    head = next(lines).replace("td>", "th>")
    return ("<h3>Chart" + (": " + escape(title, quote=False) if title else "")
            + f"</h3><table><tr>{head}</tr>" + "".join(f"<tr>{line}</tr>" for line in lines) + "</table>")


class _Biff:
    """The records of a chart's workbook stream."""

    def __init__(self, data):
        self.data, self.wide = data, data[5:6] == b"\6"

    def __iter__(self):
        at = 0
        while at + 4 <= len(self.data):
            kind, size = struct.unpack_from("<HH", self.data, at)
            yield kind, self.data[at + 4:at + 4 + size]
            at += 4 + size

    def string(self, body, at):
        """A text behind its length, and in the newer version a byte that tells whether characters take two bytes."""
        count, at = body[at] if at < len(body) else 0, at + 1
        double = self.wide and body[at:at + 1] == b"\1"
        data = body[at + self.wide:][:count * (1 + double)]
        return _clean(data.decode("utf-16-le" if double else "cp1252", "replace"))


def _attachment(data):
    """(name, content) of a file that was dropped on a slide."""
    name, _, rest = data[6:].partition(b"\0")
    _, _, rest = rest.partition(b"\0")  # its path on the author's computer
    size = int.from_bytes(rest[4:8], "little")  # of a second path
    count = int.from_bytes(rest[8 + size:12 + size], "little")
    return PureWindowsPath(_clean(name.decode("cp1252", "replace"))).name or "file", rest[12 + size:12 + size + count]


class _Record95(_Record):
    """A record of PowerPoint 95, whose head is twice as long."""

    __slots__ = ()

    def __iter__(self):
        position = self.start
        while position + 16 <= self.end:
            kind, _, size, instance = struct.unpack_from("<IIII", self.data, position)
            position += 16
            yield _Record95(self.data, kind, instance, position, min(position + size, self.end))
            position += size


def _deck_95(data):
    """The text of a PowerPoint 95 presentation, slide by slide."""
    document = _Record95(data, end=len(data)).find(3, DOCUMENT)
    slides = [slide for part in document if part.kind == 0x7D0 for slide in part if slide.kind == SLIDE]
    blocks, parts = [], {}
    for number, slide in enumerate(slides, 1):
        token = new_placeholder_block()
        parts[token] = f"<!-- Slide number: {number} -->"
        blocks.append(f"<div>{token}</div>")
        for kind, lines in sorted(_texts_95(slide), key=lambda text: text[0] not in TITLES_95):
            blocks += [f"<h1>{' '.join(lines)}</h1>"] if kind in TITLES_95 else [f"<p>{line}</p>" for line in lines]
        notes = [f"<p>{line}</p>" for kind, lines in _texts_95(slide.find(NOTES)) for line in lines if kind == NOTES_BODY_95]
        blocks += ["<h3>Notes:</h3>", *notes] if notes else []
        progress.report(number, len(slides))
    return blocks, parts


def _texts_95(page):
    """(placeholder type, lines) of each text on a page, from top to bottom."""
    shapes = []

    def collect(record, shape):
        for part in record:
            if part.kind == OBJECT_REF:
                shape = replace(shape, left=part.number(16, "<i") * UNIT, top=part.number(20, "<i") * UNIT)
            elif part.kind == PLACEHOLDER:
                shape = _Shape(placeholder=part.number(0, "<B"))
            elif part.kind == 0x7EE and part.instance == 0x35:
                lines = _clean(part.body().decode("cp1252", "replace")).split("\v")
                shape.text = [escape(line, quote=False) for line in lines if line.strip()]
                shapes.append(shape)
            elif part.kind in GROUPS_95:
                collect(part, shape)

    collect(page, _Shape())
    return [(shape.placeholder, shape.text) for shape in shapes_in_reading_order(shapes) if shape.text]


def _streams(source):
    """{name: content} of the streams a presentation needs, empty where one is missing."""
    names = "PowerPoint Document", "Pictures", "Current User", "Header", "PP40"
    try:
        with open_compound_file(str(source)) as container:
            root = "PP97_DUALSTORAGE/" if container.exists("PP97_DUALSTORAGE") else ""  # beside a copy for PowerPoint 95
            return {name: container.openstream(root + name).read()
                    if container.get_type(root + name) == olefile.STGTY_STREAM else b"" for name in names}
    except Exception as exc:  # olefile has no common error for damaged files
        raise UnsupportedSource(DAMAGED_MESSAGE) from exc


def ppt_to_html(source, folder, options, password=None):
    streams = _streams(source)
    if streams["PP40"]:
        raise UnsupportedSource("This file was saved by PowerPoint 4 or older. "
                                "Open it in a newer PowerPoint, save it as .pptx, and convert again.")
    if streams["Header"]:
        blocks, parts = _deck_95(streams["PowerPoint Document"])
        if not blocks:
            raise UnsupportedSource(DAMAGED_MESSAGE)
        return write_html_page("", blocks, folder), [WARNING_95], parts
    deck = _Deck(streams, folder, options, password)
    blocks = deck.convert()
    return write_html_page("", blocks, folder), deck.warnings, deck.parts
