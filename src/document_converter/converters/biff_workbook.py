"""Read .xls workbooks: a stream of BIFF records, version 2 to 8 (MS-XLS), with OfficeArt drawings (MS-ODRAW)."""
from functools import lru_cache
from hashlib import md5, sha1
import re
from struct import error, iter_unpack, unpack_from
import zlib

from ..core import progress
from ..core.models import UnsupportedSource
from ..core.serialization import without_path
from ..embedded_media.pictures import MAX_UNZIPPED_BYTES, as_png
from .cell_format import number_text
from .excel_formulas import ERRORS, Unreadable, formula_text, plain_name, sheet_prefix
from .legacy_excel import BROKEN, FORMATS, VISIBLE, Book, Sheet, font_parts, rich_text
from .office_package import DAMAGED, LOCKED
from .worksheets import MAX_CHART_COLUMNS, MAX_CHART_ROWS, _area

_BOF = {0x009, 0x209, 0x409, 0x809}
_CODE_PAGES = {367: "ascii", 1200: "utf-16-le", 10000: "mac-roman", 32768: "mac-roman", 32769: "cp1252"}
_BUILTIN_NAMES = ("Consolidate_Area Auto_Open Auto_Close Extract Database Criteria Print_Area Print_Titles Recorder "
                  "Data_Form Auto_Activate Auto_Deactivate Sheet_Title _FilterDatabase").split()
_PASSWORD = "VelvetSweatshop"  # Excel tries it before it asks: files that are only protected against changes use it
_PLAIN_RECORDS = {0x809, 0x2F, 0xE1, 0x194, 0x195, 0x196, 0x138}  # never encrypted
_CHART, _NOTE = 5, 0x19
_CHECKS = dict.fromkeys((11, 12), {1: "\u2611 ", 2: "\u2612 "})  # the state of a check box or an option
_LISTS = 18, 20  # a list box and a drop-down
_AXES = {3: 0, 2: 1, 7: 2}  # category, value, series axis: the order of an .xlsx chart


def rk_number(raw):
    """A number squeezed into 30 bits: a whole number or the top of a double, maybe times 100."""
    if raw & 2:
        value = (raw - (raw >> 31 << 32)) >> 2
    else:
        value = unpack_from("<d", bytes(4) + (raw & 0xFFFFFFFC).to_bytes(4, "little"))[0]
    return value / 100 if raw & 1 else value


def _records(data, position=0):
    """(kind, body, bodies of the CONTINUE records after it, where the next record starts)."""
    size = len(data)
    while position + 4 <= size:
        kind, length = unpack_from("<HH", data, position)
        start, position = position + 4, position + 4 + length
        more = []
        while data[position:position + 2] == b"\x3c\0" and position + 4 <= size:
            end = position + 4 + int.from_bytes(data[position + 2:position + 4], "little")
            more.append(data[position + 4:end])
            position = end
        yield kind, data[start:start + length], more, position


def _rc4(key, count):
    """``count`` bytes of the RC4 stream."""
    state, j, output = list(range(256)), 0, bytearray()
    for i in range(256):
        j = (j + state[i] + key[i % len(key)]) & 255
        state[i], state[j] = state[j], state[i]
    j = 0
    for i in range(1, count + 1):
        i &= 255
        value = state[i]
        j = (j + value) & 255
        state[i] = other = state[j]
        state[j] = value
        output.append(state[(value + other) & 255])
    return output


def _xor(data, key):
    return (int.from_bytes(data, "little") ^ int.from_bytes(key[:len(data)], "little")).to_bytes(len(data), "little")


def _xor_key(password, key):
    """The 16 bytes of the oldest Excel encryption, and the check value stored in the file."""
    check = len(password) ^ 0xCE4B
    for index, char in enumerate(password, 1):
        check ^= (char << index % 15 | char >> 15 - index % 15) & 0x7FFF
    padded = (password + bytes.fromhex("bbffffbaffffb98000be0f00bf0f00"))[:16]
    mixed = [value ^ key[index & 1] for index, value in enumerate(padded)]
    return [(value << 7 | value >> 1) & 255 for value in mixed], check


def _decrypted(data, body, version):
    """The stream as Excel reads it after its own fixed password; LOCKED when the user chose another one."""
    password = _PASSWORD.encode("utf-16-le")
    if version < 8 or body[:2] == b"\0\0":
        key, check = body[:2] if version < 8 else body[2:4], unpack_from("<H", body, 2 if version < 8 else 4)[0]
        table, expected = _xor_key(_PASSWORD.encode(), key)
        if check != expected:
            raise UnsupportedSource(LOCKED)
        turned = [[(value ^ byte) << 3 & 255 | (value ^ byte) >> 5 for value in range(256)] for byte in table]

        def plain(start, clear, content):
            first = start + len(content) + 2 * clear  # the key turns with the end of the whole record
            return bytes(turned[(first + index) & 15][value] for index, value in enumerate(content))
    else:
        if unpack_from("<H", body, 4)[0] == 1:
            secret = md5((md5(password).digest()[:5] + body[6:22]) * 16).digest()[:5]
            verifier, stored = body[22:38], body[38:54]

            def block_key(number):
                return md5(secret + number.to_bytes(4, "little")).digest()
            digest = md5
        else:
            header = unpack_from("<I", body, 10)[0]
            bits = unpack_from("<I", body, 14 + 16)[0] or 40
            position = 14 + header
            secret = sha1(body[position + 4:position + 20] + password).digest()
            verifier, stored = body[position + 20:position + 36], body[position + 40:position + 60]

            def block_key(number):
                key = sha1(secret + number.to_bytes(4, "little")).digest()[:min(bits, 128) // 8]
                return key + bytes(11) if bits == 40 else key
            digest = sha1
        opened = _xor(verifier + stored, _rc4(block_key(0), len(verifier + stored)))
        if not stored or digest(opened[:16]).digest() != opened[16:]:
            raise UnsupportedSource(LOCKED)
        blocks = {}

        def plain(start, clear, content):
            start += clear
            output, end = b"", start + len(content)
            while start < end:
                number, offset = divmod(start, 1024)
                if number not in blocks:
                    blocks.clear()  # records follow each other: only the current block is needed
                    blocks[number] = _rc4(block_key(number), 1024)
                piece = content[:1024 - offset]
                output += _xor(piece, blocks[number][offset:])
                content, start = content[len(piece):], start + len(piece)
            return output

    result, position = bytearray(), 0
    while position + 4 <= len(data):
        kind, length = unpack_from("<HH", data, position)
        content = data[position + 4:position + 4 + length]
        clear = len(content) if kind in _PLAIN_RECORDS else 4 if kind == 0x85 else 0
        # An opened copy must not say that it is encrypted.
        result += (b"\xff\xff" if kind == 0x2F else data[position:position + 2]) + data[position + 2:position + 4]
        result += content[:clear] + plain(position + 4, clear, content[clear:])
        position += 4 + length
    return bytes(result)


class _Pieces:
    """Texts that run over the ends of records; each record starts anew with the width of its characters."""

    def __init__(self, pieces):
        self.pieces, self.number, self.position = pieces, 0, 0

    def take(self, count):
        output = b""
        while True:
            part = self.pieces[self.number][self.position:self.position + count - len(output)]
            self.position += len(part)
            output += part
            if len(output) == count:
                return output
            self._next()

    def _next(self):
        self.number, self.position = self.number + 1, 0

    def chars(self, count, wide):
        output = b""
        while count:
            piece = self.pieces[self.number]
            size = min(count << wide, len(piece) - self.position >> wide << wide)
            part = piece[self.position:self.position + size]
            self.position += size
            output += part if wide else part.decode("latin-1").encode("utf-16-le")
            count -= size >> wide
            if count:
                self._next()
                wide = self.pieces[self.number][0] & 1
                self.position = 1
        return output.decode("utf-16-le", "replace")

    def text(self):
        """A text of the shared table and its formats: count, flags, sizes of its formats and phonetic data, characters."""
        piece, position = self.pieces[self.number], self.position
        if position + 3 > len(piece):
            header = self.take(3)
        else:
            header = piece[position:position + 3]
            self.position += 3
        count, flags = header[0] | header[1] << 8, header[2]
        runs = 4 * int.from_bytes(self.take(2), "little") if flags & 8 else 0
        skip = int.from_bytes(self.take(4), "little") if flags & 4 else 0
        piece, position = self.pieces[self.number], self.position
        end = position + (count << (flags & 1))
        if end <= len(piece):
            value = piece[position:end].decode("utf-16-le" if flags & 1 else "latin-1", "replace")
            self.position = end
        else:
            value = self.chars(count, flags & 1)
        runs = self.take(runs)
        while skip:
            left = len(self.pieces[self.number]) - self.position
            if skip <= left:
                self.position += skip
                break
            skip -= left
            self._next()
        return value, runs


def _shapes(data):
    """Every shape of an OfficeArt drawing as {"anchor", "picture", "alt", "link", "hidden", "end": where its client data ends}."""
    shapes, stack = [], [(0, len(data), None, None)]
    while stack:
        position, end, group, shape = stack.pop()
        while position + 8 <= end:
            flags, kind, length = unpack_from("<HHI", data, position)
            position += 8
            stop = min(position + length, end)
            if kind in (0xF002, 0xF003, 0xF004) or flags & 15 == 15:
                if len(stack) > 60:
                    break
                stack.append((stop, end, group, shape))
                inner = {"anchor": group and group.get("anchor"), "picture": 0, "alt": "", "link": b"", "hidden": False, "end": 0}
                if kind == 0xF003:
                    group, shape = {"anchor": group and group.get("anchor")}, None
                elif kind == 0xF004:
                    shape = inner
                    shapes.append(shape)
                end = stop
                continue
            if shape is not None:
                if kind == 0xF010 and length >= 8:
                    _, column, _, row = unpack_from("<4H", data, position)
                    shape["anchor"] = row, column
                    if group is not None and group["anchor"] is None:
                        group["anchor"] = row, column
                elif kind in (0xF00B, 0xF122):
                    _options(data[position:stop], flags >> 4, shape)
                elif kind == 0xF011:
                    shape["end"] = stop
            position = stop
    return shapes


def _options(data, count, shape):
    position = 6 * min(count, len(data) // 6)
    for index in range(position // 6):
        name, value = unpack_from("<HI", data, 6 * index)
        content = b""
        if name & 0x8000:
            content = data[position:position + value]
            position += len(content)
        name &= 0x3FFF
        if name == 0x104:
            shape["picture"] = value
        elif name == 0x381:
            shape["alt"] = content.decode("utf-16-le", "replace").strip("\0")
        elif name == 0x382:
            shape["link"] = content
        elif name == 0x3BF:
            shape["hidden"] = value & 0x20002 == 0x20002


def _blips(data):
    """The stored pictures of the workbook, in the order shapes count them."""
    pictures, position, end = [], 0, len(data)
    while position + 8 <= end:
        flags, kind, length = unpack_from("<HHI", data, position)
        position += 8
        if kind in (0xF000, 0xF001):
            continue  # step inside
        if kind == 0xF007:
            name = data[position + 33] if position + 33 < end else 0
            pictures.append(data[position + 36 + name:position + length])
        position += length
    return pictures


@lru_cache(maxsize=64)
def _blip(data):
    """A stored picture as PNG or JPEG; None when it cannot be shown."""
    if len(data) < 8:
        return None
    flags, kind = unpack_from("<HH", data)
    start = 8 + (32 if flags >> 4 & 1 else 16)
    if kind in (0xF01A, 0xF01B):
        content = data[start + 34:]
        if data[start + 32:start + 33] == b"\0":
            try:
                content = zlib.decompressobj().decompress(content, MAX_UNZIPPED_BYTES)
            except zlib.error:
                return None
        return as_png(content)
    content = data[start + 1:]
    if kind in (0xF01D, 0xF02A, 0xF01E):
        return content
    return as_png(content) if kind in (0xF01F, 0xF029) else None


class _ChartNames:
    """The texts of a chart in the order an .xlsx chart holds them (title, series, axis titles), and the cells it shows."""

    def __init__(self, book):
        self.book, self.stack, self.last = book, [], 0
        self.title, self.series, self.axes, self.others, self.ranges = [], [], [], [], []
        self.order, self.unseen, self.formats = [], set(), {}  # by series: its name; whether no reader sees its cells; the format of its categories
        self.part, self.stored = 0, {}  # (1 values or 2 categories, series): {point: value}

    def read(self, kind, body, more):
        if kind == 0x1033:
            self.stack.append([self.last, "", 0])
        elif kind == 0x1034 and self.stack:
            block, text, link = self.stack.pop()
            if block == 0x1003:
                self.order.append(text)
            if text and block == 0x1003:
                self.series.append(text)
            elif text and block == 0x1025 and link in _AXES:
                self.axes.append((_AXES[link], text))
            elif text and block == 0x1025:  # the title, or a label that somebody typed
                (self.title if link == 1 else self.others).append(text)
        elif kind == 0x1065:
            self.part = unpack_from("<H", body)[0]
        elif self.part in (1, 2) and kind in (0x203, 0x204):
            point, series = unpack_from("<HH", body)
            if point <= MAX_CHART_ROWS:
                self.stored.setdefault((self.part, series), {})[point] = (
                    unpack_from("<d", body, 6)[0] if kind == 0x203 else self.book.text(body, 6, 2)[0])
        elif kind == 0x1B6 and more and unpack_from("<H", body, 10)[0]:  # a text box on the chart
            self.others.append(self.book.box_text(body, more)[0].strip())
        elif kind == 0x100D and self.stack and not self.stack[-1][1]:
            self.stack[-1][1] = self.book.text(body, 2, 1)[0]
        elif kind == 0x1027 and self.stack:
            self.stack[-1][2] = unpack_from("<H", body)[0]
        elif kind == 0x1051 and len(body) > 7 and body[0] in (1, 2):  # values or categories
            cells = ""
            try:
                if body[1] == 2:
                    cells = "=" + formula_text(body[8:8 + unpack_from("<H", body, 6)[0]], b"", self.book.version, self.book, (0, 0)).lstrip("=")
            except Unreadable:
                pass
            if body[0] == 2:
                self.formats[len(self.order)] = self.book.formats.get(unpack_from("<H", body, 4)[0], "General")
            elif not cells or "#REF!" in cells or any(part.strip("=(").rpartition("!")[0] not in self.book.visible for part in cells.split(",")):
                self.unseen.add(len(self.order))
            if cells and cells not in self.ranges:
                self.ranges.insert(len(self.ranges) - (body[0] == 2 and bool(self.ranges)), cells)  # categories come first in an .xlsx
        self.last = kind

    def rows(self):
        """[(name, categories, values)] of the series whose numbers stand nowhere but in the chart."""
        found = []
        for number in sorted(self.unseen & set(range(len(self.order)))):
            values, categories = (self.stored.get((part, number), {}) for part in (1, 2))
            if any(type(value) is float for value in values.values()):
                count, code = max((*values, *categories)) + 1, self.formats.get(number, "General")
                self.book.count += count  # a few bytes can ask for a thousand rows
                if len(found) > MAX_CHART_COLUMNS or self.book.count > self.book.options.max_sheet_cells:
                    self.book.notes.append("This workbook has more numbers in its charts than the app allows; some are left out.")
                    break
                found.append((self.order[number], [number_text(value, code) if type(value) is float else value for value in map(categories.get, range(count))],
                              [value if type(value) is float else None for value in map(values.get, range(count))]))
        return found

    def names(self):
        return list(dict.fromkeys(self.title + self.series + [text for _, text in sorted(self.axes)]
                                  + [text for text in self.others if re.search(r"\w", text)]))


class BiffBook(Book):
    def __init__(self, source, options):
        super().__init__(options)
        self.data = self._stream(source)
        if len(self.data) < 8 or unpack_from("<H", self.data)[0] not in _BOF:
            raise UnsupportedSource(DAMAGED)
        opcode, _, version, kind = unpack_from("<4H", self.data)
        self.version = {0x009: 2, 0x209: 3, 0x409: 4}.get(opcode) or (8 if version >= 0x600 else 5 if version >= 0x500 else 2)
        self.encoding, self.texts, self.styles, self.formats = "cp1252", [], [], dict(FORMATS) if self.version >= 5 else {}
        self.names, self.books, self.references, self.pictures, self.page_pictures = [], [], [], bytearray(), bytearray()
        self.meanings = {}  # number of a visible name: the tokens of what it stands for
        self.fonts, self.style_fonts = [], []  # the look of each font; the font of each cell style
        self.runs, self.rich = {}, {}  # number of a shared text: where another font begins; its .xlsx form by number and look
        starts = self._globals(source.stem)
        self.formats = {number: self.formats.get(number) or "General" for number in {*self.formats, *self.styles}}
        self.pictures, self.page_pictures = _blips(bytes(self.pictures)), _blips(bytes(self.page_pictures))
        self.visible = {sheet_prefix(sheet.name)[:-1] for sheet in self.sheets if self.wanted(sheet)}
        for number, tokens in self.meanings.items():
            try:
                self.defined.setdefault(self.names[number], formula_text(tokens, b"", self.version, self, (0, 0)))
            except Unreadable:
                pass  # the formula that uses it still names it
        for number, (sheet, start) in enumerate(zip(self.sheets, starts)):
            if self.wanted(sheet):
                if start + 4 > len(self.data) or unpack_from("<H", self.data, start)[0] not in _BOF:
                    sheet.damaged = True
                else:
                    self._sheet(sheet, start)
            progress.report(number + 1, len(self.sheets) + 1)

    def _stream(self, source):
        import olefile
        with source.open("rb") as stream:
            if stream.read(1) == b"\x09":
                stream.seek(0)
                return stream.read()
        try:
            with olefile.OleFileIO(str(source)) as container:
                names = {"/".join(entry).lower(): entry for entry in container.listdir()}
                embedded = {entry[0] for entry in container.listdir() if entry[0].upper().startswith("MBD")}
                if embedded:
                    self.notes.append(f"{len(embedded)} file(s) embedded in this workbook are shown only as their picture; "
                                      "open them in Excel to read them.")
                return container.openstream(names.get("workbook") or names["book"]).read()
        except (OSError, LookupError, *BROKEN) as exc:
            raise UnsupportedSource(DAMAGED) from exc

    def text(self, data, position, width):
        """A text with its length in front, and where it ends."""
        count = int.from_bytes(data[position:position + width], "little")
        position += width
        if self.version < 8:
            end = position + count
            if end > len(data):
                raise ValueError
            return data[position:end].decode(self.encoding, "replace"), end
        flags = data[position]
        position += 1 + (2 if flags & 8 else 0) + (4 if flags & 4 else 0)
        end = position + (count << (flags & 1))
        if end > len(data):
            raise ValueError
        return data[position:end].decode("utf-16-le" if flags & 1 else "latin-1", "replace"), end

    def _long_text(self, body, more):
        """A text of its own record that may go on in CONTINUE records."""
        if self.version < 8 or not more:
            return self.text(body + b"".join(more), 0, 1 if self.version == 2 else 2)[0]
        pieces = _Pieces([body, *more])
        pieces.position = 3
        return pieces.chars(unpack_from("<H", body)[0], body[2] & 1)

    def _globals(self, name):
        """Everything that belongs to the workbook; returns where each sheet starts."""
        starts, depth = [], 0
        if self.version < 5 and unpack_from("<H", self.data, 6)[0] != 0x100:  # one sheet, no workbook around it
            self.sheets.append(Sheet(name))
            starts.append(0)
        for kind, body, more, after in _records(self.data):
            try:
                if kind == 0x2F:
                    self.data = _decrypted(self.data, body, self.version)
                    self.sheets.clear()
                    return self._globals(name)
                if kind in _BOF:
                    depth += 1
                elif kind == 0x0A:
                    depth -= 1
                    if depth <= 0:
                        break
                elif kind == 0x42:
                    page = unpack_from("<H", body)[0]
                    encoding = _CODE_PAGES.get(page, f"cp{page}")
                    try:
                        "".encode(encoding)
                        self.encoding = encoding
                    except LookupError:
                        pass
                elif kind == 0x22:
                    self.date1904 = body[0] == 1
                elif kind == 0x85:
                    start, state, form = unpack_from("<IBB", body)
                    if form != 6:  # not a sheet but a page of old macro code
                        title = self.text(body, 6, 1)[0]
                        self.sheets.append(Sheet(title, state & 3 if state & 3 < 3 else VISIBLE, form == 2))
                        starts.append(start)
                elif kind == 0x8F:  # Excel 4 kept its sheets one after the other in the workbook
                    self.sheets.append(Sheet(body[5:5 + body[4]].decode(self.encoding, "replace")))
                    starts.append(after)
                elif kind in (0x31, 0x231):
                    self.fonts.append(body[2] & 8 | (body[8] & 3 if self.version >= 5 else 0))
                    if len(self.fonts) == 4:
                        self.fonts.append(0)  # there is no font 4
                elif kind == 0xFC:
                    self._shared_texts(body, more)
                elif kind in (0x41E, 0x1E):
                    if self.version >= 5:
                        self.formats[unpack_from("<H", body)[0]] = self.text(body, 2, 2 if self.version == 8 else 1)[0]
                    else:
                        self.formats[len(self.formats)] = self.text(body, 2 if kind == 0x41E else 0, 1)[0]
                elif kind in (0xE0, 0x43, 0x243, 0x443):
                    self.style_fonts.append(unpack_from("<H", body)[0] if kind == 0xE0 else body[0])
                    self.styles.append(unpack_from("<H", body, 2)[0] if kind == 0xE0 else body[2] & 0x3F if kind == 0x43 else body[1])
                elif kind in (0x18, 0x218):
                    self.names.append(self._name(body))
                    if self.version >= 5 and not body[0] & 0x2F:  # neither hidden, nor a macro, nor a name of Excel itself
                        start = 15 + (body[3] << (body[14] & 1)) if self.version == 8 else 14 + body[3]
                        self.meanings[len(self.names) - 1] = body[start:start + unpack_from("<H", body, 4)[0]]
                elif kind == 0x1AE:
                    self.books.append(self._outside(body, more))
                elif kind == 0x17:
                    body += b"".join(more)
                    if self.version == 8:
                        count = min(unpack_from("<H", body)[0], len(body) // 6)
                        self.references = [unpack_from("<Hhh", body, 2 + 6 * index) for index in range(count)]
                    else:
                        self.references.append(body[1:1 + body[0] + 1].decode(self.encoding, "replace"))
                elif kind == 0x23:
                    self._outside_names().append(self._outside_name(body))
                elif kind == 0xEB:
                    self.pictures += body + b"".join(more)
                elif kind == 0x866:  # pictures of headers and footers
                    self.page_pictures += body[14:] + b"".join(more)
            except (error, *BROKEN) as exc:
                if isinstance(exc, UnsupportedSource):
                    raise
                self.notes.append("A part of this workbook is damaged and was left out.")
        return starts

    def _shared_texts(self, body, more):
        pieces, count = _Pieces([body, *more]), unpack_from("<I", body, 4)[0]
        pieces.position = 8
        try:
            for _ in range(count):
                value, runs = pieces.text()
                self.texts.append(value)
                if runs:
                    self.runs[len(self.texts) - 1] = runs
        except IndexError:
            pass  # some writers count more texts than they store; a cell without its text shows the damage

    def _name(self, body):
        if self.version == 2:
            return body[5:5 + body[3]].decode(self.encoding, "replace")
        flags, count = unpack_from("<H", body)[0], body[3]
        start = {8: 15, 5: 14}.get(self.version, 6)
        wide = self.version == 8 and body[14] & 1
        name = body[start:start + (count << wide)].decode("utf-16-le" if wide else "latin-1" if self.version == 8 else self.encoding, "replace")
        if flags & 0x20 and name and ord(name[0]) < len(_BUILTIN_NAMES):
            return _BUILTIN_NAMES[ord(name[0])]
        return plain_name(name)

    def _outside(self, body, more):
        """"" for this workbook, None for add-ins, else [file name, sheet names, defined names]."""
        count = unpack_from("<H", body)[0]
        if body[2:4] == b"\x01\x04":
            return ["", [], []]
        if body[2:4] == b"\x01\x3a":
            return [None, [], []]
        pieces = _Pieces([body, *more])
        pieces.position = 2
        path, sheets = pieces.text()[0], []
        for _ in range(count):
            try:
                sheets.append(pieces.text()[0])
            except IndexError:
                break
        return [re.split(r"[\0-\x1f/\\]", path)[-1], sheets, []]

    def _outside_names(self):
        if self.version < 8:
            self.books = self.books or [[None, [], []]]
        return self.books[-1][2]

    def _outside_name(self, body):
        return plain_name(self.text(body, 6, 1)[0]) if self.version >= 5 else ""

    def sheet_text(self, tokens, position):
        if self.version < 8:
            number, first, last = unpack_from("<h8xhh", tokens, position)
            if number > 0:
                match = re.fullmatch(r"\x01.*?\[([^\[\]]+)\]([^\[\]]+)", self.references[number - 1], re.S)
                if not match:
                    raise Unreadable
                return sheet_prefix(match[2], book=match[1])
            file, sheets = "", None
        else:
            owner, first, last = self.references[unpack_from("<H", tokens, position)[0]]
            file, sheets, _ = self.books[owner]
        if first == last == -1 and file is not None:
            return "#REF!"  # the sheet was deleted; Excel shows the formula like this
        if file is None or first < 0 or last < 0:
            raise Unreadable
        if file == "":
            return sheet_prefix(self.sheets[first].name, self.sheets[last].name)
        return sheet_prefix(sheets[first], sheets[last], file)

    def defined_name(self, number):
        if not number:
            raise Unreadable
        return self.names[number - 1]

    def outside_name(self, sheet, number):
        if not number:
            raise Unreadable
        if self.version < 8:
            if sheet < 0:
                return self.names[number - 1]
            raise Unreadable
        owner, first, _ = self.references[sheet]
        file, _, names = self.books[owner]
        if file == "":  # a name may belong to one sheet
            return (sheet_prefix(self.sheets[first].name) if first >= 0 else "") + self.names[number - 1]
        return names[number - 1] if file is None else sheet_prefix(file) + names[number - 1]

    def _style(self, style):
        """(number format, look) of a cell style."""
        font = self.style_fonts[style] if style < len(self.style_fonts) else 0
        return (self.formats.get(self.styles[style], "General") if style < len(self.styles) else "General",
                self.fonts[font] if font < len(self.fonts) else 0)

    def _sheet(self, sheet, start):
        depth, chart, version = 0, None, self.version
        found, shared, arrays, cell, waiting = {}, {}, {}, None, None
        drawing, printed, objects, by_end, notes = bytearray(), bytearray(), [], {}, []
        for kind, body, more, _ in _records(self.data, start):
            try:
                if kind in _BOF:
                    depth += 1
                    if unpack_from("<H", body, 2)[0] == 0x20:
                        chart = depth, _ChartNames(self)
                        if depth > 1 and objects:
                            objects[-1]["chart"] = chart[1]
                        elif depth == 1:
                            sheet.is_chart = True
                            objects.append({"kind": _CHART, "chart": chart[1], "text": "", "place": (0, 0)})
                    continue
                if kind == 0x0A:
                    if chart and chart[0] == depth:
                        chart = None
                    depth -= 1
                    if depth <= 0:
                        break
                    continue
                if chart is not None and (depth > 1 or kind not in {0x14, 0x15, 0x866}):  # a chart sheet has a header too
                    chart[1].read(kind, body, more)
                    continue
                if kind == 0xFD:
                    row, column, style, number = unpack_from("<HHHI", body)
                    if number >= len(self.texts):
                        self.add(sheet, row, column, "[damaged text]")
                        sheet.damaged = True
                    elif self.texts[number]:
                        number_format, look = self._style(style)
                        self.add(sheet, row, column, self.texts[number], number_format, look)
                        if number in self.runs:
                            if (number, look) not in self.rich:  # one long text may stand in thousands of cells
                                self.rich[number, look] = rich_text(font_parts(self.texts[number], iter_unpack("<HH", self.runs[number]), look, self.fonts))
                            if self.rich[number, look]:
                                sheet.rich[row, column] = self.rich[number, look]
                elif kind == 0x27E:
                    row, column, style, raw = unpack_from("<HHHI", body)
                    self.add(sheet, row, column, rk_number(raw), *self._style(style))
                elif kind == 0xBD:
                    row, column = unpack_from("<HH", body)
                    for index in range((len(body) - 6) // 6):
                        style, raw = unpack_from("<HI", body, 4 + 6 * index)
                        self.add(sheet, row, column + index, rk_number(raw), *self._style(style))
                elif kind in (0x06, 0x206, 0x406, 0x203, 0x03, 0x02, 0x204, 0x04, 0xD6, 0x205, 0x05):
                    row, column, style = unpack_from("<HHH", body)
                    look, start = self._style(style), 6
                    if version == 2:
                        font = body[5] >> 6
                        look, start = (self.formats.get(body[5] & 0x3F, "General"), self.fonts[font] if font < len(self.fonts) else 0), 7
                    cell = row, column
                    if kind in (0x06, 0x206, 0x406):
                        value, tokens = self._formula(body + b"".join(more))
                        waiting = look if value is None else None
                        self.add(sheet, row, column, value, *look)
                        found[cell] = tokens
                    elif kind in (0x203, 0x03):
                        self.add(sheet, row, column, unpack_from("<d", body, start)[0], *look)
                    elif kind == 0x02:
                        self.add(sheet, row, column, unpack_from("<H", body, start)[0], *look)
                    elif kind in (0x205, 0x05):
                        value, is_error = body[start], body[start + 1]
                        self.add(sheet, row, column, ERRORS.get(value, "#N/A") if is_error else value != 0, *look)
                    else:
                        value = self._long_text(body[start:], more)
                        if value:
                            self.add(sheet, row, column, value, *look)
                elif kind in (0x207, 0x07):
                    if waiting is not None:
                        look, waiting = waiting, None
                        self.count -= 1
                        self.add(sheet, *cell, self._long_text(body, more), *look)
                elif kind in (0x4BC, 0xBC):
                    top, _, left = unpack_from("<HHB", body)
                    size = unpack_from("<H", body, 8)[0]
                    shared[cell] = shared[top, left] = body[10:10 + size], body[10 + size:]
                elif kind in (0x221, 0x21):
                    top, _, left = unpack_from("<HHB", body)
                    start = 14 if version >= 5 else 10 if version > 2 else 8
                    size = unpack_from("<H", body, start - 2)[0] if version > 2 else body[7]
                    content = body + b"".join(more)
                    arrays[top, left] = content[start:start + size], content[start + size:]
                elif kind == 0x208:
                    if unpack_from("<H", body, 12)[0] & 0x20:
                        sheet.hidden_rows.add(unpack_from("<H", body)[0])
                elif kind == 0x7D:
                    first, last, _, _, flags = unpack_from("<5H", body)
                    if flags & 1:
                        sheet.hidden_columns.append((first, last))
                elif kind == 0xE5:
                    areas = unpack_from(f"<{unpack_from('<H', body)[0] * 4}H", body, 2)
                    sheet.merged += zip(areas[::4], areas[2::4], areas[1::4], areas[3::4])
                elif kind == 0x1B8:
                    body += b"".join(more)
                    sheet.links.append((*unpack_from("<4H", body), *self._target(body[8:])))
                elif kind == 0x800:
                    sheet.tips[unpack_from("<4H", body, 2)] = body[10:].decode("utf-16-le", "replace").split("\0")[0]
                elif kind == 0xEC:
                    drawing += body + b"".join(more)
                elif kind == 0x5D:
                    objects.append(self._object(body))
                    by_end[len(drawing)] = objects[-1]
                    if version == 8:
                        drawing += b"".join(more)  # Excel puts the rest of a long drawing behind the object
                elif kind in {0x14, 0x15} and any(body[:2]):  # some programs write an empty one without its flags
                    setattr(sheet, "header" if kind == 0x14 else "footer", self.text(body, 0, 2 if self.version >= 8 else 1)[0])
                elif kind == 0x866:
                    printed += body[14:] + b"".join(more)
                elif kind == 0xE9:
                    sheet.pictures.append(as_png((body + b"".join(more))[8:]))
                elif kind == 0x1B6:
                    count, rest = unpack_from("<H", body, 10)[0], more
                    if count:
                        text, last = self.box_text(body, more)
                        if objects:
                            objects[-1]["text"] = text
                        rest = more[last + 2:]
                    drawing += b"".join(rest)
                elif kind == 0x1C:
                    notes.append(body)
                elif kind == 0x1BE and version == 8:
                    self._validation(sheet, body + b"".join(more))
                elif kind == 0x7F and objects:
                    objects[-1]["data"] = as_png((body + b"".join(more))[8:])
            except (error, *BROKEN) as exc:
                if isinstance(exc, UnsupportedSource):
                    raise
                sheet.damaged = True
        else:
            sheet.damaged = True  # the stream ends before the sheet does
        self.add_formulas(sheet, found, shared, arrays)
        self._notes(sheet, notes, objects)
        self._place(sheet, bytes(drawing), objects, by_end)
        sheet.pictures += [_blip(self.page_pictures[shape["picture"] - 1]) for shape in _shapes(bytes(printed))
                           if 0 < shape["picture"] <= len(self.page_pictures)]

    def _formula(self, body):
        """The last result (None: a text follows) and the tokens of a FORMULA record."""
        start = 7 if self.version == 2 else 6
        raw = body[start:start + 8]
        if raw[6:8] == b"\xff\xff" and raw[0] < 4:
            value = {0: None, 1: raw[2] != 0, 2: ERRORS.get(raw[2], "#N/A"), 3: ""}[raw[0]]
        else:
            value = unpack_from("<d", raw)[0]
        position = {2: 16, 3: 16, 4: 16}.get(self.version, 20)
        size = body[position] if self.version == 2 else unpack_from("<H", body, position)[0]
        position += 1 if self.version == 2 else 2
        return value, (body[position:position + size], body[position + size:])

    @staticmethod
    def box_text(body, more):
        """The text of a box, and the number of the last record that holds a part of it."""
        pieces = _Pieces(more)
        pieces.position = 1
        return pieces.chars(unpack_from("<H", body, 10)[0], more[0][0] & 1), pieces.number

    def _validation(self, sheet, body):
        """The choices and messages of cells that allow only certain values."""
        flags, position, texts = unpack_from("<I", body)[0], 4, []
        for _ in range(4):
            value, position = self.text(body, position, 2)
            texts.append(value.strip("\0"))
        size = unpack_from("<H", body, position)[0]
        tokens, position = body[position + 4:position + 4 + size], position + 4 + size
        position += 4 + unpack_from("<H", body, position)[0]
        areas = unpack_from(f"<{unpack_from('<H', body, position)[0] * 4}H", body, position + 2)
        areas = list(zip(areas[::4], areas[2::4], areas[1::4], areas[3::4]))
        source = ""
        if flags & 15 == 3 and areas:
            try:
                source = formula_text(tokens, b"", self.version, self, areas[0][:2], shared=True).replace("\0", ",")
            except Unreadable:
                self.unread = True
        title, wrong_title, text, wrong = texts
        sheet.validate(areas, source, (title, text) if flags & 0x40000 else (), (wrong_title, wrong) if flags & 0x80000 else ())

    def _object(self, body):
        if self.version < 8:
            kind, _, _, column, _, row = unpack_from("<6H", body, 4)
            text = ""
            if self.version == 5 and kind in (6, 7) and len(body) > 50:  # box, button: the text stands before its formats
                count, _, formats = unpack_from("<3H", body, 44)
                end = len(body) - formats - (count & 1)  # texts are filled up to an even length
                text = body[max(end - count, 50):max(end, 50)].decode(self.encoding, "replace")
            return {"kind": kind, "text": text, "place": (row, column)}
        kind, number = unpack_from("<HH", body, 4)
        item, position = {"kind": kind, "id": number, "text": ""}, 22
        while (kind in _CHECKS or kind in _LISTS) and position + 6 <= len(body):
            part, size = unpack_from("<HH", body, position)
            if part == 0x13:
                size = unpack_from("<H", body, position + 4)[0]
                _, chosen, look = unpack_from("<3H", body.ljust(position + size + 12, b"\xff"), position + 6 + size)
                if size > 6 and look >> 8 == 0:  # the arrows of filters, pivot tables and validated cells are drop-downs too
                    item["list"] = body[position + 12:position + 12 + unpack_from("<H", body, position + 6)[0]], chosen
                break
            if part == 0x12 and kind in _CHECKS:
                item["state"] = _CHECKS[kind].get(unpack_from("<H", body, position + 4)[0], "\u2610 ")
            position += 4 + size
        return item

    def _offered(self, sheet, tokens, chosen):
        """What a list on the sheet offers, and what is chosen."""
        try:
            source = formula_text(tokens, b"", self.version, self, (0, 0))
        except Unreadable:
            self.unread = True
            return ""
        area = _area(source)
        value, code = sheet.cells.get((area[0] + chosen - 2, area[1] - 1), ("", "")) if area and 0 < chosen <= area[2] - area[0] + 1 else ("", "")
        shown = number_text(value, code) if type(value) in (int, float) else str(value or f"number {chosen}")
        return f"Choices: {source}" + (f" (chosen: {shown})" if chosen else "")

    def _notes(self, sheet, notes, objects):
        texts, cell, left = {item.get("id"): item["text"] for item in objects if item["kind"] == _NOTE}, None, 0
        for body in notes:
            try:
                row, column, size = unpack_from("<HHH", body)
                if self.version == 8:
                    text = texts.get(unpack_from("<H", body, 6)[0], "")
                    author = self.text(body, 8, 2)[0] if len(body) > 10 else ""
                    sheet.comments[row, column] = author, text
                    continue
                text = body[6:].decode(self.encoding, "replace")
                if row == 0xFFFF and cell:  # the rest of a long note
                    sheet.comments[cell] = "", sheet.comments[cell][1] + text[:size]
                else:
                    cell = row, column
                    sheet.comments[cell] = "", text[:size]
            except (error, *BROKEN):
                sheet.damaged = True

    def _place(self, sheet, drawing, objects, by_end):
        """Pictures, charts and texts at the cell their shape starts in."""
        hidden = False
        for shape in _shapes(drawing):
            item = by_end.get(shape["end"], {"kind": 0, "text": ""})
            item["placed"] = True
            place = shape["anchor"] or (0, 0)
            if item["kind"] == _NOTE:
                continue
            if shape["hidden"] and not self.options.include_hidden:
                hidden = hidden or bool(item["text"].strip() or shape["picture"])
                continue
            if "chart" in item:
                sheet.objects.append((*place, "chart", item["chart"].names(), item["chart"].ranges, item["chart"].rows()))
            elif shape["picture"]:
                number = shape["picture"] - 1
                data = _blip(self.pictures[number]) if number < len(self.pictures) else None
                sheet.objects.append((*place, "picture", data, shape["alt"]))
            text = (self._offered(sheet, *item["list"]) if "list" in item else item.get("state", "")) + item["text"].strip()
            if not text and not shape["picture"] and "chart" not in item and shape["alt"].strip():
                text = f"Shape: {without_path(shape['alt'].strip())}"
            if text:
                sheet.objects.append((*place, "text", text))
            if shape["link"]:
                try:
                    sheet.objects.append((*place, "link", *self._target(shape["link"])))
                except (error, *BROKEN):
                    sheet.damaged = True
        for item in objects:
            if "placed" in item or item["kind"] == _NOTE:
                continue
            place = item.get("place", (0, 0))
            if "chart" in item:
                sheet.objects.append((*place, "chart", item["chart"].names(), item["chart"].ranges, item["chart"].rows()))
            elif "data" in item:
                sheet.objects.append((*place, "picture", item["data"], ""))
            elif item["text"].strip():
                sheet.objects.append((*place, "text", item["text"].strip()))
        if hidden:
            self.notes.append(f"Hidden pictures or shapes skipped in worksheet: {sheet.name}")

    def _target(self, body):
        """The address that a link opens, and the place there."""
        flags, position = unpack_from("<I", body, 20)[0], 24

        def text():
            nonlocal position
            size = unpack_from("<I", body, position)[0] * 2
            value = body[position + 4:position + 4 + size].decode("utf-16-le", "replace")
            position += 4 + size
            return value.split("\0")[0]

        if flags & 0x10:
            text()
        if flags & 0x80:
            text()
        target = ""
        if flags & 0x101 == 0x101:
            target = text()
        elif flags & 1:
            kind, position = body[position:position + 16], position + 16
            if kind[:4] == b"\xe0\xc9\xea\x79":
                size = unpack_from("<I", body, position)[0]
                target = body[position + 4:position + 4 + size].decode("utf-16-le", "replace").split("\0")[0]
                position += 4 + size
            elif kind[:4] == b"\x03\x03\0\0":
                up, size = unpack_from("<HI", body, position)
                target = body[position + 6:position + 6 + size].decode(self.encoding, "replace").split("\0")[0]
                position += 6 + size + 24
                size = unpack_from("<I", body, position)[0]
                if size:
                    length = unpack_from("<I", body, position + 4)[0]
                    target = body[position + 10:position + 10 + length].decode("utf-16-le", "replace")
                position += 4 + size
                target = "../" * min(up, 20) + target
            else:
                position = len(body)
        return target, text() if flags & 8 and position < len(body) else ""
