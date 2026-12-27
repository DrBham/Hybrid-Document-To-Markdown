"""Read .xlsb: an .xlsx package whose workbook, sheets, styles and texts are binary records (MS-XLSB)."""
import posixpath
from struct import error, iter_unpack, unpack_from
from zipfile import ZipFile

from openpyxl.utils.cell import coordinate_from_string, column_index_from_string

from ..core import progress
from ..core.models import UnsupportedSource
from .excel_formulas import ERRORS, Unreadable, plain_name, sheet_prefix
from .legacy_excel import BROKEN, FORMATS, Book, Sheet, font_parts, rich_text
from .office_package import DAMAGED
from .office_structure import drawing_objects, parse_xml, part_targets

_CELLS = range(1, 12)
_SHORT = range(12, 19)  # the same cells without a column: they follow the cell before them


def rk_number(raw):
    """A number squeezed into 30 bits: a whole number or the top of a double, maybe times 100."""
    if raw & 2:
        value = (raw - (raw >> 31 << 32)) >> 2
    else:
        value = unpack_from("<d", bytes(4) + (raw & 0xFFFFFFFC).to_bytes(4, "little"))[0]
    return value / 100 if raw & 1 else value


def _records(data):
    position, size = 0, len(data)
    while position < size:
        kind = data[position]
        position += 1
        if kind & 0x80 and position < size:
            kind = kind & 0x7F | (data[position] & 0x7F) << 7
            position += 1
        length = shift = 0
        while position < size and shift < 28:
            byte = data[position]
            position += 1
            length |= (byte & 0x7F) << shift
            shift += 7
            if not byte & 0x80:
                break
        yield kind, data[position:position + length]
        position += length


class XlsbBook(Book):
    version = 12

    def __init__(self, source, options):
        super().__init__(options)
        self.names, self.books, self.references, self.fonts = [], [], [], []
        with ZipFile(source) as self.archive:
            main = next((name for name in self.archive.namelist() if name.lower() == "xl/workbook.bin"), None)
            if main is None:
                raise UnsupportedSource(DAMAGED)
            self.targets = self._targets(main)
            kinds = {posixpath.basename(part).lower(): part for part in self.targets.values()}
            self.texts = self._texts(kinds.get("sharedstrings.bin"))
            self.styles = self._styles(kinds.get("styles.bin"))
            parts = self._workbook(main)
            for number, (sheet, part) in enumerate(zip(self.sheets, parts)):
                if self.wanted(sheet) and not sheet.is_chart:
                    self._sheet(sheet, part)
                elif self.wanted(sheet):
                    self._chart_sheet(sheet, part)
                progress.report(number + 1, len(self.sheets) + 1)

    def _part(self, name):
        return self._read(self.archive.read, name) or b""

    def _targets(self, part, **which):
        return self._read(lambda name: part_targets(self.archive, name, **which), part) or {}

    def _read(self, read, name):
        try:
            return read(name) if name else None
        except Exception:  # missing or damaged: the rest of the package is still worth reading
            self.notes.append("A part of this workbook is damaged and was left out.")

    def text(self, data, position, width=4):
        """A text with its length in front, and where it ends."""
        count = int.from_bytes(data[position:position + width], "little")
        if width == 4 and count == 0xFFFFFFFF:
            return "", position + 4
        end = position + width + 2 * count
        if end > len(data):
            raise ValueError
        return data[position + width:end].decode("utf-16-le", "replace"), end

    def _texts(self, part):
        return [self._runs(body, 0) for kind, body in _records(self._part(part)) if kind == 19]

    def _runs(self, body, position):
        """A text with its flags in front, and the (position, font) pairs behind it."""
        try:
            text, end = self.text(body, position + 1)
        except BROKEN:
            return "[damaged text]", ()
        size = 4 * int.from_bytes(body[end:end + 4], "little") if body[position] & 1 else 0
        runs = body[end + 4:end + 4 + size]
        return text, tuple(iter_unpack("<HH", runs)) if len(runs) == size else ()

    @staticmethod
    def _try(read, body, position):
        try:
            return read(body, position)[0]
        except BROKEN:
            return "[damaged text]"

    def _styles(self, part):
        formats, styles, inside = dict(FORMATS), [], False
        for kind, body in _records(self._part(part)):
            if kind == 44 and len(body) >= 6:
                formats[unpack_from("<H", body)[0]] = self._try(self.text, body, 2)
            elif kind in (617, 618):
                inside = kind == 617
            elif kind == 43:
                self.fonts.append(body[2] & 8 | body[6] & 3 if len(body) >= 8 else 0)
            elif kind == 47 and inside and len(body) >= 4:
                font = int.from_bytes(body[4:6], "little")
                styles.append((formats.get(unpack_from("<H", body, 2)[0], "General"), self.fonts[font] if font < len(self.fonts) else 0))
        return styles

    def _workbook(self, main):
        parts = []
        for kind, body in _records(self._part(main)):
            try:
                if kind == 153:
                    self.date1904 = bool(body[0] & 1)
                elif kind == 156:
                    state = unpack_from("<I", body)[0]
                    # A field more stands in front in files of the Excel 2007 test versions.
                    start = next((at for at in (8, 12) if self._try(self.text, body, at) in self.targets), 8)
                    relation, end = self.text(body, start)
                    part = self.targets.get(relation, "")
                    self.sheets.append(Sheet(self.text(body, end)[0], state if state < 3 else 0, "chartsheets/" in part))
                    parts.append(part)
                elif kind == 39:
                    self.names.append(plain_name(self.text(body, 9)[0]))
                elif kind in (357, 358):
                    self.books.append("")
                elif kind == 355:
                    self.books.append(self._outside(self.text(body, 0)[0]))
                elif kind == 667:
                    self.books.append(None)
                elif kind == 362:
                    count = min(unpack_from("<I", body)[0], len(body) // 12)
                    self.references = [unpack_from("<Iii", body, 4 + 12 * index) for index in range(count)]
            except (error, *BROKEN):
                self.notes.append("A part of this workbook is damaged and was left out.")
        return parts

    def _outside(self, relation):
        """(file name, sheet names, defined names) of another workbook that formulas use."""
        part, sheets, names = self.targets.get(relation, ""), [], []
        for kind, body in _records(self._part(part)):
            if kind == 359:
                position = 4
                for _ in range(min(unpack_from("<I", body)[0], len(body) // 4)):
                    name, position = self.text(body, position)
                    sheets.append(name)
            elif kind == 577:
                names.append(self.text(body, 0)[0])
        links = self._targets(part, external=True).values()
        return posixpath.basename(next(iter(links), "").replace("\\", "/")), sheets, names

    def _reference(self, number):
        owner, first, last = self.references[number]
        return self.books[owner], first, last

    def sheet_text(self, tokens, position):
        book, first, last = self._reference(unpack_from("<H", tokens, position)[0])
        if first == last == -1 and book is not None:
            return "#REF!"  # the sheet was deleted; Excel shows the formula like this
        if book is None or min(first, last) < 0:
            raise Unreadable
        if book == "":
            return sheet_prefix(self.sheets[first].name, self.sheets[last].name)
        if not book[0]:
            raise Unreadable
        return sheet_prefix(book[1][first], book[1][last], book[0])

    def defined_name(self, number):
        if not number:
            raise Unreadable
        return self.names[number - 1]

    def outside_name(self, sheet, number):
        book, first, _ = self._reference(sheet)
        if book == "":  # a name may belong to one sheet
            return (sheet_prefix(self.sheets[first].name) if first >= 0 else "") + self.defined_name(number)
        if not book or not book[0] or not number:
            raise Unreadable
        return sheet_prefix(book[0]) + book[2][number - 1]

    def _chart_sheet(self, sheet, part):
        targets = self._targets(part)
        for kind, body in _records(self._part(part)):
            if kind == 550:
                self._drawing(sheet, targets.get(self._try(self.text, body, 0)))

    def _drawing(self, sheet, part):
        try:
            for source, location, text, data in drawing_objects(self.archive, part) if part else ():
                letters, row = coordinate_from_string(location) if location[-1].isdigit() else ("A", 1)
                cell = row - 1, column_index_from_string(letters) - 1
                if source is None:
                    sheet.objects.append((*cell, "text", text))
                elif data is None:
                    cells = [reference.text or "" for data in parse_xml(self.archive.read(source)).iter() for reference in data.iterfind("*/{*}f")
                             if data.tag.rpartition("}")[2] in {"cat", "val", "xVal", "yVal", "bubbleSize"}]
                    sheet.objects.append((*cell, "chart", [text] if text else [], ["=" + area for area in dict.fromkeys(cells) if area]))
                else:
                    sheet.objects.append((*cell, "picture", data, text))
        except Exception:  # a broken drawing costs only itself
            sheet.damaged = True

    def _sheet(self, sheet, part):
        targets = {**self._targets(part), **self._targets(part, external=True)}
        row, column, cell = 0, -1, None
        found, shared, arrays = {}, {}, {}
        data = self._part(part)
        sheet.damaged = not data
        for kind, body in _records(data):
            try:
                if kind in _CELLS or kind in _SHORT:
                    if kind in _SHORT:
                        column, style, start, kind = column + 1, unpack_from("<I", body)[0] & 0xFFFFFF, 4, kind - 11
                    else:
                        column, style = unpack_from("<II", body)
                        style, start = style & 0xFFFFFF, 8
                    if kind == 1:
                        continue
                    if kind == 2:
                        value, end = rk_number(unpack_from("<I", body, start)[0]), start + 4
                    elif kind in (3, 11):
                        value, end = ERRORS.get(body[start], "#N/A"), start + 1
                    elif kind in (4, 10):
                        value, end = body[start] != 0, start + 1
                    elif kind in (5, 9):
                        value, end = unpack_from("<d", body, start)[0], start + 8
                    elif kind in (6, 8):
                        value, end = self.text(body, start)
                    else:
                        (value, runs), end = self.texts[unpack_from("<I", body, start)[0]], start + 4
                    cell = row, column
                    if value != "" or kind >= 8:
                        self._add(sheet, row, column, value, style, runs if kind == 7 else ())
                    if kind >= 8 and cell in sheet.cells:
                        found[cell] = self._formula(body, end + 2)
                elif kind == 0:
                    row, column = unpack_from("<I", body)[0], -1
                    if body[11] & 0x10:
                        sheet.hidden_rows.add(min(row, 1048575))
                elif kind == 62:
                    column, style = unpack_from("<II", body)
                    value, runs = self._runs(body, 8)
                    self._add(sheet, row, column, value, style & 0xFFFFFF, runs)
                elif kind == 176:
                    top, bottom, left, right = unpack_from("<4I", body)
                    sheet.merged.append((top, left, bottom, right))
                elif kind == 427:
                    first = unpack_from("<4I", body)
                    shared[cell] = shared[first[0], first[2]] = self._formula(body, 16)
                elif kind == 426:
                    first = unpack_from("<4I", body)
                    arrays[first[0], first[2]] = self._formula(body, 17)
                elif kind == 60:
                    first, last = unpack_from("<II", body)
                    if body[16] & 1 and first < 16384:
                        sheet.hidden_columns.append((first, last))
                elif kind == 494:
                    area = unpack_from("<4I", body)
                    relation, end = self.text(body, 16)
                    target = targets.get(relation, "") if relation else ""
                    sheet.links.append((*area, target, self.text(body, end)[0]))
                elif kind == 479:
                    texts, position = [], 2
                    for _ in range(6):  # header and footer of all pages, of the even ones, and of the first one
                        text, position = self.text(body, position)
                        texts.append(text)
                    chosen = [0, *([1] if body[0] & 1 else []), *([2] if body[0] & 2 else [])]
                    sheet.header, sheet.footer = ("\n".join(dict.fromkeys(filter(None, (texts[2 * page + part] for page in chosen)))) for part in (0, 1))
                elif kind == 550:
                    self._drawing(sheet, targets.get(self.text(body, 0)[0]))
            except (error, *BROKEN):
                sheet.damaged = True
        self.add_formulas(sheet, found, shared, arrays)
        for part in targets.values():
            if posixpath.basename(part).lower().startswith("comments") and part.endswith(".bin"):
                self._comments(sheet, part)

    def _add(self, sheet, row, column, value, style, runs=()):
        number_format, look = self.styles[style] if style < len(self.styles) else ("General", 0)
        self.add(sheet, row, column, value, number_format, look)
        if runs and (row, column) in sheet.cells:
            if rich := rich_text(font_parts(value, runs, look, self.fonts)):
                sheet.rich[row, column] = rich

    @staticmethod
    def _formula(body, position):
        size = unpack_from("<I", body, position)[0]
        end = position + 4 + size
        return body[position + 4:end], body[end + 4:]

    def _comments(self, sheet, part):
        authors, author, cell = [], "", None
        for kind, body in _records(self._part(part)):
            try:
                if kind == 632:
                    authors.append(self.text(body, 0)[0])
                elif kind == 635:
                    number, row, _, column = unpack_from("<4I", body)
                    author, cell = authors[number] if number < len(authors) else "", (row, column)
                elif kind == 637 and cell and cell[0] < 1048576 and cell[1] < 16384:
                    sheet.comments[cell] = author, self.text(body, 1)[0]
            except (error, *BROKEN):
                sheet.damaged = True
