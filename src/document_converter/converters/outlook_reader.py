"""Read Outlook messages (.msg, MS-OXMSG) and winmail.dat (TNEF, MS-OXTNEF) for the mail reader."""
from datetime import datetime, timedelta
from email import message_from_string
from io import BytesIO
import re
import struct

import olefile

from .html_converter import url_scheme
from .mail_reader import CONTROL_CHARACTERS, MAX_NESTED_MESSAGES, AttachedFile, MailMessage, is_sent_by_mailing_list, decode_mail_text, decoded_header, message_from_bytes, people_except_sender, read_mime_message, without_needless_quotes
from .office_package import DAMAGED_MESSAGE
from ..core.models import UnsupportedSource

UNICODE, STRING, BINARY, OBJECT, TIME = 0x1F, 0x1E, 0x102, 0x0D, 0x40
_FIXED = {2: "<h", 3: "<i", 4: "<f", 5: "<d", 0x0B: "<H", 0x14: "<q", TIME: "<Q"}
_NAMED = 0x10000  # added to the number of a named property
_CATEGORIES = 2 * _NAMED  # this one is named by a text
_STATUS = ("Not started", "In progress", "Completed", "Waiting on someone else", "Deferred")
# What Outlook puts in front of the text it compresses (MS-OXRTFCP).
_RTF_START = (rb"{\rtf1\ansi\mac\deff0\deftab720{\fonttbl;}{\f0\fnil \froman \fswiss \fmodern \fscript \fdecor MS Sans SerifSymbolArial"
              rb"Times New RomanCourier{\colortbl\red0\green0\blue0" b"\r\n" rb"\par \pard\plain\f0\fs20\b\i\u\tab\tx")


class _Properties(dict):
    """MAPI properties by number. ``pages`` are the code pages of 8-bit text and of the HTML body."""

    pages = ("", "")

    def text(self, *numbers):
        for number in numbers:
            kind, value = self.get(number, (0, b""))
            if kind == UNICODE:
                value = value.decode("utf-16-le", "replace")
            elif kind == STRING:
                value = decode_mail_text(value.rstrip(b"\0"), self.pages[0])[0]
            if isinstance(value, str) and number >> 8 != 0x10:  # a name ends at its first zero; a damaged file has signs of others behind it
                value = value.replace("\0, ", ", ").partition("\0")[0]
            if isinstance(value, str) and value.strip("\0 \r\n\t"):
                return value.rstrip("\0")
        return ""

    def number(self, number, default=0):
        kind, value = self.get(number, (0, b""))
        size = struct.calcsize(_FIXED.get(kind, "<"))
        return struct.unpack(_FIXED[kind], value[:size])[0] if size and len(value) >= size else default

    def time(self, *numbers):
        for number in numbers:
            ticks = self.number(number) if self.get(number, (0,))[0] == TIME else 0
            if 0 < ticks < 2650467744000000000:  # the year 10000; Outlook writes 4501 for "none"
                value = datetime(1601, 1, 1) + timedelta(microseconds=ticks // 10)
                if 1601 < value.year < 4500:
                    return value.strftime("%Y-%m-%d %H:%M" + (":%S" if value.second else "")) + " UTC"
        return ""

    def find_pages(self, outer=("", "")):
        def page(number):
            number = self.number(number)
            return {65001: "utf-8", 20127: "cp1252", 28591: "cp1252", 50220: "iso2022_jp", 50221: "iso2022_jp", 50222: "iso2022_jp",
                    51932: "euc_jp", 51949: "euc_kr", 20866: "koi8_r", 21866: "koi8_u", 54936: "gb18030", 1200: ""}.get(
                        number, f"iso8859_{number - 28590}" if 28590 < number < 28606 else f"cp{number}" if number > 0 else "")
        text, html = page(0x3FFD), page(0x3FDE)
        self.pages = text or html or outer[0], html or text or outer[1]


def read_outlook_message(data, options):
    try:
        with olefile.OleFileIO(BytesIO(data)) as container:
            tree = _tree(container, min(options.max_uncompressed_bytes, 4 * len(data)))
    except Exception as exc:  # olefile has no common error for damaged files
        raise UnsupportedSource(DAMAGED_MESSAGE) from exc
    if not any(name.startswith("__substg1.0_") for name in tree):
        raise UnsupportedSource(DAMAGED_MESSAGE)
    return _message(tree, _names(tree.get("__nameid_version1.0")), ("", ""), 0)


def _tree(container, budget):
    """The streams as nested dictionaries. A size the file cannot hold belongs to a damaged stream."""
    tree = {}
    for path in container.listdir():
        size = container.get_size(path)
        if not 0 <= size <= budget or len(path) > 40:
            continue
        budget -= size
        node = tree
        for name in path[:-1]:
            node = node.setdefault(name, {})
            if not isinstance(node, dict):
                break
        else:
            try:
                node[path[-1]] = container.openstream(path).read()
            except Exception:  # a broken stream costs only itself
                continue
    return tree


def _names(storage):
    """{property number: number of the named property} (MS-OXMSG 2.2.3)."""
    if not isinstance(storage, dict):
        return {}
    entries, texts, names = storage.get("__substg1.0_00030102", b""), storage.get("__substg1.0_00040102", b""), {}
    for position in range(0, min(len(entries) - 7, 8 * 0x8000), 8):
        name, kind, index = struct.unpack_from("<IHH", entries, position)
        if not kind & 1:
            names[0x8000 + index] = _NAMED + name
        elif texts[name:name + 20] == struct.pack("<I", 16) + "Keywords".encode("utf-16-le"):
            names[0x8000 + index] = _CATEGORIES
    return names


def _properties(storage, skip, names, pages):
    """The properties of a storage; ``skip`` is the size of the header of its property stream."""
    found, fixed = _Properties(), storage.get("__properties_version1.0", b"")
    for position in range(skip, len(fixed) - 15, 16) if isinstance(fixed, bytes) else ():
        kind, number = struct.unpack_from("<HH", fixed, position)
        if kind in _FIXED:
            found[names.get(number, number)] = kind, fixed[position + 8:position + 16]
    for name, value in storage.items():
        match = re.fullmatch(r"__substg1\.0_([0-9A-F]{4})([0-9A-F]{4})", name, re.I)
        if match:
            number, kind = int(match[1], 16), int(match[2], 16)
            number = names.get(number, number)
            if isinstance(value, dict) == (kind == OBJECT) and (kind != STRING or number not in found):
                found[number] = kind, value
        elif match := re.fullmatch(r"__substg1\.0_([0-9A-F]{4})10(1[EF])-[0-9A-F]{8}", name, re.I):  # one of several texts
            number, kind = names.get(int(match[1], 16), int(match[1], 16)), int(match[2], 16)
            before = found.get(number, (0, b""))[1] if found.get(number, (0,))[0] == kind else b""
            found[number] = kind, before + (", " * bool(before)).encode("utf-16-le" if kind == UNICODE else "ascii") + value
    found.find_pages(pages)
    return found


def _message(storage, names, pages, depth):
    properties = _properties(storage, 24 if depth else 32, names, pages)
    people, files, skipped = [], [], 0
    for name, part in sorted(storage.items()):
        if isinstance(part, dict) and name.lower().startswith("__recip_version1.0_"):
            people.append(_properties(part, 8, names, properties.pages))
        elif isinstance(part, dict) and name.lower().startswith("__attach_version1.0_"):
            files.append(_properties(part, 8, names, properties.pages))
    mail = mapi_mail(properties, people)
    for part in files:
        kind, value = part.get(0x3701, (0, b""))
        name = part.text(0x3707, 0x3704, 0x3001)
        if kind == OBJECT and part.number(0x3705) == 5:
            if depth < MAX_NESTED_MESSAGES:
                value = _message(value, names, properties.pages, depth + 1)
                name = name or value.subject
            else:
                value, skipped = None, skipped + 1
            mail.files.append(AttachedFile(name or "Message", "message/rfc822", value))
            continue
        if part.text(0x370E).lower() == "multipart/signed" and kind == BINARY:
            inner = read_mime_message(message_from_bytes(value))
            mail.bodies = mail.bodies or inner.bodies
            mail.files += inner.files
            mail.notes += inner.notes
            continue
        name, address = re.split(r"[\\/]", name)[-1], part.text(0x370D, 0x3708)
        if kind != BINARY and url_scheme(address) in {"http", "https"}:
            name = f"{name} ({address})"  # a file in the cloud
        item = AttachedFile(name, part.text(0x370E), value if kind == BINARY else None,
                     part.text(0x3712), part.text(0x3713))
        if kind == BINARY or name:
            mail.files.append(item)
    if skipped:
        mail.notes.append(f"Messages nested more than {MAX_NESTED_MESSAGES} deep are not converted.")
    return mail


def _person(name, address):
    name = name.strip().strip("'\"")
    if "@" not in address or address.strip().strip("'").lower() == name.lower():
        return name or address
    return f"{name} <{address.strip()}>" if name else address


def mapi_mail(properties, people):
    """A message from its MAPI properties and those of its recipients."""
    mail = MailMessage()
    kind = properties.text(0x1A).lower()
    mail.subject = properties.text(0x37, 0x0E1D)
    if mail.subject[:1] == "\x01":  # then the length of "RE: " follows
        mail.subject = mail.subject[2:]
    mail.subject = " ".join(CONTROL_CHARACTERS.sub("", mail.subject).split())
    sent = message_from_string(re.sub(r"\A\s*Microsoft Mail Internet Headers.*\n", "", properties.text(0x7D)))
    if kind.startswith("ipm.contact"):
        _contact(properties, mail)
    else:
        sender = _person(properties.text(0x42, 0x0C1A), next(filter(lambda text: "@" in text, (
            properties.text(number) for number in (0x5D02, 0x65, 0x5D01, 0x0C1F))), ""))
        sender = sender if "@" in sender or not decoded_header(sent, "From") else without_needless_quotes(decoded_header(sent, "From"))
        mail.add_field("From", sender)
        writer = _person(properties.text(0x0C1A), next(filter(lambda text: "@" in text, (properties.text(0x5D01), properties.text(0x0C1F))), ""))
        if properties.text(0x42) and properties.text(0x0C1A) != properties.text(0x42) and not is_sent_by_mailing_list(sent, writer):
            mail.add_field("Sender", people_except_sender(writer, sender))  # who wrote on behalf of somebody else
        mail.add_field("Reply-To", people_except_sender(without_needless_quotes(decoded_header(sent, "Reply-To")) or properties.text(0x50), sender))
        listed = {1: [], 2: [], 3: []}
        for person in people:
            name = _person(person.text(0x3001, 0x5FF6), next(filter(lambda text: "@" in text, (
                person.text(number) for number in (0x39FE, 0x3003))), ""))
            listed.get(person.number(0x0C15, 1) & 0xF, []).append(name)
        for number, label, shown in ((1, "To", 0x0E04), (2, "Cc", 0x0E03), (3, "Bcc", 0x0E02)):
            mail.add_field(label, ", ".join(filter(None, listed[number])) or properties.text(shown) or without_needless_quotes(decoded_header(sent, label)))
        mail.add_field("Date", decoded_header(sent, "Date") or properties.time(0x39, 0x0E06, 0x3007))
        mail.add_field("Importance", {0: "Low", 2: "High"}.get(properties.number(0x17, 1)))
        mail.add_field("Sensitivity", {1: "Personal", 2: "Private", 3: "Confidential"}.get(properties.number(0x36)))
        mail.add_field("Categories", properties.text(_CATEGORIES))
    if kind.startswith(("ipm.appointment", "ipm.schedule")):
        mail.add_field("Start", properties.time(_NAMED + 0x820D, _NAMED + 0x8516, 0x60))
        mail.add_field("End", properties.time(_NAMED + 0x820E, _NAMED + 0x8517, 0x61))
        mail.add_field("Place", properties.text(_NAMED + 0x8208))
        mail.add_field("Repeats", properties.text(_NAMED + 0x8232))
    elif kind.startswith("ipm.task"):
        mail.add_field("Start", properties.time(_NAMED + 0x8104, _NAMED + 0x8516)[:10])
        mail.add_field("Due", properties.time(_NAMED + 0x8105, _NAMED + 0x8517)[:10])
        status = properties.number(_NAMED + 0x8101, -1)
        mail.add_field("Status", _STATUS[status] if 0 <= status < len(_STATUS) else "")
        done = properties.number(_NAMED + 0x8102, 0)
        mail.add_field("Complete", f"{done:.0%}" if 0 < done <= 1 else "")
        mail.add_field("Owner", properties.text(_NAMED + 0x811F))
    _body(properties, mail)
    return mail


def _contact(properties, mail):
    for label, *numbers in (
            ("Name", 0x3001), ("Company", 0x3A16), ("Department", 0x3A18), ("Job title", 0x3A17), ("Profession", 0x3A46),
            ("Business phone", 0x3A08), ("Business phone 2", 0x3A1B), ("Mobile phone", 0x3A1C), ("Home phone", 0x3A09),
            ("Home phone 2", 0x3A2F), ("Primary phone", 0x3A1A), ("Company phone", 0x3A57), ("Assistant's phone", 0x3A2E), ("Callback", 0x3A02),
            ("Car phone", 0x3A1E), ("Radio phone", 0x3A1D), ("Pager", 0x3A21), ("ISDN", 0x3A2D), ("Telex", 0x3A2C), ("TTY", 0x3A4B),
            ("Other phone", 0x3A1F), ("Business fax", 0x3A24), ("Home fax", 0x3A25), ("Other fax", 0x3A23), ("Office", 0x3A19), ("Business address", _NAMED + 0x801B, 0x3A15),
            ("Home address", _NAMED + 0x801A), ("Other address", _NAMED + 0x801C), ("Web page", 0x3A51, 0x3A50),
            ("Chat", _NAMED + 0x8062), ("Spouse", 0x3A48), ("Nickname", 0x3A4F), ("Manager", 0x3A4E), ("Assistant", 0x3A30)):
        mail.add_field(label, properties.text(*numbers))
    for label, number in (("E-mail", 0x8083), ("E-mail 2", 0x8093), ("E-mail 3", 0x80A3)):
        mail.add_field(label, properties.text(_NAMED + number, _NAMED + number + 1))
    mail.add_field("Birthday", properties.time(0x3A42)[:10])
    mail.add_field("Anniversary", properties.time(0x3A41)[:10])
    mail.add_field("Categories", properties.text(_CATEGORIES))
    if mail.subject == properties.text(0x3001).strip():
        mail.fields = [field for field in mail.fields if field[0] != "Name"]


def _body(properties, mail):
    """The HTML body, else the RTF one when it holds HTML, else the plain text."""
    kind, page = properties.get(0x1013, (0, b""))
    page = decode_mail_text(page, properties.pages[1], html=True)[0] if kind == BINARY else properties.text(0x1013)
    text = properties.text(0x1000, 0x1001)
    rich = b""
    if not page.strip("\0 \r\n"):
        kind, packed = properties.get(0x1009, (0, b""))
        rich = rtf(packed) if kind == BINARY else b""
        page = rich and _html_inside(rich) or ""
    if page.strip("\0 \r\n"):
        mail.bodies.append(("html", page))
    elif rich and b"\\fromtext" not in rich[:4096]:
        mail.bodies.append(("rtf", (rich, text)))
    elif text.strip():
        mail.bodies.append(("text", text))
    elif rich:
        mail.bodies.append(("rtf", (rich, "")))


def read_winmail_dat(data, depth=0):
    """The message in a winmail.dat, which Outlook sends to other mail programs; None when it is damaged."""
    if data[:4] != b"\x78\x9f\x3e\x22":
        return None
    properties, people, files, pages, position = _Properties(), [], [], ("", ""), 6
    try:
        while position + 9 <= len(data):
            level, name, size = struct.unpack_from("<BII", data, position)
            value = data[position + 9:position + 9 + size]
            position += 11 + size
            name &= 0xFFFF
            if name == 0x9007 and size >= 4:
                pages = (f"cp{struct.unpack_from('<I', value)[0]}",) * 2
            elif name == 0x9002:
                files.append(_Properties())
            elif name in {0x9003, 0x9005}:
                target = files[-1] if level == 2 and files else properties
                target.update(_tnef_properties(value, 0)[0])
                target.find_pages(pages)
            elif name == 0x9004 and size >= 4:
                place = 4
                for _ in range(min(struct.unpack_from("<I", value)[0], len(value) // 8)):
                    person, place = _tnef_properties(value, place)
                    person.find_pages(pages)
                    people.append(person)
            elif name in {0x8004, 0x800C}:
                properties.setdefault({0x8004: 0x37, 0x800C: 0x1000}[name], (STRING, value))
            elif name in {0x8010, 0x800F} and files:
                files[-1].setdefault({0x8010: 0x3704, 0x800F: 0x3701}[name], (STRING if name == 0x8010 else BINARY, value))
    except struct.error:  # cut off: what was read before is good
        pass
    mail = mapi_mail(properties, people)
    for part in files:
        kind, value = part.get(0x3701, (0, b""))
        name = part.text(0x3707, 0x3704, 0x3001)
        if kind == OBJECT:
            inner = read_winmail_dat(value[16:], depth + 1) if depth < MAX_NESTED_MESSAGES else None
            mail.files.append(AttachedFile(name or inner and inner.subject or "Message", "message/rfc822", inner))
        else:
            mail.files.append(AttachedFile(re.split(r"[\\/]", name)[-1], part.text(0x370E), value, part.text(0x3712), part.text(0x3713)))
    return mail


def _tnef_properties(data, position):
    """One list of MAPI properties (MS-OXTNEF 2.1.3.4) and the place after it."""
    found = _Properties()
    count, position = struct.unpack_from("<I", data, position)[0], position + 4
    for _ in range(min(count, len(data) // 8)):
        kind, number = struct.unpack_from("<HH", data, position)
        position += 4
        if number >= 0x8000:
            named, name = struct.unpack_from("<II", data, position + 16)
            position += 24
            if named:  # by a text of that length
                position += name + 3 & ~3
            else:
                number = _NAMED + name
        single, many = kind & 0xFFF, kind & 0x1000
        variable = single in {UNICODE, STRING, BINARY, OBJECT}
        values = 1
        if many or variable:
            values, position = struct.unpack_from("<I", data, position)[0], position + 4
        width = 16 if single == 0x48 else 8 if single in {5, 6, 7, 0x14, TIME} else 4
        if not variable:
            found[number] = kind, data[position:position + width]
            position += width * values
            continue
        for index in range(min(values, len(data) // 4)):
            size, position = struct.unpack_from("<I", data, position)[0], position + 4
            if not index:
                found[number] = kind, data[position:position + size]
            position += size + 3 & ~3
    return found, position


def _html_inside(rich):
    try:
        from .rtf_reader import extract_wrapped_html
        return extract_wrapped_html(rich)
    except Exception:  # damaged RTF must not cost the plain text
        return None


def rtf(data):
    """Decompress an RTF body (LZFu, MS-OXRTFCP)."""
    if len(data) < 16:
        return b""
    _, size, magic = struct.unpack_from("<III", data)
    if magic == 0x414C454D:  # MELA: stored as it is
        return data[16:16 + size]
    if magic != 0x75465A4C:
        return b""
    window, place = bytearray(_RTF_START.ljust(4096, b"\0")), len(_RTF_START)
    output, position, end = bytearray(), 16, len(data)
    while position < end:
        control = data[position]
        position += 1
        for bit in range(8):
            if control >> bit & 1:
                if position + 2 > end:
                    return bytes(output)
                word = data[position] << 8 | data[position + 1]
                position += 2
                start, count = word >> 4, (word & 15) + 2
                if start == place:
                    return bytes(output)
                for offset in range(count):
                    byte = window[(start + offset) & 4095]
                    output.append(byte)
                    window[place] = byte
                    place = place + 1 & 4095
            elif position < end:
                output.append(data[position])
                window[place] = data[position]
                place = place + 1 & 4095
                position += 1
            else:
                return bytes(output)
    return bytes(output)
