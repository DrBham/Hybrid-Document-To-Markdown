"""Reads Outlook messages (.msg) and winmail.dat files for the mail reader.

Both hold a message as a list of numbered properties (MAPI). Microsoft describes the .msg file in MS-OXMSG, winmail.dat
(TNEF) in MS-OXTNEF, and the meaning of the property numbers in MS-OXPROPS.
"""
from datetime import datetime, timedelta
from email import message_from_string
from io import BytesIO
import re
import struct

import olefile

from .html_converter import url_scheme
from .mail_reader import (CONTROL_CHARACTERS, MAX_NESTED_MESSAGES, AttachedFile, MailMessage, decode_mail_text,
                          decoded_header, is_sent_by_mailing_list, message_from_bytes, people_except_sender,
                          read_mime_message, without_needless_quotes)
from .office_package import DAMAGED_MESSAGE
from ..core.models import UnsupportedSource

# Types of property values.
UNICODE, STRING, BINARY, OBJECT, TIME = 0x1F, 0x1E, 0x102, 0x0D, 0x40
_FIXED_SIZE_FORMATS = {2: "<h", 3: "<i", 4: "<f", 5: "<d", 0x0B: "<H", 0x14: "<q", TIME: "<Q"}

# Numbers of the properties of a message.
_MESSAGE_CLASS, _SUBJECT, _NORMALIZED_SUBJECT, _INTERNET_HEADERS = 0x1A, 0x37, 0x0E1D, 0x7D
_SENDER_NAME, _SENDER_ADDRESS, _SENDER_SMTP_ADDRESS = 0x0C1A, 0x0C1F, 0x5D01
_ON_BEHALF_OF_NAME, _ON_BEHALF_OF_ADDRESS, _ON_BEHALF_OF_SMTP_ADDRESS = 0x42, 0x65, 0x5D02
_REPLY_TO_NAMES, _SHOWN_TO, _SHOWN_CC, _SHOWN_BCC = 0x50, 0x0E04, 0x0E03, 0x0E02
_SENT_TIME, _DELIVERY_TIME, _CREATION_TIME = 0x39, 0x0E06, 0x3007
_IMPORTANCE, _SENSITIVITY, _START_TIME, _END_TIME = 0x17, 0x36, 0x60, 0x61
_PLAIN_BODY, _RTF_REPORT, _COMPRESSED_RTF_BODY, _HTML_BODY = 0x1000, 0x1001, 0x1009, 0x1013
_TEXT_CODE_PAGE, _HTML_CODE_PAGE = 0x3FFD, 0x3FDE
# ... of a recipient or an attachment.
_DISPLAY_NAME, _RECIPIENT_DISPLAY_NAME, _EMAIL_ADDRESS, _SMTP_ADDRESS = 0x3001, 0x5FF6, 0x3003, 0x39FE
_RECIPIENT_TYPE, _TO, _CC, _BCC = 0x0C15, 1, 2, 3
_ATTACHED_DATA, _ATTACH_METHOD, _ATTACHED_MESSAGE = 0x3701, 0x3705, 5
_LONG_FILE_NAME, _SHORT_FILE_NAME, _LONG_PATH, _SHORT_PATH = 0x3707, 0x3704, 0x370D, 0x3708
_MIME_TYPE, _CONTENT_ID, _CONTENT_LOCATION = 0x370E, 0x3712, 0x3713
# ... of a contact.
_BIRTHDAY, _ANNIVERSARY = 0x3A42, 0x3A41

# Properties from this number on are named: every file gives them numbers of its own and lists what these stand for.
_FIRST_NAMED_PROPERTY = 0x8000
_NAMED = 0x10000  # added here to the lasting number of a named property, to keep it apart from the others
_CATEGORIES = 2 * _NAMED  # this one is named by a text
_MEETING_START, _MEETING_END, _MEETING_PLACE, _MEETING_REPEATS = (
    _NAMED + 0x820D, _NAMED + 0x820E, _NAMED + 0x8208, _NAMED + 0x8232)
_COMMON_START, _COMMON_END = _NAMED + 0x8516, _NAMED + 0x8517
_TASK_STATUS, _TASK_PROGRESS, _TASK_START, _TASK_DUE, _TASK_OWNER = (
    _NAMED + 0x8101, _NAMED + 0x8102, _NAMED + 0x8104, _NAMED + 0x8105, _NAMED + 0x811F)
_TASK_STATUS_TEXTS = ("Not started", "In progress", "Completed", "Waiting on someone else", "Deferred")
_CONTACT_FIELDS = (
    ("Name", _DISPLAY_NAME), ("Company", 0x3A16), ("Department", 0x3A18), ("Job title", 0x3A17), ("Profession", 0x3A46),
    ("Business phone", 0x3A08), ("Business phone 2", 0x3A1B), ("Mobile phone", 0x3A1C), ("Home phone", 0x3A09),
    ("Home phone 2", 0x3A2F), ("Primary phone", 0x3A1A), ("Company phone", 0x3A57), ("Assistant's phone", 0x3A2E),
    ("Callback", 0x3A02), ("Car phone", 0x3A1E), ("Radio phone", 0x3A1D), ("Pager", 0x3A21), ("ISDN", 0x3A2D),
    ("Telex", 0x3A2C), ("TTY", 0x3A4B), ("Other phone", 0x3A1F), ("Business fax", 0x3A24), ("Home fax", 0x3A25),
    ("Other fax", 0x3A23), ("Office", 0x3A19), ("Business address", _NAMED + 0x801B, 0x3A15),
    ("Home address", _NAMED + 0x801A), ("Other address", _NAMED + 0x801C), ("Web page", 0x3A51, 0x3A50),
    ("Chat", _NAMED + 0x8062), ("Spouse", 0x3A48), ("Nickname", 0x3A4F), ("Manager", 0x3A4E), ("Assistant", 0x3A30))
_CONTACT_EMAILS = (("E-mail", _NAMED + 0x8083), ("E-mail 2", _NAMED + 0x8093), ("E-mail 3", _NAMED + 0x80A3))

_ENCODING_BY_CODE_PAGE = {
    1200: "", 20127: "cp1252", 20866: "koi8_r", 21866: "koi8_u", 28591: "cp1252", 50220: "iso2022_jp",
    50221: "iso2022_jp", 50222: "iso2022_jp", 51932: "euc_jp", 51949: "euc_kr", 54936: "gb18030", 65001: "utf-8"}
_TICKS_TO_YEAR_10000 = 2650467744000000000  # of 100 ns since 1601
# What Outlook puts in front of the text it compresses (MS-OXRTFCP).
_RTF_DICTIONARY_START = (
    rb"{\rtf1\ansi\mac\deff0\deftab720{\fonttbl;}{\f0\fnil \froman \fswiss \fmodern \fscript \fdecor MS Sans Serif"
    rb"SymbolArialTimes New RomanCourier{\colortbl\red0\green0\blue0" b"\r\n" rb"\par \pard\plain\f0\fs20\b\i\u\tab\tx")


def _code_page_to_encoding(code_page):
    if code_page in _ENCODING_BY_CODE_PAGE:
        return _ENCODING_BY_CODE_PAGE[code_page]
    if 28590 < code_page < 28606:
        return f"iso8859_{code_page - 28590}"
    return f"cp{code_page}" if code_page > 0 else ""


class _Properties(dict):
    """MAPI properties, {number: (type, value)}."""

    encodings = ("", "")  # of 8-bit text and of the HTML body

    def text(self, *numbers):
        """The first of these properties that holds text."""
        for number in numbers:
            kind, value = self.get(number, (0, b""))
            if kind == UNICODE:
                value = value.decode("utf-16-le", "replace")
            elif kind == STRING:
                value = decode_mail_text(value.rstrip(b"\0"), self.encodings[0])[0]
            if not isinstance(value, str):
                continue
            is_body = number >> 8 == _PLAIN_BODY >> 8
            if not is_body:  # a name ends at its first zero; a damaged file has signs of others behind it
                value = value.replace("\0, ", ", ").partition("\0")[0]
            if value.strip("\0 \r\n\t"):
                return value.rstrip("\0")
        return ""

    def email_address(self, *numbers):
        """The first of these properties that holds an address with an "@"; Exchange has other ones."""
        return next((text for text in map(self.text, numbers) if "@" in text), "")

    def number(self, number, default=0):
        kind, value = self.get(number, (0, b""))
        number_format = _FIXED_SIZE_FORMATS.get(kind)
        if number_format is None or len(value) < struct.calcsize(number_format):
            return default
        return struct.unpack_from(number_format, value)[0]

    def time(self, *numbers):
        """The first of these properties that holds a time, as text."""
        for number in numbers:
            ticks = self.number(number) if self.get(number, (0,))[0] == TIME else 0
            if 0 < ticks < _TICKS_TO_YEAR_10000:
                value = datetime(1601, 1, 1) + timedelta(microseconds=ticks // 10)
                if 1601 < value.year < 4500:  # Outlook writes 4501 for "none"
                    return value.strftime("%Y-%m-%d %H:%M" + (":%S" if value.second else "")) + " UTC"
        return ""

    def find_encodings(self, outer=("", "")):
        """Set the encodings from the code pages of this message, or take over those of the message around it."""
        text_encoding = _code_page_to_encoding(self.number(_TEXT_CODE_PAGE))
        html_encoding = _code_page_to_encoding(self.number(_HTML_CODE_PAGE))
        self.encodings = text_encoding or html_encoding or outer[0], html_encoding or text_encoding or outer[1]


def read_outlook_message(data, options):
    try:
        with olefile.OleFileIO(BytesIO(data)) as container:
            storage = _read_storage(container, min(options.max_uncompressed_bytes, 4 * len(data)))
    except Exception as exc:  # olefile has no common error for damaged files
        raise UnsupportedSource(DAMAGED_MESSAGE) from exc
    if not any(name.startswith("__substg1.0_") for name in storage):
        raise UnsupportedSource(DAMAGED_MESSAGE)
    return _read_message(storage, _read_named_properties(storage.get("__nameid_version1.0")), ("", ""), 0)


def _read_storage(container, max_bytes):
    """The streams as nested dictionaries. A size the file cannot hold belongs to a damaged stream."""
    root = {}
    for path in container.listdir():
        size = container.get_size(path)
        if not 0 <= size <= max_bytes or len(path) > 40:
            continue
        max_bytes -= size
        storage = root
        for name in path[:-1]:
            storage = storage.setdefault(name, {})
            if not isinstance(storage, dict):
                break
        else:
            try:
                storage[path[-1]] = container.openstream(path).read()
            except Exception:  # a broken stream costs only itself
                continue
    return root


def _read_named_properties(storage):
    """{number in this file: lasting number of the named property} (MS-OXMSG 2.2.3)."""
    if not isinstance(storage, dict):
        return {}
    entries, texts = storage.get("__substg1.0_00030102", b""), storage.get("__substg1.0_00040102", b"")
    lasting_numbers = {}
    for offset in range(0, min(len(entries) - 7, 8 * 0x8000), 8):
        name, kind, index = struct.unpack_from("<IHH", entries, offset)
        has_text_name = kind & 1
        if not has_text_name:
            lasting_numbers[_FIRST_NAMED_PROPERTY + index] = _NAMED + name
        elif texts[name:name + 20] == struct.pack("<I", 16) + "Keywords".encode("utf-16-le"):
            lasting_numbers[_FIRST_NAMED_PROPERTY + index] = _CATEGORIES
    return lasting_numbers


def _read_properties(storage, header_size, lasting_numbers, encodings):
    """The properties of a storage; ``header_size`` is that of its stream with the values of fixed size."""
    properties = _Properties()
    fixed_values = storage.get("__properties_version1.0", b"")
    if isinstance(fixed_values, bytes):
        for offset in range(header_size, len(fixed_values) - 15, 16):
            kind, number = struct.unpack_from("<HH", fixed_values, offset)
            if kind in _FIXED_SIZE_FORMATS:
                properties[lasting_numbers.get(number, number)] = kind, fixed_values[offset + 8:offset + 16]
    for name, value in storage.items():
        if match := re.fullmatch(r"__substg1\.0_([0-9A-F]{4})([0-9A-F]{4})", name, re.I):
            number, kind = int(match[1], 16), int(match[2], 16)
            number = lasting_numbers.get(number, number)
            has_right_type = isinstance(value, dict) == (kind == OBJECT)
            if has_right_type and (kind != STRING or number not in properties):
                properties[number] = kind, value
        elif match := re.fullmatch(r"__substg1\.0_([0-9A-F]{4})10(1[EF])-[0-9A-F]{8}", name, re.I):
            # One of several texts of the same property.
            number, kind = int(match[1], 16), int(match[2], 16)
            number = lasting_numbers.get(number, number)
            known_kind, known_texts = properties.get(number, (0, b""))
            if known_kind != kind:
                known_texts = b""
            separator = ", ".encode("utf-16-le" if kind == UNICODE else "ascii") if known_texts else b""
            properties[number] = kind, known_texts + separator + value
    properties.find_encodings(encodings)
    return properties


def _read_message(storage, lasting_numbers, encodings, depth):
    """The message in a storage; ``depth`` is how many messages it is inside of."""
    properties = _read_properties(storage, 24 if depth else 32, lasting_numbers, encodings)
    recipients, attachments = [], []
    for name, part in sorted(storage.items()):
        if not isinstance(part, dict):
            continue
        if name.lower().startswith("__recip_version1.0_"):
            recipients.append(_read_properties(part, 8, lasting_numbers, properties.encodings))
        elif name.lower().startswith("__attach_version1.0_"):
            attachments.append(_read_properties(part, 8, lasting_numbers, properties.encodings))
    mail = build_mail(properties, recipients)
    skipped_count = 0
    for attachment in attachments:
        kind, data = attachment.get(_ATTACHED_DATA, (0, b""))
        name = attachment.text(_LONG_FILE_NAME, _SHORT_FILE_NAME, _DISPLAY_NAME)
        if kind == OBJECT and attachment.number(_ATTACH_METHOD) == _ATTACHED_MESSAGE:
            message = None
            if depth < MAX_NESTED_MESSAGES:
                message = _read_message(data, lasting_numbers, properties.encodings, depth + 1)
                name = name or message.subject
            else:
                skipped_count += 1
            mail.files.append(AttachedFile(name or "Message", "message/rfc822", message))
        elif attachment.text(_MIME_TYPE).lower() == "multipart/signed" and kind == BINARY:
            signed_mail = read_mime_message(message_from_bytes(data))
            mail.bodies = mail.bodies or signed_mail.bodies
            mail.files += signed_mail.files
            mail.notes += signed_mail.notes
        else:
            _add_attached_file(mail, attachment, name, data if kind == BINARY else None)
    if skipped_count:
        mail.notes.append(f"Messages nested more than {MAX_NESTED_MESSAGES} deep are not converted.")
    return mail


def _add_attached_file(mail, attachment, name, data):
    name, address = re.split(r"[\\/]", name)[-1], attachment.text(_LONG_PATH, _SHORT_PATH)
    if data is None and url_scheme(address) in {"http", "https"}:
        name = f"{name} ({address})"  # a file in the cloud
    if data is not None or name:
        mail.files.append(AttachedFile(name, attachment.text(_MIME_TYPE), data, attachment.text(_CONTENT_ID),
                                       attachment.text(_CONTENT_LOCATION)))


def _format_person(name, address):
    name = name.strip().strip("'\"")
    if "@" not in address or address.strip().strip("'").lower() == name.lower():
        return name or address
    return f"{name} <{address.strip()}>" if name else address


def build_mail(properties, recipients):
    """A message from its MAPI properties and those of its recipients."""
    mail = MailMessage()
    mail.subject = properties.text(_SUBJECT, _NORMALIZED_SUBJECT)
    if mail.subject[:1] == "\x01":  # then the length of "RE: " follows
        mail.subject = mail.subject[2:]
    mail.subject = " ".join(CONTROL_CHARACTERS.sub("", mail.subject).split())
    message_class = properties.text(_MESSAGE_CLASS).lower()
    if message_class.startswith("ipm.contact"):
        _add_contact_fields(properties, mail)
    else:
        _add_mail_fields(properties, recipients, mail)
    if message_class.startswith(("ipm.appointment", "ipm.schedule")):
        mail.add_field("Start", properties.time(_MEETING_START, _COMMON_START, _START_TIME))
        mail.add_field("End", properties.time(_MEETING_END, _COMMON_END, _END_TIME))
        mail.add_field("Place", properties.text(_MEETING_PLACE))
        mail.add_field("Repeats", properties.text(_MEETING_REPEATS))
    elif message_class.startswith("ipm.task"):
        _add_task_fields(properties, mail)
    _add_body(properties, mail)
    return mail


def _add_mail_fields(properties, recipients, mail):
    internet_headers = message_from_string(
        re.sub(r"\A\s*Microsoft Mail Internet Headers.*\n", "", properties.text(_INTERNET_HEADERS)))

    def read_header(name):
        return without_needless_quotes(decoded_header(internet_headers, name))

    sender_name = properties.text(_SENDER_NAME)
    sender = _format_person(
        properties.text(_ON_BEHALF_OF_NAME, _SENDER_NAME),
        properties.email_address(_ON_BEHALF_OF_SMTP_ADDRESS, _ON_BEHALF_OF_ADDRESS, _SENDER_SMTP_ADDRESS,
                                 _SENDER_ADDRESS))
    if "@" not in sender and decoded_header(internet_headers, "From"):
        sender = read_header("From")
    mail.add_field("From", sender)
    writer = _format_person(sender_name, properties.email_address(_SENDER_SMTP_ADDRESS, _SENDER_ADDRESS))
    wrote_for_somebody_else = properties.text(_ON_BEHALF_OF_NAME) and sender_name != properties.text(_ON_BEHALF_OF_NAME)
    if wrote_for_somebody_else and not is_sent_by_mailing_list(internet_headers, writer):
        mail.add_field("Sender", people_except_sender(writer, sender))
    reply_to = read_header("Reply-To") or properties.text(_REPLY_TO_NAMES)
    mail.add_field("Reply-To", people_except_sender(reply_to, sender))
    people_by_type = {_TO: [], _CC: [], _BCC: []}
    for recipient in recipients:
        person = _format_person(recipient.text(_DISPLAY_NAME, _RECIPIENT_DISPLAY_NAME),
                                recipient.email_address(_SMTP_ADDRESS, _EMAIL_ADDRESS))
        people_by_type.get(recipient.number(_RECIPIENT_TYPE, _TO) & 0xF, []).append(person)
    for recipient_type, label, shown_names in (
            (_TO, "To", _SHOWN_TO), (_CC, "Cc", _SHOWN_CC), (_BCC, "Bcc", _SHOWN_BCC)):
        people = ", ".join(filter(None, people_by_type[recipient_type]))
        mail.add_field(label, people or properties.text(shown_names) or read_header(label))
    sent_time = decoded_header(internet_headers, "Date")
    mail.add_field("Date", sent_time or properties.time(_SENT_TIME, _DELIVERY_TIME, _CREATION_TIME))
    mail.add_field("Importance", {0: "Low", 2: "High"}.get(properties.number(_IMPORTANCE, 1)))
    mail.add_field("Sensitivity", {1: "Personal", 2: "Private", 3: "Confidential"}.get(properties.number(_SENSITIVITY)))
    mail.add_field("Categories", properties.text(_CATEGORIES))


def _add_task_fields(properties, mail):
    mail.add_field("Start", properties.time(_TASK_START, _COMMON_START)[:10])
    mail.add_field("Due", properties.time(_TASK_DUE, _COMMON_END)[:10])
    status = properties.number(_TASK_STATUS, -1)
    mail.add_field("Status", _TASK_STATUS_TEXTS[status] if 0 <= status < len(_TASK_STATUS_TEXTS) else "")
    share_done = properties.number(_TASK_PROGRESS, 0)
    mail.add_field("Complete", f"{share_done:.0%}" if 0 < share_done <= 1 else "")
    mail.add_field("Owner", properties.text(_TASK_OWNER))


def _add_contact_fields(properties, mail):
    for label, *numbers in _CONTACT_FIELDS:
        mail.add_field(label, properties.text(*numbers))
    for label, name_number in _CONTACT_EMAILS:
        mail.add_field(label, properties.text(name_number, name_number + 1))  # the address comes behind the name
    mail.add_field("Birthday", properties.time(_BIRTHDAY)[:10])
    mail.add_field("Anniversary", properties.time(_ANNIVERSARY)[:10])
    mail.add_field("Categories", properties.text(_CATEGORIES))
    if mail.subject == properties.text(_DISPLAY_NAME).strip():
        mail.fields = [field for field in mail.fields if field[0] != "Name"]


def _add_body(properties, mail):
    """Add the HTML body, else the RTF one when it holds HTML, else the plain text."""
    kind, html = properties.get(_HTML_BODY, (0, b""))
    if kind == BINARY:
        html = decode_mail_text(html, properties.encodings[1], html=True)[0]
    else:
        html = properties.text(_HTML_BODY)
    plain_text = properties.text(_PLAIN_BODY, _RTF_REPORT)
    rich_text = b""
    if not html.strip("\0 \r\n"):
        kind, compressed = properties.get(_COMPRESSED_RTF_BODY, (0, b""))
        rich_text = decompress_rtf(compressed) if kind == BINARY else b""
        html = rich_text and _extract_html(rich_text) or ""
    is_made_from_plain_text = b"\\fromtext" in rich_text[:4096]
    if html.strip("\0 \r\n"):
        mail.bodies.append(("html", html))
    elif rich_text and not is_made_from_plain_text:
        mail.bodies.append(("rtf", (rich_text, plain_text)))
    elif plain_text.strip():
        mail.bodies.append(("text", plain_text))
    elif rich_text:
        mail.bodies.append(("rtf", (rich_text, "")))


def _extract_html(rich_text):
    try:
        from .rtf_reader import extract_wrapped_html
        return extract_wrapped_html(rich_text)
    except Exception:  # damaged RTF must not cost the plain text
        return None


_TNEF_START = b"\x78\x9f\x3e\x22"
_TNEF_ATTACHMENT_LEVEL = 2
# Attributes of winmail.dat; the older ones hold what a MAPI property holds in newer files.
_TNEF_CODE_PAGE, _TNEF_NEW_ATTACHMENT = 0x9007, 0x9002
_TNEF_MESSAGE_PROPERTIES, _TNEF_ATTACHMENT_PROPERTIES, _TNEF_RECIPIENTS = 0x9003, 0x9005, 0x9004
_TNEF_OLD_MESSAGE_TEXTS = {0x8004: _SUBJECT, 0x800C: _PLAIN_BODY}
_TNEF_OLD_FILE_NAME, _TNEF_OLD_FILE_DATA = 0x8010, 0x800F


def read_winmail_dat(data, depth=0):
    """The message in a winmail.dat, which Outlook sends to other mail programs; None when it is damaged."""
    if data[:4] != _TNEF_START:
        return None
    properties, recipients, attachments = _read_tnef_attributes(data)
    mail = build_mail(properties, recipients)
    for attachment in attachments:
        kind, value = attachment.get(_ATTACHED_DATA, (0, b""))
        name = attachment.text(_LONG_FILE_NAME, _SHORT_FILE_NAME, _DISPLAY_NAME)
        if kind == OBJECT:
            message = read_winmail_dat(value[16:], depth + 1) if depth < MAX_NESTED_MESSAGES else None
            name = name or message and message.subject or "Message"
            mail.files.append(AttachedFile(name, "message/rfc822", message))
        else:
            mail.files.append(AttachedFile(re.split(r"[\\/]", name)[-1], attachment.text(_MIME_TYPE), value,
                                           attachment.text(_CONTENT_ID), attachment.text(_CONTENT_LOCATION)))
    return mail


def _read_tnef_attributes(data):
    """(properties of the message, those of its recipients, those of its attachments)"""
    properties, recipients, attachments = _Properties(), [], []
    encodings, position = ("", ""), 6
    try:
        while position + 9 <= len(data):
            level, attribute, size = struct.unpack_from("<BII", data, position)
            value = data[position + 9:position + 9 + size]
            position += 11 + size  # with a checksum of two bytes
            attribute &= 0xFFFF
            if attribute == _TNEF_CODE_PAGE and size >= 4:
                encodings = (f"cp{struct.unpack_from('<I', value)[0]}",) * 2
            elif attribute == _TNEF_NEW_ATTACHMENT:
                attachments.append(_Properties())
            elif attribute in {_TNEF_MESSAGE_PROPERTIES, _TNEF_ATTACHMENT_PROPERTIES}:
                target = attachments[-1] if level == _TNEF_ATTACHMENT_LEVEL and attachments else properties
                target.update(_read_tnef_properties(value, 0)[0])
                target.find_encodings(encodings)
            elif attribute == _TNEF_RECIPIENTS and size >= 4:
                offset = 4
                for _ in range(min(struct.unpack_from("<I", value)[0], len(value) // 8)):
                    recipient, offset = _read_tnef_properties(value, offset)
                    recipient.find_encodings(encodings)
                    recipients.append(recipient)
            elif attribute in _TNEF_OLD_MESSAGE_TEXTS:
                properties.setdefault(_TNEF_OLD_MESSAGE_TEXTS[attribute], (STRING, value))
            elif attribute == _TNEF_OLD_FILE_NAME and attachments:
                attachments[-1].setdefault(_SHORT_FILE_NAME, (STRING, value))
            elif attribute == _TNEF_OLD_FILE_DATA and attachments:
                attachments[-1].setdefault(_ATTACHED_DATA, (BINARY, value))
    except struct.error:  # cut off: what was read before is good
        pass
    return properties, recipients, attachments


def _read_tnef_properties(data, position):
    """One list of MAPI properties (MS-OXTNEF 2.1.3.4) and the position behind it."""
    def read_count(position):
        return struct.unpack_from("<I", data, position)[0], position + 4

    properties = _Properties()
    property_count, position = read_count(position)
    for _ in range(min(property_count, len(data) // 8)):
        kind, number = struct.unpack_from("<HH", data, position)
        position += 4
        if number >= _FIRST_NAMED_PROPERTY:
            has_text_name, name = struct.unpack_from("<II", data, position + 16)
            position += 24
            if has_text_name:  # then ``name`` is the length of the text
                position += _round_up_to_four(name)
            else:
                number = _NAMED + name
        value_type, has_many_values = kind & 0xFFF, kind & 0x1000
        has_variable_size = value_type in {UNICODE, STRING, BINARY, OBJECT}
        value_count = 1
        if has_many_values or has_variable_size:
            value_count, position = read_count(position)
        if not has_variable_size:
            size = 16 if value_type == 0x48 else 8 if value_type in {5, 6, 7, 0x14, TIME} else 4
            properties[number] = kind, data[position:position + size]
            position += size * value_count
            continue
        for index in range(min(value_count, len(data) // 4)):
            size, position = read_count(position)
            if index == 0:
                properties[number] = kind, data[position:position + size]
            position += _round_up_to_four(size)
    return properties, position


def _round_up_to_four(size):
    return size + 3 & ~3


_COMPRESSED_RTF, _UNCOMPRESSED_RTF = 0x75465A4C, 0x414C454D  # "LZFu" and "MELA"
_RTF_WINDOW_SIZE = 4096


def decompress_rtf(data):
    """The text of a compressed RTF body (MS-OXRTFCP).

    Every eight items follow a byte with one bit for each: 0 is one sign of the text, 1 is a place in the last 4,096
    signs and the number of signs to repeat from there.
    """
    if len(data) < 16:
        return b""
    _, size, compression = struct.unpack_from("<III", data)
    if compression == _UNCOMPRESSED_RTF:
        return data[16:16 + size]
    if compression != _COMPRESSED_RTF:
        return b""
    window = bytearray(_RTF_DICTIONARY_START.ljust(_RTF_WINDOW_SIZE, b"\0"))
    window_position = len(_RTF_DICTIONARY_START)
    output, position = bytearray(), 16
    while position < len(data):
        item_types = data[position]
        position += 1
        for bit in range(8):
            if item_types >> bit & 1:
                if position + 2 > len(data):
                    return bytes(output)
                reference = data[position] << 8 | data[position + 1]
                position += 2
                start, length = reference >> 4, (reference & 15) + 2
                if start == window_position:  # the mark of the end
                    return bytes(output)
                for offset in range(length):
                    byte = window[(start + offset) % _RTF_WINDOW_SIZE]
                    output.append(byte)
                    window[window_position] = byte
                    window_position = (window_position + 1) % _RTF_WINDOW_SIZE
            elif position < len(data):
                output.append(data[position])
                window[window_position] = data[position]
                window_position = (window_position + 1) % _RTF_WINDOW_SIZE
                position += 1
            else:
                return bytes(output)
    return bytes(output)
