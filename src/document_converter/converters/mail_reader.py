"""Turn e-mail messages (.eml, .msg), and web archives saved as .doc, into one local HTML page.

``mail_to_html`` is the entry for a file. The page then goes through HtmlConverter, which sanitizes and escapes it.
Nothing is ever fetched, and no address, path or file name from a message is opened. outlook_reader reads .msg files and
gives back a MailMessage, as read_mime_message does for Internet messages.
"""
import binascii
from contextlib import suppress
from email.feedparser import BytesFeedParser
from email.message import Message
from html import escape, unescape
import re
from urllib.parse import unquote, urljoin

from bs4.element import Declaration, PreformattedString

from . import embedded_files
from .embedded_files import convert_embedded_file, lower_headings, new_placeholder_block
from .html_converter import (HIDDEN_STYLE_PATTERN, META_CHARSET_PATTERN, BrowserLikeSoup, linked_file_name,
                             normalize_obsolete_tags, replace_custom_entities, url_scheme)
from .office_package import DAMAGED_MESSAGE
from .plain_text import (HORIZONTAL_RULE_PATTERN, editor_wrap_width, find_layout_blocks, is_code_block,
                         join_paragraph_lines, remove_quotes)
from ..core import progress
from ..core.encoding import declared_encoding, decode_text
from ..core.models import UnsupportedSource
from ..core.markdown_escaping import description_without_path
from ..core.validator import SUPPORTED_FORMATS
from ..embedded_media.converter import MIME_TYPES
from ..embedded_media.picture_formats import convert_to_png

MAX_CONVERTED_ATTACHMENTS = 50
MAX_LISTED_ITEMS = 1000  # attachments, events of a calendar, values of an event
MAX_NESTED_MESSAGES = 5  # messages inside messages
_MAX_NESTED_BER_VALUES = 20
_MAX_NESTED_FRAMES = 10
_MAX_HEAD_LENGTH = 200_000
OLE_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"  # an .msg file begins with it

_CHARSET_NAME_PATTERN = re.compile(rb"([!-~]+)")
# =?charset?B or Q?text?= (RFC 2047). The bounds keep hostile headers quick.
_ENCODED_WORD_PATTERN = re.compile(r"=\?([^?\s]{0,80})\?([bBqQ])\?(.{0,1000}?)\?=", re.S)
_ENCODED_WORDS_PATTERN = re.compile(
    _ENCODED_WORD_PATTERN.pattern + r"(?:\s*" + re.sub(r"\((?!\?)", "(?:", _ENCODED_WORD_PATTERN.pattern) + ")*", re.S)
_WEB_ADDRESS_PATTERN = re.compile(r"<(https?://[^\s<>]+)>|(https?://[^\s<>\"]+)", re.I)
# What stays on a line of its own: an item, a field ("Sent: ..."), or a line drawn with signs.
_OWN_LINE_PATTERN = re.compile(
    r"(?:[-*+]|\(?\w{1,5}[.)])\s|\*?[^\W\d][\w-]{1,19}:\*?\s|(?=([-*#=+|_~])).*\1$")
# Name, parameters and value of a line of a calendar.
_CALENDAR_LINE_PATTERN = re.compile(r'([A-Za-z0-9-]+)((?:;[^=:;]+=(?:"[^"]*"|[^:;"]*))*):(.*)')
CONTROL_CHARACTERS = re.compile("[\0-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\ud800-\udfff\ufffe\uffff]")
_MAILING_LIST_SENDER_PATTERN = re.compile(
    r"bounce|\bowner-|-owner\b|-admin@|-request@|\bnobody@|\broot@|\bwww|\bapache@|@lists?\.", re.I)

_SHOWN_HEADERS = ("From", "Sender", "Reply-To", "To", "Cc", "Bcc", "Newsgroups", "Date", "Importance", "Sensitivity",
                  "Resent-From", "Resent-To", "Resent-Date")
_MAILING_LIST_HEADERS = {"list-id", "list-post", "list-unsubscribe", "list-help", "mailing-list", "precedence"}
EXTENSION_BY_MIME_TYPE = {
    "text/plain": ".txt", "text/html": ".html", "text/csv": ".csv", "text/rtf": ".rtf", "application/rtf": ".rtf",
    "application/pdf": ".pdf", "application/msword": ".doc", "application/vnd.ms-excel": ".xls",
    "application/vnd.ms-powerpoint": ".ppt", "application/json": ".json", "text/xml": ".xml", "application/xml": ".xml",
    "image/pjpeg": ".jpg", "image/jpg": ".jpg",
    **{mime_type: suffix for suffix, mime_type in reversed(MIME_TYPES.items())}}
_REPORT_NAME_BY_TYPE = {
    "message/delivery-status": "Delivery status", "text/rfc822-headers": "Message headers",
    "message/disposition-notification": "Read receipt", "message/feedback-report": "Complaint"}
_SIGNATURE_TYPES = {"application/pkcs7-signature", "application/x-pkcs7-signature", "application/pgp-signature"}
_SMIME_TYPES = {"application/pkcs7-mime", "application/x-pkcs7-mime"}  # a signed or encrypted message
_WINMAIL_TYPES = {"application/ms-tnef", "application/vnd.ms-tnef"}
_BODY_TYPES = {"text/plain", "text/html", "text/enriched"}
_PAGE_TYPES = {"text/html", "application/xhtml+xml"}
_PICTURE_SIGNATURES = ((b"\x89PNG", ".png"), (b"\xff\xd8\xff", ".jpg"), (b"GIF8", ".gif"), (b"BM", ".bmp"))
_BER_OCTET_STRING = 0x04
_SIGNED_DATA_TYPE = b"\x2a\x86\x48\x86\xf7\x0d\x01\x07\x02"  # 1.2.840.113549.1.7.2

ENCRYPTED_MESSAGE = (
    "This message is encrypted. Open it in the mail program that has the key and save the text from there.")
_SIGNATURE_NOTE = "This message has a digital signature; it was not checked."


class AttachedFile:
    """An attachment or a part of a web archive.

    ``data`` is bytes, a MailMessage, or None when the content is not here. ``used`` is False until the page shows the
    file, then True, or for a picture the name under which it was saved.
    """

    def __init__(self, name, mime_type, data, content_id="", location=""):
        self.name = " ".join(CONTROL_CHARACTERS.sub("", name or "").split())[:200]
        self.mime_type, self.data, self.used, self.charset = mime_type.lower(), data, False, ""
        self.content_id, self.location = content_id.strip().strip("<>"), "".join(location.split())

    @property
    def suffix(self):
        match = re.search(r"\.[A-Za-z0-9]{1,5}$", self.name)
        return match[0].lower() if match else ""


class MailMessage:
    """What a reader of the message sees.

    ``fields`` holds (label, value) of the header lines, ``files`` each AttachedFile, and ``notes`` texts for the user.
    ``bodies`` holds ("html" or "text", text), ("block", finished HTML), ("picture", AttachedFile) and
    ("rtf", (RTF, the same as text)).
    """

    def __init__(self):
        self.subject, self.fields, self.bodies, self.files, self.notes = "", [], [], [], []

    def add_field(self, label, value):
        value = " ".join(CONTROL_CHARACTERS.sub("", value or "").split())
        if value:
            self.fields.append((label, value))


def mail_to_html(source, folder, options):
    """Write the page of a file; see router._find_rewriter for what it returns."""
    data = source.read_bytes()
    writer = _PageWriter(folder, options)
    try:
        if data.startswith(OLE_SIGNATURE):
            from .outlook_reader import read_outlook_message
            page = writer.write_mail(read_outlook_message(data, options))
        else:
            page = _write_mime_page(data, writer)
    except UnsupportedSource:
        raise
    except (ValueError, RecursionError) as exc:  # binary data, or parts nested without end
        raise UnsupportedSource(DAMAGED_MESSAGE) from exc
    path = folder / "document.html"
    path.write_text(CONTROL_CHARACTERS.sub("", page), encoding="utf-8", newline="\n")  # not \r\n: <pre> shows it
    return path, list(dict.fromkeys(writer.warnings)), writer.markdown_by_token


# Internet messages ----------------------------------------------------------------------------------------------------


def _write_mime_page(data, writer):
    """The page of an .eml or .mht file, which have the same format."""
    if data[:2] in {b"\xff\xfe", b"\xfe\xff"}:
        data = data.decode("utf-16", "replace").encode()
    message = message_from_bytes(data.removeprefix(b"\xef\xbb\xbf").lstrip())
    sender = decoded_header(message, "From")
    is_saved_by_browser = re.match(r"[\"'<\s]*saved by\b", sender, re.I)
    names_nobody = not sender and not message["To"]
    if is_saved_by_browser or names_nobody and message.get_content_type() in {"text/html", "multipart/related"}:
        return writer.write_archive(message)
    if not message.keys():
        decode_text(data, "auto")  # refuses binary data
    return writer.write_mail(read_mime_message(message))


def message_from_bytes(data):
    """Like the function of the email package, which needs four more bytes of memory for each byte of the message."""
    parser = BytesFeedParser()
    for start in range(0, len(data), 0x10000):
        parser.feed(data[start:start + 0x10000])
    return parser.close()


def raw_headers(message, name):
    return [str(value) for key, value in message.raw_items() if key.lower() == name.lower()]


def decoded_header(message, name):
    """A header as people read it, however it is encoded; "" when it is missing."""
    return decode_header(next(iter(raw_headers(message, name)), ""), message.get_param("charset", ""))


def _unfold_header(raw, charset=""):
    """A header in one line. Bytes that are not ASCII break the rules; the character set of the body may fit."""
    value = re.sub(r"[\r\n]+", "", raw)
    if value.isascii():
        return value
    return decode_mail_text(value.encode("utf-8", "surrogateescape"), charset if isinstance(charset, str) else "")[0]


def decode_header(raw, charset=""):
    value = _unfold_header(raw, charset)
    return " ".join(CONTROL_CHARACTERS.sub("", _ENCODED_WORDS_PATTERN.sub(_decode_encoded_words, value)).split())


def _decode_encoded_words(match):
    """RFC 2047 words in a row; a character may be split between two of them."""
    runs = []  # [character set, bytes] of neighbours with the same character set
    for charset, coding, text in _ENCODED_WORD_PATTERN.findall(match[0]):
        charset = charset.partition("*")[0].lower()
        data = text.encode("utf-8")
        if coding in "bB":
            data = decode_base64(data)
        else:
            data = binascii.a2b_qp(data.replace(b"\n", b""), header=True)
        if runs and runs[-1][0] == charset:
            runs[-1][1] += data
        else:
            runs.append([charset, data])
    return "".join(decode_mail_text(data, charset)[0] for charset, data in runs)


def decode_mail_text(data, charset, html=False):
    """(text, note for the user or None) of bytes in the character set that a mail names.

    When that is missing or wrong, the bytes show which one it is; ``html`` may also name it itself.
    """
    label = (charset or "").strip("\"' ").lower()
    if label in {"utf-7", "unicode-1-1-utf-7"}:
        return data.decode("utf-7", "replace"), None
    if label.startswith(("utf-16", "utf-32")):
        with suppress(LookupError):
            return data.decode(label, "replace"), None
    declared = declared_encoding(label.encode("ascii", "ignore"), _CHARSET_NAME_PATTERN)
    if not declared and html:
        declared = declared_encoding(data, META_CHARSET_PATTERN)
    if not label and b"\x1b$" in data:  # Japanese in seven bits
        declared = "iso2022_jp_2"
    try:
        return decode_text(data, "auto", declared or None)
    except ValueError:
        return data.decode("latin-1"), None


def decode_base64(data):
    try:
        return binascii.a2b_base64(data)
    except binascii.Error:  # cut off, or without its padding
        data = re.sub(rb"[^A-Za-z0-9+/]", b"", data)
        data = data[:-1] if len(data) % 4 == 1 else data
        return binascii.a2b_base64(data + b"=" * (-len(data) % 4))


def _decode_payload(part):
    """The bytes of a part without its transfer encoding."""
    payload = part.get_payload()
    if not isinstance(payload, str):
        return b""
    if str(part.get("Content-Transfer-Encoding", "")).strip().lower().startswith("base64"):
        return decode_base64(payload.encode("ascii", "replace"))
    return part.get_payload(decode=True) or b""


def _header_parameter(part, name, header_name="content-type"):
    """A parameter of a header: plain, RFC 2231 or, against the rules but often, RFC 2047."""
    try:
        unfolded = Message()
        unfolded[header_name] = _unfold_header(next(iter(raw_headers(part, header_name)), ""))
        value = unfolded.get_param(name, "", header_name)
    except (ValueError, LookupError, TypeError):
        return ""
    if isinstance(value, tuple):
        charset, _, text = value
        return decode_mail_text(text.encode("latin-1", "replace"), charset or "utf-8")[0]
    return decode_header(value) if value else ""


def _is_attachment(part):
    """Whether the sender wants the part to be listed, not shown in the text."""
    return str(part.get("Content-Disposition", "")).strip().lower().startswith("attachment")


def _build_attached_file(part):
    mime_type = part.get_content_type()
    path = _header_parameter(part, "filename", "content-disposition") or _header_parameter(part, "name")
    item = AttachedFile(re.split(r"[\\/]", path)[-1], mime_type, _decode_payload(part),
                        decoded_header(part, "Content-ID"), decoded_header(part, "Content-Location"))
    item.charset, item.name = _header_parameter(part, "charset"), item.name or _REPORT_NAME_BY_TYPE.get(mime_type, "")
    return item


def read_mime_message(message, depth=0):
    """The MailMessage for a message of the email package; ``depth`` counts the messages around it."""
    mail = MailMessage()
    charset = next((part.get_param("charset") for part in message.walk() if part.get_param("charset")), "")
    mail.subject = decode_header(next(iter(raw_headers(message, "Subject")), ""), charset)
    for label in _SHOWN_HEADERS:
        if _is_needless_header(message, label):
            continue
        values = [decode_header(value, charset) for value in raw_headers(message, label)]
        if label == "Date":
            mail.add_field(label, values[0] if values else "")
        else:
            mail.add_field(label, without_needless_quotes(", ".join(filter(None, values))))
    _read_part(message, mail, depth)
    if any(type(defect).__name__ == "CloseBoundaryNotFoundDefect" for defect in message.defects):
        mail.notes.append("This message breaks off before its end; its last part may be incomplete.")
    return mail


def _is_needless_header(message, label):
    """Whether a header tells nothing new: a sender who is the author or a mailing list, or a normal importance."""
    value = decoded_header(message, label)
    if label in {"Sender", "Reply-To"} and not people_except_sender(value, decoded_header(message, "From")):
        return True
    if label == "Sender" and is_sent_by_mailing_list(message, value):
        return True
    return label in {"Importance", "Sensitivity"} and value.lower() == "normal"


def is_sent_by_mailing_list(message, sender):
    """Whether the program of a mailing list names itself as the sender."""
    return bool(_MAILING_LIST_SENDER_PATTERN.search(sender)) or any(
        name.lower() in _MAILING_LIST_HEADERS for name in message.keys())


def _email_addresses(value):
    return {word.strip('<>,;"').lower() for word in value.split() if "@" in word}


def people_except_sender(value, sender):
    """The value, or "" when it names nobody but the sender."""
    addresses = _email_addresses(value)
    if addresses:
        names_only_sender = addresses <= _email_addresses(sender)
    else:
        names_only_sender = value.lower() in sender.lower()
    return "" if value == sender or names_only_sender else value


def without_needless_quotes(value):
    """Names without the quotes that only separate them: "Rina" <rina@example.org>."""
    value = re.sub(r"(?i)\s?</o=[^<>]{0,300}>", "", value)  # an address only the sender's own Exchange server knows
    value = re.sub(r"(?:^|(?<=, ))<([^<>\s]+@[^<>\s]+)>", r"\1", value)
    return re.sub(r'"((?:[^"\\,;]|\\.){0,300})"(?=\s{0,9}<)', lambda match: re.sub(r"\\(.)", r"\1", match[1]), value)


def _rate_alternative(part):
    """What a part of multipart/alternative can offer at best: 2 for HTML, 1 for text, 0 for nothing to show."""
    if part.is_multipart() and part.get_content_maintype() == "multipart":
        return max(map(_rate_alternative, part.get_payload()), default=0)
    mime_type = part.get_content_type()
    if mime_type == "text/html":
        page = _decode_payload(part)
        has_picture = re.search(rb"<img\b", page, re.I)
        has_content = has_picture or re.sub(
            rb"(?s)<(style|title|script)\b.*?</\1>|<[^>]*>|&nbsp;|\s", b"", page)
        return 2 if has_content else 0
    return 1 if mime_type in {"text/plain", "text/enriched"} and _decode_payload(part).strip() else 0


def _read_part(part, mail, depth):
    """Add what a part holds to the message: its text to the bodies, anything else to the files."""
    mime_type = part.get_content_type().replace("message/global-", "message/")
    children = part.get_payload() if part.is_multipart() else []
    if mime_type in {"message/rfc822", "message/global"}:
        _add_attached_message(part, mail, depth)
    elif mime_type in _REPORT_NAME_BY_TYPE and children:
        _add_report(part, mime_type, children, mail)
    elif mime_type == "message/external-body":
        _add_external_file(part, mime_type, mail)
    elif mime_type == "multipart/encrypted":
        _add_encrypted_body(mail)
    elif mime_type == "multipart/alternative" and children:
        _read_best_alternative(children, mail, depth)
    elif mime_type.startswith("message/") and children and children[0].keys():
        _add_attached_message(part, mail, depth)
    elif children:
        for child in children:
            _read_part(child, mail, depth)
    else:
        _read_single_part(part, mime_type, mail)


def _add_report(part, mime_type, blocks, mail):
    """List the report of a mail server as a text file with the lines of all its blocks."""
    texts = []
    for block in blocks:
        header_lines = "".join(f"{key}: {decode_header(str(value))}\n" for key, value in block.raw_items())
        payload = block.get_payload()
        texts.append(header_lines + (payload if isinstance(payload, str) else ""))
    name = _build_attached_file(part).name or _REPORT_NAME_BY_TYPE[mime_type]
    mail.files.append(AttachedFile(name, mime_type, "\n".join(texts).encode("utf-8", "replace")))


def _add_external_file(part, mime_type, mail):
    """List a file that the message only points to, with its place unless that is a path on a computer."""
    name, site, folder = (_header_parameter(part, parameter) for parameter in ("name", "site", "directory"))
    place = "".join(_header_parameter(part, "url").split())
    if not place and site:
        place = "/".join(filter(None, (site, folder.strip("/"), name)))
    local_file_name = linked_file_name(place)
    name = description_without_path(name) or local_file_name or "File kept elsewhere"
    if place and not local_file_name and url_scheme(place) != "file":
        name += f" ({place})"
    mail.files.append(AttachedFile(name, mime_type, None))


def _add_encrypted_body(mail):
    mail.bodies.append(("block", f"<p>[{ENCRYPTED_MESSAGE}]</p>"))
    mail.notes.append(ENCRYPTED_MESSAGE)


def _read_best_alternative(parts, mail, depth):
    """Of parts with the same content in several formats, read the best; the last is the one the sender prefers."""
    _, best_index = max((_rate_alternative(part), index) for index, part in enumerate(parts))
    for index, part in enumerate(parts):
        has_other_content = (part.get_content_type() == "text/calendar"
                             or part.get_content_maintype() not in {"text", "multipart"})
        if index == best_index or has_other_content:
            _read_part(part, mail, depth)
        elif part.is_multipart():  # its text repeats that of the best one, but not the files between the text
            for child in part.walk():
                if _is_attachment(child) and not child.is_multipart():
                    _read_single_part(child, child.get_content_type(), mail)


def _add_attached_message(part, mail, depth):
    parts = part.get_payload() if part.is_multipart() else []
    message = parts[0] if parts else message_from_bytes(_decode_payload(part))
    if not message.keys() and not message.is_multipart():  # encoded against the rules
        message = message_from_bytes(decode_base64(message.get_payload().encode("ascii", "replace")))
    name = _build_attached_file(part).name
    if depth >= MAX_NESTED_MESSAGES:
        mail.files.append(AttachedFile(name or "Message", "message/rfc822", None))
        mail.notes.append(f"Messages nested more than {MAX_NESTED_MESSAGES} deep are not converted.")
        return
    attached_mail = read_mime_message(message, depth + 1)
    mail.files.append(AttachedFile(name or attached_mail.subject or "Message", "message/rfc822", attached_mail))


def _read_single_part(part, mime_type, mail):
    """Add a part that has no parts of its own."""
    item, is_attachment = _build_attached_file(part), _is_attachment(part)
    if mime_type in _SIGNATURE_TYPES:
        mail.notes.append(_SIGNATURE_NOTE)
        return
    if mime_type in _SMIME_TYPES:
        _read_smime_part(item.data, mail)
        return
    if mime_type in _WINMAIL_TYPES or item.name.lower() == "winmail.dat":
        if _add_winmail_dat(item.data, mail):
            return
    can_be_body = not is_attachment and (not item.name or not mail.bodies)  # a named text after the first is a file
    is_unknown_text = (part.get_content_maintype() in {"text", "multipart"} and not item.name
                       and mime_type not in EXTENSION_BY_MIME_TYPE)
    if mime_type == "text/calendar" and not is_attachment:
        mail.bodies.append(("block", _calendar_to_html(decode_mail_text(item.data, item.charset)[0])))
    elif can_be_body and (mime_type in _BODY_TYPES or is_unknown_text):
        _add_body_text(part, mime_type, item, mail)
    elif item.data or item.name:
        item.name = item.name or description_without_path(decoded_header(part, "Content-Description"))[:200]
        mail.files.append(item)
        if item.mime_type.startswith("image/") and not is_attachment:
            mail.bodies.append(("picture", item))


def _read_smime_part(data, mail):
    """Read the message inside a signature, or note that it is encrypted."""
    signed_message = extract_signed_content(data)
    if signed_message is None:
        _add_encrypted_body(mail)
    else:
        mail.notes.append(_SIGNATURE_NOTE)
        _read_part(message_from_bytes(signed_message), mail, 0)


def _add_winmail_dat(data, mail):
    """Add what Outlook packed into a winmail.dat; returns False when that is damaged."""
    from .outlook_reader import read_winmail_dat
    packed_mail = read_winmail_dat(data)
    if packed_mail is None:
        return False
    if not mail.bodies:  # else its text repeats that of the message
        mail.bodies += packed_mail.bodies
    mail.fields += [(label, value) for label, value in packed_mail.fields
                    if label in {"Start", "End", "Due", "Place", "Repeats"}]
    mail.files += packed_mail.files
    return True


def _add_body_text(part, mime_type, item, mail):
    text, note = decode_mail_text(item.data, item.charset, mime_type == "text/html")
    if note:
        mail.notes.append(note)
    if mime_type == "text/enriched":  # RFC 1896: its formats are tags, and "<<" stands for "<"
        text = re.sub(r"(?is)<param>.{0,500}?</param>", "", text)
        text = re.sub(r"<(?!<)/?[A-Za-z-]{1,60}>", "", text).replace("<<", "<")
    if mime_type == "text/plain" and _header_parameter(part, "format").lower() == "flowed":
        text = _join_flowed_lines(text, _header_parameter(part, "delsp").lower() == "yes")
    if "-----BEGIN PGP MESSAGE-----" in text:
        mail.notes.append(ENCRYPTED_MESSAGE)
    if text.strip():
        mail.bodies.append(("html" if mime_type == "text/html" else "text", text))


def extract_signed_content(data):
    """The message inside an S/MIME signature (CMS SignedData), None when it is encrypted or damaged."""
    try:
        (_, start, end), = list(_read_ber_values(data, 0, len(data)))[:1]
        (_, type_start, type_end), (_, start, end) = list(_read_ber_values(data, start, end))[:2]
        if data[type_start:type_end] != _SIGNED_DATA_TYPE:
            return None
        (_, start, end), = list(_read_ber_values(data, start, end))[:1]
        # Version, digest algorithms, then the content: its type and its data.
        _, start, end = list(_read_ber_values(data, start, end))[2]
        _, start, end = list(_read_ber_values(data, start, end))[1]
        return b"".join(_join_octets(data, *value) for value in _read_ber_values(data, start, end))
    except (IndexError, ValueError, RecursionError):
        return None


def _read_ber_values(data, start, end, level=0):
    """(tag, start, end) of each value between two offsets, in the encoding rules of ASN.1 (BER)."""
    while start < end and level < _MAX_NESTED_BER_VALUES:
        tag, size, start = data[start], data[start + 1], start + 2
        if size == 0x80:  # not known beforehand: two zeros end the value
            inner_values = list(_read_ber_values(data, start, end, level + 1))
            value_end = inner_values[-1][2] if inner_values else start
            yield tag, start, value_end
            start = value_end + 2
            continue
        if size > 0x80:  # the number of bytes that hold the size
            byte_count = size & 0x7F
            start, size = start + byte_count, int.from_bytes(data[start:start + byte_count])
        if tag == 0:
            return
        value_end = min(start + size, end)
        yield tag, start, value_end
        start = value_end


def _join_octets(data, tag, start, end):
    """The bytes of an octet string, which may be split into several."""
    if tag == _BER_OCTET_STRING:
        return data[start:end]
    return b"".join(_join_octets(data, *value) for value in _read_ber_values(data, start, end))


# Plain text -----------------------------------------------------------------------------------------------------------


_SIGNATURE_MARK = "-- "  # the line above the signature of the sender


def _join_flowed_lines(text, delete_space):
    """Join the lines a mail program wrapped (RFC 3676, format=flowed): those that go on end with a space.

    With ``delete_space`` (DelSp=yes) that space is not part of the text.
    """
    output, unfinished_depth = [], None  # the quote depth of a line that goes on
    for line in text.replace("\r\n", "\n").split("\n"):
        quote_marks = re.match(">*", line)[0]
        depth = len(quote_marks)
        line = line[depth:].removeprefix(" ")
        goes_on = line.endswith(" ") and line != _SIGNATURE_MARK
        if delete_space and goes_on:
            line = line[:-1]
        if unfinished_depth == depth and line != _SIGNATURE_MARK:
            output[-1] += line
        else:
            output.append(f"{quote_marks} {line}" if quote_marks else line)
        unfinished_depth = depth if goes_on else None
    return "\n".join(output)


_SIGNS_AFTER_ADDRESS = ".,;:!?'*_"
_OPENING_BRACKETS = {")": "(", "]": "[", "}": "{"}


def _escape_with_links(text):
    """Escaped text whose bare web addresses are links."""
    output, position = [], 0
    for match in _WEB_ADDRESS_PATTERN.finditer(text):
        address_in_brackets, bare_address = match.groups()
        if address_in_brackets:
            address, end = address_in_brackets, match.end()
        else:
            address = _trim_address(bare_address)
            end = match.start() + len(address)
        output += [escape(text[position:match.start()]), f'<a href="{escape(address)}">{escape(address)}</a>']
        position = end
    return "".join(output) + escape(text[position:])


def _trim_address(address):
    """A web address without the signs of the sentence around it."""
    address = address.rstrip(_SIGNS_AFTER_ADDRESS)
    while address[-1:] in _OPENING_BRACKETS and len(address) < 3000:
        bracket = address[-1]
        if address.count(_OPENING_BRACKETS[bracket]) >= address.count(bracket):
            break  # the bracket belongs to the address
        address = address[:-1].rstrip(_SIGNS_AFTER_ADDRESS)
    return address


def text_to_html(text):
    """Plain text as paragraphs, quotes and, where columns matter, preformatted blocks."""
    lines = text.replace("\r\n", "\n").replace("\r", "\n").replace("\f", "\n\n").split("\n")
    wrap_width = editor_wrap_width([line.rstrip() for line in lines if line.strip()])
    output, open_depth = [], 0
    for depth, quoted_lines in _split_by_quote_depth(lines):
        output.append("</blockquote>" * (open_depth - depth) + "<blockquote>" * (depth - open_depth))
        output.append(_lines_to_html(quoted_lines, wrap_width))
        open_depth = depth
    return "".join(output) + "</blockquote>" * open_depth


def _split_by_quote_depth(lines):
    """[(number of ">" in front, neighbouring lines without them)]"""
    parts = []
    for line in lines:
        quote_marks = re.match(r"(?:> ?)*", line)[0]
        depth = min(quote_marks.count(">"), 20)
        if not parts or parts[-1][0] != depth:
            parts.append((depth, []))
        parts[-1][1].append(line[len(quote_marks):].rstrip())
    return parts


def _lines_to_html(lines, wrap_width):
    """Tables and preformatted blocks, with paragraphs between them."""
    output, start = [], 0
    for first, end, kind in find_layout_blocks(lines) + [(len(lines), len(lines), "")]:
        output.append(_paragraphs_to_html(lines[start:first], wrap_width))
        if kind == "table":
            output.append("<table>")
            for line in lines[first:end]:
                cells = (f"<td>{_escape_with_links(remove_quotes(cell))}</td>" for cell in line.split("\t"))
                output.append(f"<tr>{''.join(cells)}</tr>")
            output.append("</table>")
        elif kind:
            output.append(_preformatted_html(lines[first:end]))
        start = end
    return "".join(output)


def _preformatted_html(lines):
    text = "\n".join(lines)
    return f"<pre>\n{escape(text)}</pre>"


def _paragraphs_to_html(lines, wrap_width):
    """Paragraphs, which empty lines separate; one that is indented and looks like code stays as it is."""
    output, paragraph = [], []
    for line in lines + [""]:
        if line:
            paragraph.append(line)
        elif paragraph:
            if all(line[:1] in " \t" for line in paragraph) and is_code_block(paragraph):
                output.append(_preformatted_html(paragraph))
            else:
                output.append(_paragraph_to_html(paragraph, wrap_width))
            paragraph = []
    return "".join(output)


def _paragraph_to_html(lines, wrap_width):
    """The author's line breaks stay; those a mail program made to wrap long lines become spaces."""
    lines = join_paragraph_lines(lines, wrap_width)
    output = []
    for line, next_line in zip(lines, [*lines[1:], None]):
        output.append(_escape_with_links(line.strip()))
        if next_line is not None:
            output.append(_line_separator(line, next_line))
    return f"<p>{''.join(output)}</p>"


def _line_separator(line, next_line):
    """What the page has between two lines; join_paragraph_lines puts an empty one where a new paragraph begins."""
    if not line:
        return ""
    if not next_line:
        return "</p><p>"
    first_and_last_sign = line.strip()[:1] + line.strip()[-1:]
    is_drawn_line = HORIZONTAL_RULE_PATTERN.match(line) or _OWN_LINE_PATTERN.match(first_and_last_sign)
    has_author_break = line.endswith("  ") or is_drawn_line or _OWN_LINE_PATTERN.match(next_line.strip())
    return "<br>" if has_author_break else " "


def fields_to_html(fields):
    """The (label, value) pairs as lines of one paragraph."""
    if not fields:
        return ""
    lines = [f"<strong>{escape(label)}:</strong> {_escape_with_links(value)}" for label, value in fields]
    return f"<p>{'<br>'.join(lines)}</p>"


# Calendar (iCalendar, RFC 5545) ---------------------------------------------------------------------------------------

_EVENT_FIELDS = (
    ("Event", "SUMMARY"), ("Start", "DTSTART"), ("End", "DTEND"), ("Duration", "DURATION"), ("Due", "DUE"),
    ("Repeats", "RRULE"), ("Also on", "RDATE"), ("Except", "EXDATE"), ("Changed date", "RECURRENCE-ID"),
    ("Link", "URL"), ("Conference", "CONFERENCE"), ("Place", "LOCATION"), ("Resources", "RESOURCES"),
    ("Organizer", "ORGANIZER"), ("Contact", "CONTACT"), ("Attendees", "ATTENDEE"), ("Status", "STATUS"),
    ("Completed", "COMPLETED"), ("Categories", "CATEGORIES"), ("Attached", "ATTACH"), ("Comment", "COMMENT"))


def _calendar_to_html(text):
    """What an invitation says: title, time, place, organizer, people and description of each event."""
    events = _read_calendar_events(text)
    blocks = [_event_to_html(event) for event in events[:MAX_LISTED_ITEMS]]
    if len(events) > MAX_LISTED_ITEMS:
        blocks.append(f"<p>[{len(events) - MAX_LISTED_ITEMS} more events]</p>")
    return "".join(blocks)


def _read_calendar_events(text):
    """[{name of a property: its values as the page shows them}]"""
    events, event, inner_depth = [], None, 0  # inner parts of an event, such as an alarm, are passed over
    unfolded_text = re.sub(r"\r?\n[ \t]", "", text)
    for line in unfolded_text.splitlines():
        match = _CALENDAR_LINE_PATTERN.match(line)
        if match is None:
            continue
        name, parameters, value = match[1].upper(), match[2], match[3].strip()
        if name == "BEGIN" and value.upper() in {"VEVENT", "VTODO", "VJOURNAL"}:
            event, inner_depth = {}, 0
        elif event is None:
            continue
        elif name == "BEGIN":
            inner_depth += 1
        elif name == "END" and inner_depth:
            inner_depth -= 1
        elif name == "END":
            events.append(event)
            event = None
        elif not inner_depth and value and len(event.setdefault(name, [])) < MAX_LISTED_ITEMS:
            event[name].append(_format_calendar_value(name, parameters, value))
    return events


def _format_calendar_value(name, parameters, value):
    """The value of a property as people read it; ``parameters`` is the text between its name and the colon."""
    time_zone = re.search(r';TZID="?([^";:]*)', parameters, re.I)
    if name in {"EXDATE", "RDATE"}:
        return ", ".join(_format_calendar_time(day, time_zone) for day in value.split(",")[:MAX_LISTED_ITEMS])
    if name.startswith("DT") or name in {"DUE", "COMPLETED", "RECURRENCE-ID"}:
        return _format_calendar_time(value, time_zone)
    if name in {"ORGANIZER", "ATTENDEE"}:
        return _format_calendar_person(parameters, value)
    if name == "ATTACH":
        if url_scheme(value) in {"http", "https"}:
            return value
        file_name = re.search(r';(?:X-)?FILENAME=(?:"([^"]*)"|([^;:]*))', parameters, re.I)
        file_name = file_name and (file_name[1] or file_name[2]) or ""
        return description_without_path(file_name) or linked_file_name(value) or "file"
    if name == "RRULE":
        return value
    return re.sub(r"\\(.)", lambda match: "\n" if match[1] in "nN" else match[1], value)


def _format_calendar_person(parameters, value):
    """Name, address and answer of somebody who is invited."""
    name = re.search(r';CN=(?:"([^"]*)"|([^;:]*))', parameters, re.I)
    name = name and (name[1] or name[2])
    address = re.sub("(?i)^mailto:", "", value)
    person = f"{name} <{address}>" if name and name != address else address
    value_by_parameter = dict(re.findall(r';([^=;]+)="?([^";]*)', parameters.upper()))
    answer = value_by_parameter.get("PARTSTAT", "NEEDS-ACTION")
    return person if answer == "NEEDS-ACTION" else f"{person} ({answer.lower()})"


def _format_calendar_time(value, time_zone):
    """A date or time such as 20240131T090000Z; ``time_zone`` is the match with its name, or None."""
    match = re.fullmatch(r"(\d{4})(\d\d)(\d\d)(?:T(\d\d)(\d\d)(\d\d)?(Z?))?", value)
    if match is None:
        return value
    year, month, day, hour, minute, second, utc = match.groups()
    text = f"{year}-{month}-{day}"
    if hour:
        text += f" {hour}:{minute}"
        if second and second != "00":
            text += f":{second}"
    if utc:
        return text + " UTC"
    return f"{text} ({time_zone[1]})" if time_zone and hour else text


def _event_to_html(event):
    fields = [(label, ", ".join(event[name])) for label, name in _EVENT_FIELDS if name in event]
    descriptions = event.get("DESCRIPTION") or [
        BrowserLikeSoup(page, "html.parser").get_text("\n") for page in event.get("X-ALT-DESC", [])]
    return fields_to_html(fields) + "".join(map(text_to_html, descriptions))


# The page -------------------------------------------------------------------------------------------------------------


class _ConditionalMarkup(PreformattedString):
    """Word's <![if !supportLists]>, which Beautiful Soup would write as <?if ...?>."""
    PREFIX, SUFFIX = "<![", "]>"


def _is_pixel_or_spacer(node):
    """Whether a picture or frame is too small to be seen: it counts readers, or keeps a distance."""
    sizes = [re.match(r"\s*(\d+)", str(node.get(name, ""))) for name in ("width", "height")]
    has_tiny_style = re.search(r"(?:^|[;\s])(?:max-)?(?:width|height)\s*:\s*[01](?:px|pt)?\s*(?:;|!|$)",
                               str(node.get("style", "")), re.I)
    return bool(has_tiny_style) or any(size and int(size[1][:9]) <= 2 for size in sizes)


class _PageWriter:
    """Write messages as HTML blocks, save the pictures they show, and convert what is attached."""

    def __init__(self, folder, options):
        self.folder, self.options = folder, options
        self.markdown_by_token = {}  # finished Markdown that the router puts in the place of its token
        self.warnings = []
        self.head_html = ""  # styles and properties of all pages
        self.converted_count = self.converted_length = 0  # attachments, and characters of their Markdown
        self.picture_count = 0  # also of the folders for the pictures of RTF bodies
        self.framed_page_ids = set()  # the pages of an archive that a frame asks for, shown or not

    def write_mail(self, mail):
        """The whole page of a message."""
        body = self.write_message(mail, 1)
        has_content = re.sub(r"<(?!img)[^>]*>|\s", "", CONTROL_CHARACTERS.sub("", body))
        if not has_content:
            raise UnsupportedSource(DAMAGED_MESSAGE)
        return f"<html><head>{self.head_html}</head><body>{body}</body></html>"

    def write_message(self, mail, level):
        """Subject, header lines, body and attachments; ``level`` is that of the subject."""
        self.warnings += mail.notes
        subject = f"<h{level}>{escape(mail.subject)}</h{level}>" if mail.subject else ""
        blocks = [subject, fields_to_html(mail.fields), *self.write_bodies(mail)]
        files = [item for item in mail.files if not item.used]  # the bodies have marked those that they show
        if files:
            blocks += self.write_attachments(files, level)
        return "".join(blocks)

    def write_bodies(self, mail):
        # The HTML comes first: it claims the pictures that it shows.
        html_blocks = [self.convert_html_body(content, mail.files) for kind, content in mail.bodies if kind == "html"]
        blocks = []
        for kind, content in mail.bodies:
            if kind == "html":
                blocks.append(html_blocks.pop(0))
            elif kind == "text":
                blocks.append(text_to_html(content))
            elif kind == "rtf":
                blocks.append(self.convert_rtf_body(*content))
            elif kind == "block":
                blocks.append(content)
            elif not content.used:  # a picture between two texts; one that cannot be shown is listed as an attachment
                blocks.append(self.write_picture(content, content.name))
        return blocks

    def write_attachments(self, files, level):
        """The list of the attachments, then the content of each; ``level`` is that of the subject."""
        list_level, file_level = min(level + 1, 6), min(level + 2, 6)
        blocks = [f"<h{list_level}>Attachments</h{list_level}><ul>"]
        blocks += [f"<li>{escape(_describe_attachment(item))}</li>" for item in files[:MAX_LISTED_ITEMS]]
        if len(files) > MAX_LISTED_ITEMS:
            blocks.append(f"<li>[{len(files) - MAX_LISTED_ITEMS} more attachments]</li>")
        blocks.append("</ul>")
        for item in files[:MAX_LISTED_ITEMS]:
            is_message = isinstance(item.data, MailMessage)
            if is_message:
                content = self.write_message(item.data, file_level)
            else:
                content = self.convert_attachment(item, file_level)
            if content:
                has_own_heading = is_message and item.data.subject
                heading = f"<h{file_level}>{escape(item.name or 'Attachment')}</h{file_level}>"
                blocks.append(content if has_own_heading else heading + content)
        return blocks

    def convert_attachment(self, item, level):
        """The content of an attached file as a block, or "" when only its name can be shown.

        ``level`` is that of the heading with its name.
        """
        if not item.data:
            return ""
        if item.mime_type == "text/calendar" or item.suffix == ".ics":
            return _calendar_to_html(decode_mail_text(item.data, item.charset)[0])
        if item.mime_type in _REPORT_NAME_BY_TYPE:
            return text_to_html(decode_mail_text(item.data, item.charset)[0])
        name, suffix = item.name or "Attachment", item.suffix
        if suffix not in SUPPORTED_FORMATS and suffix not in MIME_TYPES:
            suffix = EXTENSION_BY_MIME_TYPE.get(item.mime_type, "")
            if not suffix or item.suffix and suffix != ".txt":  # an unknown ending outweighs the type, except for text
                return ""
            name += suffix
        # A message inside a message may hold fewer of them.
        max_count = MAX_CONVERTED_ATTACHMENTS // 10 ** embedded_files.nesting_depth
        if self.converted_count >= max_count or self.converted_length > self.options.max_output_bytes // 2:
            self.warnings.append("This message has too many or too large attachments: the last ones are only named.")
            return ""
        self.converted_count += 1
        progress.report(self.converted_count, self.converted_count + 1)
        markdown, warnings = convert_embedded_file(item.data, name, self.options)
        if not markdown:
            picture = self.write_picture(item, name) if suffix in MIME_TYPES else ""
            if not picture:
                self.warnings += warnings
            return picture
        self.warnings += warnings
        self.converted_length += len(markdown)
        token = new_placeholder_block()
        self.markdown_by_token[token] = lower_headings(markdown, level)
        return f"<div>{token}</div>"

    def write_picture(self, item, label):
        """A paragraph with the picture, or "" when it cannot be shown."""
        if not self.save_picture(item):
            return ""
        return f'<p><img src="{item.used}" alt="{escape(label or "Image")}"></p>'

    def save_picture(self, item):
        """Store a picture under a name of ours, which is also returned; "" when it is none that can be shown."""
        if item.used:
            return item.used
        data = item.data if isinstance(item.data, bytes) else b""
        suffix = next((suffix for signature, suffix in _PICTURE_SIGNATURES if data.startswith(signature)), "")
        if data[:4] == b"RIFF" and data[8:12] == b"WEBP":
            suffix = ".webp"
        elif not suffix and b"<svg" in data[:4096]:
            suffix = ".svg"
        elif not suffix:
            data, suffix = convert_to_png(data), ".png"
        if not data:
            return ""
        self.picture_count += 1
        item.used = f"image{self.picture_count}{suffix}"
        (self.folder / item.used).write_bytes(data)
        return item.used

    def convert_rtf_body(self, data, text):
        """An RTF body through the reader of .rtf files, in a folder of its own for its pictures."""
        self.picture_count += 1
        folder = self.folder / f"body{self.picture_count}"
        folder.mkdir()
        try:
            from .rtf_reader import write_rtf_page
            path, notes, markdown_by_token = write_rtf_page(data, folder, self.options)
            soup = BrowserLikeSoup(path.read_text("utf-8-sig"), "html.parser")
        except Exception:  # most messages hold the same words as plain text
            self.warnings.append("The formatted text of this message could not be read"
                                 + ("; its plain text is shown." if text.strip() else "."))
            return text_to_html(text)
        for node in soup.find_all("img"):
            if ":" not in str(node.get("src", ":")):
                node["src"] = f"{folder.name}/{node['src']}"
        for node in soup("title"):
            node.decompose()
        self.move_styles_to_head(soup)
        self.warnings += notes
        self.markdown_by_token.update(markdown_by_token)
        return f"<div>{soup.decode()}</div>"

    def convert_html_body(self, text, files):
        """The HTML of a mail body, closed properly so that it cannot swallow what follows."""
        soup = self.parse_html(text)
        self.link_pictures(soup, files)
        self.move_styles_to_head(soup)
        for node in soup(["title", "script"]):
            node.decompose()
        return f"<div>{soup.decode()}</div>"

    def parse_html(self, text):
        soup = BrowserLikeSoup(normalize_obsolete_tags(replace_custom_entities(text)), "html.parser")
        for node in soup.find_all(string=lambda text: type(text) is Declaration):
            node.replace_with(_ConditionalMarkup(node))
        return soup

    def link_pictures(self, soup, files, archive_address=""):
        """Point pictures at the parts that hold them; a text stands for those that are not here.

        ``archive_address`` is that of the page in a web archive, where pictures on the web may stay as they are.
        """
        item_by_id = {item.content_id.lower(): item for item in files if item.content_id}
        item_by_name = {item.name.lower(): item for item in files if item.name}
        item_by_address = _index_by_address(files, archive_address)
        has_pictures_on_the_web = False
        for node in soup.find_all("img"):
            if not archive_address and _is_pixel_or_spacer(node):
                node.decompose()
                continue
            address, label = str(node.get("src") or "").strip(), str(node.get("alt") or "").strip()
            scheme = address.partition(":")[0].lower() if ":" in address[:12] else ""
            content_id = unquote(address[4:]).strip("<>").lower() if scheme == "cid" else ""
            if content_id:
                item = item_by_id.get(content_id) or item_by_name.get(content_id.partition("@")[0])
            else:
                item = _find_by_address(item_by_address, archive_address, address)
            if item is not None and self.save_picture(item):
                node["src"] = item.used
                if not archive_address:
                    node["alt"] = label or "Image"
                continue
            is_on_the_web = scheme in {"http", "https"}
            if is_on_the_web and not archive_address:
                # A viewer would fetch it and tell the sender that the mail was read.
                has_pictures_on_the_web = True
                html = escape(f"[Picture: {label}]" if label else "[Picture]")
                if not node.find_parent("a", href=True):
                    html = f'<a href="{escape(address)}">{html}</a>'
            elif is_on_the_web or scheme == "data" or not address:
                continue
            else:
                html = escape(f"[Picture not included: {label or item and item.name or 'picture'}]")
            node.replace_with(*BrowserLikeSoup(html, "html.parser").contents)
        if has_pictures_on_the_web:
            self.warnings.append("Pictures on the web are only named: they were not fetched.")

    def move_styles_to_head(self, soup):
        """Move what the clean-up of Word and Excel pages reads to the head of our page."""
        for node in soup(["style", "meta"]):
            node.extract()
            if len(self.head_html) < _MAX_HEAD_LENGTH and (node.name == "style" or node.get("name")):
                self.head_html += str(node)
        for node in soup(["html", "head", "body"]):
            node.unwrap()

    # Web archives -----------------------------------------------------------------------------------------------------

    def write_archive(self, message):
        """The page of a web archive with its pictures and frames; a workbook has one page per sheet."""
        files = [_build_attached_file(part) for part in message.walk() if not part.is_multipart()]
        pages = [item for item in files if item.mime_type in _PAGE_TYPES and item.data]
        if not pages:
            return self.write_mail(read_mime_message(message))
        start_id = _header_parameter(message, "start").strip("<>")
        root = next((item for item in pages if start_id and item.content_id == start_id), pages[0])
        base = root.location or decoded_header(message, "Content-Location") or "thismessage:/"
        item_by_address = _index_by_address(files, base)
        title, blocks = "", self.write_worksheets(root, files, item_by_address, base)
        if not blocks:
            soup = self.build_archive_page(root, files, item_by_address, base)
            title = soup.title.get_text() if soup.title else ""
            title = title if title.strip() else decoded_header(message, "Subject")
            for node in soup("title"):
                node.decompose()
            blocks.append(soup.decode())
            unread_count = sum(not item.used and id(item) not in self.framed_page_ids for item in pages)
            if unread_count:
                self.warnings.append(f"{unread_count} page(s) of this web archive that no frame shows were left out.")
        return (f"<html><head><title>{escape(title)}</title>{self.head_html}</head>"
                f"<body>{''.join(blocks)}</body></html>")

    def write_worksheets(self, root, files, item_by_address, base):
        """A heading and the page of each sheet, which Excel lists in the first page; [] when that is no workbook."""
        text = decode_mail_text(root.data, root.charset, html=True)[0]
        sheets = re.findall(r"(?is)<x:ExcelWorksheet>\s*<x:Name>([^<]*)</x:Name>(.*?)</x:ExcelWorksheet>", text)
        blocks = []
        for name, properties in sheets:
            is_hidden = "<x:Visible>SheetHidden" in properties or "<x:Visible>SheetVeryHidden" in properties
            if is_hidden and not self.options.include_hidden:
                self.warnings.append(f"Hidden worksheet skipped: {unescape(name)}")
                continue
            address = re.search(r'(?i)<x:WorksheetSource\s+HRef="([^"]*)"', properties)
            if address:
                sheet = _find_by_address(item_by_address, base, unescape(address[1]))
            else:
                sheet = root if len(sheets) == 1 else None
            if sheet is not None and not sheet.used:
                soup = self.build_archive_page(sheet, files, item_by_address, base)
                blocks.append(f"<h2>{name}</h2>{soup.decode()}")
                progress.report(len(blocks), len(sheets))
        return blocks

    def build_archive_page(self, item, files, item_by_address, base, depth=0):
        """One page of an archive, with the pages in its frames.

        No page is shown twice, so frames cannot go in circles.
        """
        item.used = True
        base = _normalize_address(base, item.location) if item.location else base
        soup = self.parse_html(decode_mail_text(item.data, item.charset, html=True)[0])
        for node in soup.find_all(["frame", "iframe"]):
            if node.decomposed:  # it stood in the <noframes> of another one
                continue
            page = self.find_frame_page(node, item_by_address, base, depth)
            if page is None:
                continue
            if page.mime_type == "text/plain":
                page.used = True
                page_soup = self.parse_html(text_to_html(decode_mail_text(page.data, page.charset)[0]))
            else:
                page_soup = self.build_archive_page(page, files, item_by_address, base, depth + 1)
            for title in page_soup("title"):
                title.decompose()
            node.name, node.attrs = "div", {}
            node.clear()
            node.extend(list(page_soup.contents))
            for text_without_frames in soup("noframes"):
                text_without_frames.decompose()
        for node in soup("frameset"):
            node.name = "div"
        self.link_pictures(soup, files, base)
        if url_scheme(base) in {"http", "https"}:
            for node in soup.find_all("a", href=True):
                if not str(node["href"]).startswith("#"):
                    node["href"] = _join_address(base, str(node["href"]))
        self.move_styles_to_head(soup)
        return soup

    def find_frame_page(self, node, item_by_address, base, depth):
        """The part that a frame shows; None when it is not here, was shown already, or is not meant to be seen."""
        page = _find_by_address(item_by_address, base, str(node.get("src") or ""))
        self.framed_page_ids.add(id(page))
        if page is None or page.mime_type not in _PAGE_TYPES | {"text/plain"}:
            if node.name == "frame" and node.get("src"):
                self.warnings.append("A frame of this page is not in the file, or it shows no page.")
            return None
        if page.used or depth > _MAX_NESTED_FRAMES:
            return None
        is_hidden = node.name == "iframe" and (
            _is_pixel_or_spacer(node) or HIDDEN_STYLE_PATTERN.search(str(node.get("style", ""))))
        return None if is_hidden else page


def _describe_attachment(item):
    """The name of an attachment with its type and size."""
    if isinstance(item.data, MailMessage):
        kind = "message"
    else:
        kind = "" if item.mime_type == "application/octet-stream" else item.mime_type
    size = _format_size(len(item.data)) if isinstance(item.data, bytes) else ""
    details = ", ".join(filter(None, (kind, size)))
    return (item.name or "Attachment") + (f" ({details})" if details else "")


def _format_size(byte_count):
    size = byte_count
    for unit in ("bytes", "KB", "MB"):
        if size < 1024 or unit == "MB":
            return f"{size:.0f} {unit}" if unit == "bytes" or size >= 10 else f"{size:.1f} {unit}"
        size /= 1024


def _join_address(base, address):
    try:
        return urljoin(base, address)
    except ValueError:  # "http://[x"
        return address


def _normalize_address(base, address):
    """A complete address in one spelling, so that two can be compared."""
    return unquote(_join_address(base, address.strip().replace("\\", "/")).partition("#")[0]).lower()


def _index_by_address(files, base):
    """{address: part}; each part is also there by its file name, for pages that were moved, and by its Content-ID."""
    item_by_address = {}
    for item in files:
        if item.location:
            file_name = item.location.replace("\\", "/").rpartition("/")[2].lower()
            item_by_address.setdefault(_normalize_address(base, item.location), item)
            item_by_address.setdefault(file_name, item)
        if item.content_id:
            item_by_address.setdefault("cid:" + item.content_id.lower(), item)
    return item_by_address


def _find_by_address(item_by_address, base, address):
    """The part with this address, or None; a file name alone is enough unless the address leads to the web."""
    if not address.strip():
        return None
    full_address = _normalize_address(base, address)
    item = item_by_address.get(full_address)
    if item is None and full_address[:5] not in {"http:", "https"}:
        item = item_by_address.get(full_address.rpartition("/")[2])
    return item
