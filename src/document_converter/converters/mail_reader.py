"""Turn e-mail messages (.eml, .msg) and web archives (.mht) into one local HTML page.

The page then goes through HtmlConverter, which sanitizes and escapes it. Nothing is ever fetched,
and no address, path or file name from a message is opened.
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
from .embedded_files import lower_headings, convert_embedded_file, new_placeholder_block
from .html_converter import HIDDEN_STYLE_PATTERN, META_CHARSET_PATTERN, BrowserLikeSoup, linked_file_name, normalize_obsolete_tags, replace_custom_entities, url_scheme
from .office_package import DAMAGED_MESSAGE
from .plain_text import HORIZONTAL_RULE_PATTERN, is_code_block, join_paragraph_lines, find_layout_blocks, remove_quotes, editor_wrap_width
from ..core import progress
from ..core.encoding import declared_encoding, decode_text
from ..core.models import UnsupportedSource
from ..core.markdown_escaping import description_without_path
from ..core.validator import SUPPORTED_FORMATS
from ..embedded_media.converter import MIME_TYPES
from ..embedded_media.picture_formats import convert_to_png

MAX_CONVERTED, MAX_LISTED = 50, 1000
MAX_NESTED_MESSAGES = 5  # messages inside messages
OLE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_LABEL = re.compile(rb"([!-~]+)")
_WORD = re.compile(r"=\?([^?\s]{0,80})\?([bBqQ])\?(.{0,1000}?)\?=", re.S)  # bounds keep hostile headers quick
_WORDS = re.compile(_WORD.pattern + r"(?:\s*" + re.sub(r"\((?!\?)", "(?:", _WORD.pattern) + ")*", re.S)
_ADDRESS = re.compile(r"<(https?://[^\s<>]+)>|(https?://[^\s<>\"]+)", re.I)
# A new line stays one in front of an item or a field ("Sent: ..."), and around a line drawn with signs.
_NEW_LINE = re.compile(r"(?:[-*+]|\(?\w{1,5}[.)])\s|\*?[^\W\d][\w-]{1,19}:\*?\s|(?=([-*#=+|_~])).*\1$")
CONTROL_CHARACTERS = re.compile("[\0-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\ud800-\udfff\ufffe\uffff]")
EXTENSION_BY_MIME_TYPE = {"text/plain": ".txt", "text/html": ".html", "text/csv": ".csv", "text/rtf": ".rtf", "application/rtf": ".rtf",
               "application/pdf": ".pdf", "application/msword": ".doc", "application/vnd.ms-excel": ".xls",
               "application/vnd.ms-powerpoint": ".ppt", "application/json": ".json", "text/xml": ".xml", "application/xml": ".xml",
               "image/pjpeg": ".jpg", "image/jpg": ".jpg", **{kind: suffix for suffix, kind in reversed(MIME_TYPES.items())}}
_REPORTS = {"message/delivery-status": "Delivery status", "text/rfc822-headers": "Message headers",
            "message/disposition-notification": "Read receipt", "message/feedback-report": "Complaint"}
_MAGIC = ((b"\x89PNG", ".png"), (b"\xff\xd8\xff", ".jpg"), (b"GIF8", ".gif"), (b"BM", ".bmp"))
ENCRYPTED = "This message is encrypted. Open it in the mail program that has the key and save the text from there."


class AttachedFile:
    """An attachment or a part of a web archive. ``data`` is bytes, a MailMessage, or None when the content is not here."""

    def __init__(self, name, kind, data, cid="", location=""):
        self.name = " ".join(CONTROL_CHARACTERS.sub("", name or "").split())[:200]
        self.kind, self.data, self.used, self.charset = kind.lower(), data, False, ""
        self.cid, self.location = cid.strip().strip("<>"), "".join(location.split())

    @property
    def suffix(self):
        match = re.search(r"\.[A-Za-z0-9]{1,5}$", self.name)
        return match[0].lower() if match else ""


class MailMessage:
    """What a reader of the message sees.

    ``bodies`` holds ("html" or "text", text), ("block", finished HTML), ("picture", AttachedFile) and ("rtf", (RTF, the same as text)).
    """

    def __init__(self):
        self.subject, self.fields, self.bodies, self.files, self.notes = "", [], [], [], []

    def add_field(self, label, value):
        value = " ".join(CONTROL_CHARACTERS.sub("", value or "").split())
        if value:
            self.fields.append((label, value))


def mail_to_html(source, folder, options):
    data = source.read_bytes()
    writer = _Page(folder, options)
    try:
        if data.startswith(OLE):
            from .outlook_reader import read_outlook_message
            page = writer.mail(read_outlook_message(data, options))
        else:
            page = _mime_page(data, writer)
    except UnsupportedSource:
        raise
    except (ValueError, RecursionError) as exc:  # binary data, or parts nested without end
        raise UnsupportedSource(DAMAGED_MESSAGE) from exc
    path = folder / "document.html"
    path.write_text(CONTROL_CHARACTERS.sub("", page), encoding="utf-8", newline="\n")  # not \r\n: <pre> shows it
    return path, list(dict.fromkeys(writer.warnings)), writer.parts


# Internet messages --------------------------------------------------------------------------------------------------


def _mime_page(data, writer):
    if data[:2] in {b"\xff\xfe", b"\xfe\xff"}:
        data = data.decode("utf-16", "replace").encode()
    message = message_from_bytes(data.removeprefix(b"\xef\xbb\xbf").lstrip())
    sender = decoded_header(message, "From")
    if re.match(r"[\"'<\s]*saved by\b", sender, re.I) or not sender and not message["To"] and message.get_content_type() in {
            "text/html", "multipart/related"}:
        return writer.archive(message)
    if not message.keys():
        decode_text(data, "auto")  # refuses binary data
    return writer.mail(read_mime_message(message))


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


def _unfold(raw, charset=""):
    """One line of a header; bytes that are not ASCII break the rules, their character set is that of the body at best."""
    value = re.sub(r"[\r\n]+", "", raw)
    return value if value.isascii() else decode_mail_text(value.encode("utf-8", "surrogateescape"), charset if isinstance(charset, str) else "")[0]


def decode_header(raw, charset=""):
    value = _unfold(raw, charset)
    return " ".join(CONTROL_CHARACTERS.sub("", _WORDS.sub(_decode_words, value)).split())


def _decode_words(match):
    """RFC 2047 words in a row; a character may be split between two of them."""
    runs = []
    for charset, coding, text in _WORD.findall(match[0]):
        charset = charset.partition("*")[0].lower()
        data = text.encode("utf-8")
        data = decode_base64(data) if coding in "bB" else binascii.a2b_qp(data.replace(b"\n", b""), header=True)
        if runs and runs[-1][0] == charset:
            runs[-1][1] += data
        else:
            runs.append([charset, data])
    return "".join(decode_mail_text(data, charset)[0] for charset, data in runs)


def decode_mail_text(data, charset, html=False):
    """Text in the character set a mail names, or in the one the bytes show when that is missing or wrong."""
    label = (charset or "").strip("\"' ").lower()
    if label in {"utf-7", "unicode-1-1-utf-7"}:
        return data.decode("utf-7", "replace"), None
    if label.startswith(("utf-16", "utf-32")):
        with suppress(LookupError):
            return data.decode(label, "replace"), None
    declared = declared_encoding(label.encode("ascii", "ignore"), _LABEL) or html and declared_encoding(data, META_CHARSET_PATTERN) or None
    if not label and b"\x1b$" in data:
        declared = "iso2022_jp_2"
    try:
        return decode_text(data, "auto", declared)
    except ValueError:
        return data.decode("latin-1"), None


def decode_base64(data):
    try:
        return binascii.a2b_base64(data)
    except binascii.Error:  # cut off, or without its padding
        data = re.sub(rb"[^A-Za-z0-9+/]", b"", data)
        data = data[:-1] if len(data) % 4 == 1 else data
        return binascii.a2b_base64(data + b"=" * (-len(data) % 4))


def _payload(part):
    payload = part.get_payload()
    if not isinstance(payload, str):
        return b""
    if str(part.get("Content-Transfer-Encoding", "")).strip().lower().startswith("base64"):
        return decode_base64(payload.encode("ascii", "replace"))
    return part.get_payload(decode=True) or b""


def _parameter(part, name, header_name="content-type"):
    """A parameter of a header: plain, RFC 2231 or, against the rules but often, RFC 2047."""
    try:
        plain = Message()
        plain[header_name] = _unfold(next(iter(raw_headers(part, header_name)), ""))
        value = plain.get_param(name, "", header_name)
    except (ValueError, LookupError, TypeError):
        return ""
    if isinstance(value, tuple):
        charset, _, text = value
        return decode_mail_text(text.encode("latin-1", "replace"), charset or "utf-8")[0]
    return decode_header(value) if value else ""


def _file(part):
    kind = part.get_content_type()
    name = _parameter(part, "filename", "content-disposition") or _parameter(part, "name")
    item = AttachedFile(re.split(r"[\\/]", name)[-1], kind, _payload(part), decoded_header(part, "Content-ID"), decoded_header(part, "Content-Location"))
    item.charset, item.name = _parameter(part, "charset"), item.name or _REPORTS.get(kind, "")
    return item


def read_mime_message(message, depth=0):
    mail = MailMessage()
    charset = next((part.get_param("charset") for part in message.walk() if part.get_param("charset")), "")
    mail.subject = decode_header(next(iter(raw_headers(message, "Subject")), ""), charset)
    for label in ("From", "Sender", "Reply-To", "To", "Cc", "Bcc", "Newsgroups", "Date", "Importance", "Sensitivity",
                  "Resent-From", "Resent-To", "Resent-Date"):
        value = decoded_header(message, label)
        if label in {"Sender", "Reply-To"} and not people_except_sender(value, decoded_header(message, "From")) \
                or label == "Sender" and is_sent_by_mailing_list(message, value) \
                or label in {"Importance", "Sensitivity"} and value.lower() == "normal":
            continue
        values = [decode_header(value, charset) for value in raw_headers(message, label)]
        mail.add_field(label, without_needless_quotes(", ".join(filter(None, values))) if label != "Date" else values[0] if values else "")
    _walk(message, mail, depth)
    if any(type(defect).__name__ == "CloseBoundaryNotFoundDefect" for defect in message.defects):
        mail.notes.append("This message breaks off before its end; its last part may be incomplete.")
    return mail


_LIST_HEADERS = {"list-id", "list-post", "list-unsubscribe", "list-help", "mailing-list", "precedence"}
_LIST_SENDER = re.compile(r"bounce|\bowner-|-owner\b|-admin@|-request@|\bnobody@|\broot@|\bwww|\bapache@|@lists?\.", re.I)


def is_sent_by_mailing_list(message, sender):
    """Whether the program of a mailing list names itself as the sender."""
    return bool(_LIST_SENDER.search(sender)) or any(name.lower() in _LIST_HEADERS for name in message.keys())


def _addresses(value):
    return {word.strip('<>,;"').lower() for word in value.split() if "@" in word}


def people_except_sender(value, sender):
    """The value, or "" when it names nobody but the sender."""
    people = _addresses(value)
    return "" if value == sender or (people <= _addresses(sender) if people else value.lower() in sender.lower()) else value


def without_needless_quotes(value):
    """Names without the quotes that only separate them: "Rina" <rina@example.org>."""
    value = re.sub(r"(?i)\s?</o=[^<>]{0,300}>", "", value)  # an address only the sender's own Exchange server knows
    value = re.sub(r"(?:^|(?<=, ))<([^<>\s]+@[^<>\s]+)>", r"\1", value)
    return re.sub(r'"((?:[^"\\,;]|\\.){0,300})"(?=\s{0,9}<)', lambda match: re.sub(r"\\(.)", r"\1", match[1]), value)


def _shows(part):
    """The best a part of multipart/alternative can offer: 2 for HTML, 1 for text."""
    if part.is_multipart() and part.get_content_maintype() == "multipart":
        return max(map(_shows, part.get_payload()), default=0)
    kind = part.get_content_type()
    if kind == "text/html":
        page = _payload(part)
        return 2 if re.search(rb"<img\b", page, re.I) or re.sub(rb"(?s)<(style|title|script)\b.*?</\1>|<[^>]*>|&nbsp;|\s", b"", page) else 0
    return 1 if kind in {"text/plain", "text/enriched"} and _payload(part).strip() else 0


def _walk(part, mail, depth):
    kind = part.get_content_type().replace("message/global-", "message/")
    parts = part.get_payload() if part.is_multipart() else []
    if kind == "message/rfc822" or kind == "message/global":
        _attached_message(part, mail, depth)
    elif kind in _REPORTS and parts:
        fields = "\n".join("".join(f"{key}: {decode_header(str(value))}\n" for key, value in block.raw_items())
                           + (block.get_payload() if isinstance(block.get_payload(), str) else "") for block in parts)
        mail.files.append(AttachedFile(_file(part).name or _REPORTS[kind], kind, fields.encode("utf-8", "replace")))
    elif kind == "message/external-body":
        name, site, folder = (_parameter(part, key) for key in ("name", "site", "directory"))
        place = "".join(_parameter(part, "url").split()) or "/".join(filter(None, (site, folder.strip("/"), name))) * bool(site)
        name, place = description_without_path(name) or linked_file_name(place), "" if linked_file_name(place) or url_scheme(place) == "file" else place
        mail.files.append(AttachedFile((name or "File kept elsewhere") + f" ({place})" * bool(place), kind, None))
    elif kind == "multipart/encrypted":
        mail.bodies.append(("block", f"<p>[{ENCRYPTED}]</p>"))
        mail.notes.append(ENCRYPTED)
    elif kind == "multipart/alternative" and parts:
        best = max(enumerate(parts), key=lambda item: (_shows(item[1]), item[0]))[1]
        for other in parts:
            if other is best or other.get_content_type() == "text/calendar" \
                    or other.get_content_maintype() not in {"text", "multipart"}:
                _walk(other, mail, depth)
            else:  # its text repeats that of the best one, but not the files between the text
                for leaf in other.walk() if other.is_multipart() else ():
                    if str(leaf.get("Content-Disposition", "")).strip().lower().startswith("attachment") and not leaf.is_multipart():
                        _leaf(leaf, leaf.get_content_type(), mail)
    elif kind.startswith("message/") and parts and parts[0].keys():
        _attached_message(part, mail, depth)
    elif parts:
        for child in parts:
            _walk(child, mail, depth)
    else:
        _leaf(part, kind, mail)


def _attached_message(part, mail, depth):
    parts = part.get_payload() if part.is_multipart() else []
    inner = parts[0] if parts else message_from_bytes(_payload(part))
    if not inner.keys() and not inner.is_multipart():  # encoded against the rules
        inner = message_from_bytes(decode_base64(inner.get_payload().encode("ascii", "replace")))
    name = _file(part).name
    if depth >= MAX_NESTED_MESSAGES:
        mail.files.append(AttachedFile(name or "Message", "message/rfc822", None))
        mail.notes.append(f"Messages nested more than {MAX_NESTED_MESSAGES} deep are not converted.")
        return
    inner = read_mime_message(inner, depth + 1)
    mail.files.append(AttachedFile(name or inner.subject or "Message", "message/rfc822", inner))


def _leaf(part, kind, mail):
    disposition = str(part.get("Content-Disposition", "")).strip().lower()
    item = _file(part)
    if kind in {"application/pkcs7-signature", "application/x-pkcs7-signature", "application/pgp-signature"}:
        mail.notes.append("This message has a digital signature; it was not checked.")
        return
    if kind in {"application/pkcs7-mime", "application/x-pkcs7-mime"}:
        inner = signed_content(item.data)
        if inner is None:
            mail.bodies.append(("block", f"<p>[{ENCRYPTED}]</p>"))
            mail.notes.append(ENCRYPTED)
        else:
            mail.notes.append("This message has a digital signature; it was not checked.")
            _walk(message_from_bytes(inner), mail, 0)
        return
    if kind in {"application/ms-tnef", "application/vnd.ms-tnef"} or item.name.lower() == "winmail.dat":
        from .outlook_reader import read_winmail_dat
        inner = read_winmail_dat(item.data)
        if inner is not None:  # its text repeats that of the message
            mail.bodies += [] if mail.bodies else inner.bodies
            mail.fields += [field for field in inner.fields if field[0] in {"Start", "End", "Due", "Place", "Repeats"}]
            mail.files += inner.files
            return
    body = not disposition.startswith("attachment") and (not item.name or not mail.bodies)
    if kind == "text/calendar" and not disposition.startswith("attachment"):
        mail.bodies.append(("block", _calendar(decode_mail_text(item.data, item.charset)[0])))
    elif body and (kind in {"text/plain", "text/html", "text/enriched"} or part.get_content_maintype() in {"text", "multipart"}
                   and not item.name and item.suffix not in SUPPORTED_FORMATS and kind not in EXTENSION_BY_MIME_TYPE):
        text, note = decode_mail_text(item.data, item.charset, kind == "text/html")
        if note:
            mail.notes.append(note)
        if kind == "text/enriched":
            text = re.sub(r"<(?!<)/?[A-Za-z-]{1,60}>", "", re.sub(r"(?is)<param>.{0,500}?</param>", "", text)).replace("<<", "<")
        if kind == "text/plain" and _parameter(part, "format").lower() == "flowed":
            text = _unflow(text, _parameter(part, "delsp").lower() == "yes")
        if "-----BEGIN PGP MESSAGE-----" in text:
            mail.notes.append(ENCRYPTED)
        if text.strip():
            mail.bodies.append(("html" if kind == "text/html" else "text", text))
    elif item.data or item.name:
        item.name = item.name or description_without_path(decoded_header(part, "Content-Description"))[:200]
        mail.files.append(item)
        if item.kind.startswith("image/") and not disposition.startswith("attachment"):
            mail.bodies.append(("picture", item))


def signed_content(data):
    """The message inside an S/MIME signature (CMS SignedData), None when it is encrypted or damaged."""
    def items(start, end, level=0):
        """The parts of one BER value as (tag, start, end)."""
        while start < end and level < 20:
            tag, size, start = data[start], data[start + 1], start + 2
            if size == 0x80:
                inner = list(items(start, end, level + 1))
                stop = inner[-1][2] + 2 if inner else start + 2
                yield tag, start, stop - 2
            else:
                if size > 0x80:
                    count = size & 0x7F
                    start, size = start + count, int.from_bytes(data[start:start + count])
                stop = min(start + size, end)
                if tag == 0:
                    return
                yield tag, start, stop
            start = stop

    def octets(tag, start, end):
        return data[start:end] if tag == 0x04 else b"".join(octets(*item) for item in items(start, end))

    try:
        (_, start, end), = list(items(0, len(data)))[:1]
        (_, a, b), (_, start, end) = list(items(start, end))[:2]
        if data[a:b] != b"\x2a\x86\x48\x86\xf7\x0d\x01\x07\x02":
            return None
        (_, start, end), = list(items(start, end))[:1]
        _, start, end = list(items(start, end))[2]
        _, start, end = list(items(start, end))[1]
        return b"".join(octets(*item) for item in items(start, end))
    except (IndexError, ValueError, RecursionError):
        return None


# Plain text ---------------------------------------------------------------------------------------------------------


def _unflow(text, delete_space):
    """Join the lines a mail program wrapped (RFC 3676, format=flowed)."""
    output, open_depth = [], None
    for line in text.replace("\r\n", "\n").split("\n"):
        marks = re.match(">*", line)[0]
        line = line[len(marks):].removeprefix(" ")
        flows = line.endswith(" ") and line != "-- "
        if delete_space and flows:
            line = line[:-1]
        if open_depth == len(marks) and line != "-- ":
            output[-1] += line
        else:
            output.append(marks + " " * bool(marks) + line)
        open_depth = len(marks) if flows else None
    return "\n".join(output)


def _linked(text):
    """Escaped text whose bare web addresses are links."""
    output, position = [], 0
    for match in _ADDRESS.finditer(text):
        address = match[1] or match[2].rstrip(".,;:!?'*_")
        while not match[1] and address[-1:] in {")", "]", "}"} and len(address) < 3000:
            if address.count({")": "(", "]": "[", "}": "{"}[address[-1]]) >= address.count(address[-1]):
                break  # the bracket belongs to the address
            address = address[:-1].rstrip(".,;:!?'*_")
        output += [escape(text[position:match.start()]), f'<a href="{escape(address)}">{escape(address)}</a>']
        position = match.end() if match[1] else match.start() + len(address)
    return "".join(output) + escape(text[position:])


def text_html(text):
    """Plain text as paragraphs, quotes and, where columns matter, preformatted blocks."""
    lines, output, depth = text.replace("\r\n", "\n").replace("\r", "\n").replace("\f", "\n\n").split("\n"), [], 0
    width = editor_wrap_width([line.rstrip() for line in lines if line.strip()])
    runs = []
    for line in lines:
        marks = re.match(r"(?:> ?)*", line)[0]
        level = min(marks.count(">"), 20)
        if not runs or runs[-1][0] != level:
            runs.append((level, []))
        runs[-1][1].append(line[len(marks):].rstrip())
    for level, lines in runs:
        output.append("</blockquote>" * (depth - level) + "<blockquote>" * (level - depth))
        depth = level
        start = 0
        for first, last, kind in find_layout_blocks(lines) + [(len(lines), len(lines), "")]:
            output.append(_paragraphs(lines[start:first], width))
            if kind == "table":
                rows = ("".join(f"<td>{_linked(remove_quotes(cell))}</td>" for cell in line.split("\t")) for line in lines[first:last])
                output.append("<table>" + "".join(f"<tr>{row}</tr>" for row in rows) + "</table>")
            elif kind:
                output.append(f"<pre>\n{escape(chr(10).join(lines[first:last]))}</pre>")
            start = last
    return "".join(output) + "</blockquote>" * depth


def _paragraphs(lines, width):
    output, block = [], []
    for line in lines + [""]:
        if line:
            block.append(line)
        elif block:
            if all(line[:1] in " \t" for line in block) and is_code_block(block):
                output.append(f"<pre>\n{escape(chr(10).join(block))}</pre>")
            else:
                output.append(_paragraph(block, width))
            block = []
    return "".join(output)


def _paragraph(block, width):
    """The author's line breaks stay; those a mail program made to wrap long lines become spaces."""
    joined, output = join_paragraph_lines(block, width), ["<p>"]
    for index, line in enumerate(joined):
        after = joined[index + 1] if index + 1 < len(joined) else None
        output.append(_linked(line.strip()))
        if after is None:
            break
        soft = line and after and not line.endswith("  ") and not _NEW_LINE.match(after.strip()) and not (
            HORIZONTAL_RULE_PATTERN.match(line) or _NEW_LINE.match(line.strip()[:1] + line.strip()[-1:]))
        output.append(" " if soft else "<br>" if line and after else "</p><p>" if line else "")
    return "".join(output) + "</p>"


# Calendar -----------------------------------------------------------------------------------------------------------


def fields_html(fields):
    return "<p>" + "<br>".join(f"<strong>{escape(label)}:</strong> {_linked(value)}" for label, value in fields) + "</p>" if fields else ""


def _calendar(text):
    """What an invitation says: title, time, place, organizer, people and description of each event."""
    output, event, skip = [], None, 0
    for line in re.sub(r"\r?\n[ \t]", "", text).splitlines():
        match = re.match(r'([A-Za-z0-9-]+)((?:;[^=:;]+=(?:"[^"]*"|[^:;"]*))*):(.*)', line)
        if match is None:
            continue
        name, values, value = match[1].upper(), dict(re.findall(r';([^=;]+)="?([^";]*)', match[2].upper())), match[3].strip()
        if name == "BEGIN" and value.upper() in {"VEVENT", "VTODO", "VJOURNAL"}:
            event, skip = {}, 0
        elif event is None:
            continue
        elif name == "BEGIN":
            skip += 1
        elif name == "END" and skip:
            skip -= 1
        elif name == "END":
            output.append(event)
            event = None
        elif not skip and value and len(event.setdefault(name, [])) < MAX_LISTED:
            common = re.search(r';CN=(?:"([^"]*)"|([^;:]*))', match[2], re.I)
            common = common and (common[1] or common[2])
            if name in {"EXDATE", "RDATE"}:
                zone = re.search(r';TZID="?([^";:]*)', match[2], re.I)
                value = ", ".join(_calendar_time(day, zone) for day in value.split(",")[:MAX_LISTED])
            elif name.startswith("DT") or name in {"DUE", "COMPLETED", "RECURRENCE-ID"}:
                value = _calendar_time(value, re.search(r';TZID="?([^";:]*)', match[2], re.I))
            elif name in {"ORGANIZER", "ATTENDEE"}:
                address = re.sub("(?i)^mailto:", "", value)
                value = f"{common} <{address}>" if common and common != address else address
                if values.get("PARTSTAT", "NEEDS-ACTION") != "NEEDS-ACTION":
                    value += f" ({values['PARTSTAT'].lower()})"
            elif name == "ATTACH":
                file = re.search(r';(?:X-)?FILENAME=(?:"([^"]*)"|([^;:]*))', match[2], re.I)
                value = value if url_scheme(value) in {"http", "https"} else description_without_path(file and (file[1] or file[2]) or "") or linked_file_name(value) or "file"
            elif name != "RRULE":
                value = re.sub(r"\\(.)", lambda match: "\n" if match[1] in "nN" else match[1], value)
            event[name].append(value)
    blocks = []
    for event in output[:MAX_LISTED]:
        fields = [(label, ", ".join(event[name])) for label, name in (
            ("Event", "SUMMARY"), ("Start", "DTSTART"), ("End", "DTEND"), ("Duration", "DURATION"), ("Due", "DUE"), ("Repeats", "RRULE"), ("Also on", "RDATE"), ("Except", "EXDATE"),
            ("Changed date", "RECURRENCE-ID"), ("Link", "URL"), ("Conference", "CONFERENCE"), ("Place", "LOCATION"), ("Resources", "RESOURCES"),
            ("Organizer", "ORGANIZER"), ("Contact", "CONTACT"), ("Attendees", "ATTENDEE"), ("Status", "STATUS"), ("Completed", "COMPLETED"),
            ("Categories", "CATEGORIES"), ("Attached", "ATTACH"), ("Comment", "COMMENT")) if name in event]
        texts = event.get("DESCRIPTION") or [BrowserLikeSoup(page, "html.parser").get_text("\n") for page in event.get("X-ALT-DESC", [])]
        blocks.append(fields_html(fields) + "".join(map(text_html, texts)))
    if len(output) > MAX_LISTED:
        blocks.append(f"<p>[{len(output) - MAX_LISTED} more events]</p>")
    return "".join(blocks)


def _calendar_time(value, zone):
    match = re.fullmatch(r"(\d{4})(\d\d)(\d\d)(?:T(\d\d)(\d\d)(\d\d)?(Z?))?", value)
    if match is None:
        return value
    year, month, day, hour, minute, second, utc = match.groups()
    time = f" {hour}:{minute}" + (f":{second}" if second and second != "00" else "") if hour else ""
    return f"{year}-{month}-{day}{time}" + (" UTC" if utc else f" ({zone[1]})" if zone and time else "")


# The page -----------------------------------------------------------------------------------------------------------


class _Marked(PreformattedString):
    """Word's <![if !supportLists]>, which Beautiful Soup would write as <?if ...?>."""
    PREFIX, SUFFIX = "<![", "]>"


def _is_dot(node):
    """A counting pixel or a spacer."""
    sizes = [re.match(r"\s*(\d+)", str(node.get(name, ""))) for name in ("width", "height")]
    style = re.search(r"(?:^|[;\s])(?:max-)?(?:width|height)\s*:\s*[01](?:px|pt)?\s*(?:;|!|$)", str(node.get("style", "")), re.I)
    return bool(style) or any(size and int(size[1][:9]) <= 2 for size in sizes)


class _Page:
    """Write messages as HTML blocks, save the pictures they show, and convert what is attached."""

    def __init__(self, folder, options):
        self.folder, self.options = folder, options
        self.parts, self.warnings, self.head = {}, [], ""
        self.converted = self.pictures = self.size = 0
        self.framed = set()  # the pages of an archive that a frame asks for, shown or not

    def mail(self, mail):
        body = self.message(mail, 1)
        if not re.sub(r"<(?!img)[^>]*>|\s", "", CONTROL_CHARACTERS.sub("", body)):
            raise UnsupportedSource(DAMAGED_MESSAGE)
        return f"<html><head>{self.head}</head><body>{body}</body></html>"

    def message(self, mail, level):
        """Subject, header lines, body and attachments; ``level`` is that of the subject."""
        blocks = [f"<h{level}>{escape(mail.subject)}</h{level}>" if mail.subject else "", fields_html(mail.fields)]
        self.warnings += mail.notes
        pages = [self.body(content, mail.files) for kind, content in mail.bodies if kind == "html"]  # they claim their pictures
        for kind, content in mail.bodies:
            if kind == "html":
                blocks.append(pages.pop(0))
            elif kind == "text":
                blocks.append(text_html(content))
            elif kind == "rtf":
                blocks.append(self.rich_body(*content))
            elif kind == "block":
                blocks.append(content)
            elif not content.used:  # a picture between two texts
                blocks.append(self.picture(content, content.name))  # nothing: it is listed as an attachment
        files = [item for item in mail.files if not item.used]
        if files:
            sub, own = min(level + 1, 6), min(level + 2, 6)
            blocks.append(f"<h{sub}>Attachments</h{sub}><ul>")
            blocks += [f"<li>{escape(_described(item))}</li>" for item in files[:MAX_LISTED]]
            if len(files) > MAX_LISTED:
                blocks.append(f"<li>[{len(files) - MAX_LISTED} more attachments]</li>")
            blocks.append("</ul>")
            for item in files[:MAX_LISTED]:
                content = self.message(item.data, own) if isinstance(item.data, MailMessage) else self.attachment(item, own)
                if content:
                    title = "" if isinstance(item.data, MailMessage) and item.data.subject else f"<h{own}>{escape(item.name or 'Attachment')}</h{own}>"
                    blocks.append(title + content)
        return "".join(blocks)

    def attachment(self, item, level):
        """The converted content of an attached file as a block, or "" when its name, a heading of ``level``, has to do."""
        name = item.name or "Attachment"
        if item.data is None or not item.data:
            return ""
        if item.kind == "text/calendar" or item.suffix == ".ics":
            return _calendar(decode_mail_text(item.data, item.charset)[0])
        if item.kind in _REPORTS:
            return text_html(decode_mail_text(item.data, item.charset)[0])
        suffix = item.suffix
        if suffix not in SUPPORTED_FORMATS:
            suffix = EXTENSION_BY_MIME_TYPE.get(item.kind, "")
            if not suffix or item.suffix and suffix != ".txt":
                return ""
            name += suffix
        if self.converted >= MAX_CONVERTED // 10 ** embedded_files.nesting_depth or self.size > self.options.max_output_bytes // 2:
            self.warnings.append("This message has too many or too large attachments: the last ones are only named.")
            return ""
        self.converted += 1
        progress.report(self.converted, self.converted + 1)
        markdown, warnings = convert_embedded_file(item.data, name, self.options)
        if not markdown:
            shown = self.picture(item, name) if suffix in MIME_TYPES else ""
            self.warnings += () if shown else warnings
            return shown
        self.warnings += warnings
        self.size += len(markdown)
        token = new_placeholder_block()
        self.parts[token] = lower_headings(markdown, level)
        return f"<div>{token}</div>"

    def picture(self, item, label):
        return f'<p><img src="{item.used}" alt="{escape(label or "Image")}"></p>' if self.save(item) else ""

    def save(self, item):
        """Store a picture under a name of ours, which is also returned; "" when it is none that can be shown."""
        if not item.used:
            data = item.data if isinstance(item.data, bytes) else b""
            suffix = next((suffix for magic, suffix in _MAGIC if data.startswith(magic)), "")
            if data[:4] == b"RIFF" and data[8:12] == b"WEBP":
                suffix = ".webp"
            elif not suffix and b"<svg" in data[:4096]:
                suffix = ".svg"
            elif not suffix:
                data, suffix = convert_to_png(data), ".png"
            if not data:
                return ""
            self.pictures += 1
            item.used = f"image{self.pictures}{suffix}"
            (self.folder / item.used).write_bytes(data)
        return item.used

    def rich_body(self, data, text):
        """An RTF body through the reader of .rtf files, in a folder of its own for its pictures."""
        self.pictures += 1
        folder = self.folder / f"body{self.pictures}"
        folder.mkdir()
        try:
            from .rtf_reader import write_rtf_page
            path, notes, *parts = write_rtf_page(data, folder, self.options)
            soup = BrowserLikeSoup(path.read_text("utf-8-sig"), "html.parser")
        except Exception:  # most messages hold the same words as plain text
            self.warnings.append("The formatted text of this message could not be read" + ("; its plain text is shown." if text.strip() else "."))
            return text_html(text)
        for node in soup.find_all("img"):
            if ":" not in str(node.get("src", ":")):
                node["src"] = f"{folder.name}/{node['src']}"
        for node in soup("title"):
            node.decompose()
        self.take_styles(soup)
        self.warnings += notes
        self.parts.update(*parts)
        return f"<div>{soup.decode()}</div>"

    def soup(self, text):
        soup = BrowserLikeSoup(normalize_obsolete_tags(replace_custom_entities(text)), "html.parser")
        for node in soup.find_all(string=lambda text: type(text) is Declaration):
            node.replace_with(_Marked(node))
        return soup

    def show_pictures(self, soup, files, archive=""):
        """Point pictures at the parts that hold them."""
        by_id = {item.cid.lower(): item for item in files if item.cid}
        by_name = {item.name.lower(): item for item in files if item.name}
        by_place = _places(files, archive)
        remote = 0
        for node in soup.find_all("img"):
            address = str(node.get("src") or "").strip()
            scheme = address.partition(":")[0].lower() if ":" in address[:12] else ""
            if not archive and _is_dot(node):
                node.decompose()
                continue
            label = str(node.get("alt") or "").strip()
            wanted = unquote(address[4:]).strip("<>").lower() if scheme == "cid" else ""
            item = by_id.get(wanted) or by_name.get(wanted.partition("@")[0]) if wanted else _lookup(by_place, archive, address)
            if item is not None and self.save(item):
                node["src"] = item.used
                if not archive:
                    node["alt"] = label or "Image"
                continue
            if scheme in {"http", "https"} and not archive:
                remote += 1  # a viewer would fetch it and tell the sender that the mail was read
                text = escape(f"[Picture: {label}]" if label else "[Picture]")
                new = text if node.find_parent("a", href=True) else f'<a href="{escape(address)}">{text}</a>'
            elif scheme in {"http", "https", "data"} or not address:
                continue
            else:
                new = escape(f"[Picture not included: {label or item and item.name or 'picture'}]")
            node.replace_with(*BrowserLikeSoup(new, "html.parser").contents)
        if remote:
            self.warnings.append("Pictures on the web are only named: they were not fetched.")

    def archive(self, message):
        """The page of a web archive with its pictures and frames; a workbook has one page per sheet."""
        files = [_file(part) for part in message.walk() if not part.is_multipart()]
        pages = [item for item in files if item.kind in {"text/html", "application/xhtml+xml"} and item.data]
        if not pages:
            return self.mail(read_mime_message(message))
        start = _parameter(message, "start").strip("<>")
        root = next((item for item in pages if start and item.cid == start), pages[0])
        base = root.location or decoded_header(message, "Content-Location") or "thismessage:/"
        places = _places(files, base)
        text = decode_mail_text(root.data, root.charset, html=True)[0]
        sheets = re.findall(r"(?is)<x:ExcelWorksheet>\s*<x:Name>([^<]*)</x:Name>(.*?)</x:ExcelWorksheet>", text)
        title, blocks = "", []
        for name, rest in sheets:
            address = re.search(r'(?i)<x:WorksheetSource\s+HRef="([^"]*)"', rest)
            sheet = _lookup(places, base, unescape(address[1])) if address else root if len(sheets) == 1 else None
            if "<x:Visible>SheetHidden" in rest or "<x:Visible>SheetVeryHidden" in rest:
                if not self.options.include_hidden:
                    self.warnings.append(f"Hidden worksheet skipped: {unescape(name)}")
                    continue
            if sheet is not None and not sheet.used:
                blocks.append(f"<h2>{name}</h2>{self.page(sheet, files, places, base).decode()}")
                progress.report(len(blocks), len(sheets))
        if not blocks:
            soup = self.page(root, files, places, base)
            title = soup.title.get_text() if soup.title else ""
            title = title if title.strip() else decoded_header(message, "Subject")
            for node in soup("title"):
                node.decompose()
            blocks.append(soup.decode())
            if unread := sum(not item.used and id(item) not in self.framed for item in pages):
                self.warnings.append(f"{unread} page(s) of this web archive that no frame shows were left out.")
        return f"<html><head><title>{escape(title)}</title>{self.head}</head><body>{''.join(blocks)}</body></html>"

    def page(self, item, files, places, base, depth=0):
        """One page of an archive, with the pages in its frames. No page is shown twice, so frames cannot go in circles."""
        item.used = True
        base = _place(base, item.location) if item.location else base
        soup = self.soup(decode_mail_text(item.data, item.charset, html=True)[0])
        for node in soup.find_all(["frame", "iframe"]):
            if node.decomposed:  # it stood in the <noframes> of another one
                continue
            child = _lookup(places, base, str(node.get("src") or ""))
            self.framed.add(id(child))
            shown = child is not None and child.kind in {"text/html", "application/xhtml+xml", "text/plain"}
            if not shown or child.used or depth > 10 or node.name == "iframe" and (
                    _is_dot(node) or HIDDEN_STYLE_PATTERN.search(str(node.get("style", "")))):
                if node.name == "frame" and node.get("src") and not shown:
                    self.warnings.append("A frame of this page is not in the file, or it shows no page.")
                continue
            if child.kind == "text/plain":
                child.used, inner = True, self.soup(text_html(decode_mail_text(child.data, child.charset)[0]))
            else:
                inner = self.page(child, files, places, base, depth + 1)
            for title in inner("title"):
                title.decompose()
            node.name, node.attrs = "div", {}
            node.clear()
            node.extend(list(inner.contents))
            for frames in soup("noframes"):
                frames.decompose()
        for node in soup("frameset"):
            node.name = "div"
        self.show_pictures(soup, files, base)
        if url_scheme(base) in {"http", "https"}:
            for node in soup.find_all("a", href=True):
                if not str(node["href"]).startswith("#"):
                    node["href"] = _joined(base, str(node["href"]))
        self.take_styles(soup)
        return soup

    def take_styles(self, soup):
        """Move what the clean-up of Word and Excel pages reads to the head of our page."""
        for node in soup(["style", "meta"]):
            node.extract()
            if len(self.head) < 200_000 and (node.name == "style" or node.get("name")):
                self.head += str(node)
        for node in soup(["html", "head", "body"]):
            node.unwrap()

    def body(self, text, files):
        """The HTML of a mail body, closed properly so that it cannot swallow what follows."""
        soup = self.soup(text)
        self.show_pictures(soup, files)
        self.take_styles(soup)
        for node in soup(["title", "script"]):
            node.decompose()
        return f"<div>{soup.decode()}</div>"


def _described(item):
    kind = "message" if isinstance(item.data, MailMessage) else item.kind if item.kind not in {"application/octet-stream", ""} else ""
    size = _size(len(item.data)) if isinstance(item.data, bytes) else ""
    details = ", ".join(filter(None, (kind, size)))
    return (item.name or "Attachment") + (f" ({details})" if details else "")


def _size(count):
    for unit in ("bytes", "KB", "MB"):
        if count < 1024 or unit == "MB":
            return f"{count:.0f} {unit}" if unit == "bytes" or count >= 10 else f"{count:.1f} {unit}"
        count /= 1024


def _joined(base, address):
    try:
        return urljoin(base, address)
    except ValueError:  # "http://[x"
        return address


def _place(base, address):
    return unquote(_joined(base, address.strip().replace("\\", "/")).partition("#")[0]).lower()


def _places(files, base):
    """The parts by address, and by file name for pages that were moved."""
    found = {}
    for item in files:
        if item.location:
            found.setdefault(_place(base, item.location), item)
            found.setdefault(item.location.replace("\\", "/").rpartition("/")[2].lower(), item)
        if item.cid:
            found.setdefault("cid:" + item.cid.lower(), item)
    return found


def _lookup(places, base, address):
    place = _place(base, address)
    item = places.get(place)
    if item is None and place[:5] not in {"http:", "https"}:
        item = places.get(place.rpartition("/")[2])
    return item if address.strip() else None
