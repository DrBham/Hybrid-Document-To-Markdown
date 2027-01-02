"""Lock Office files with a password as [MS-OFFCRYPTO] describes it; the ciphers are not those of the app."""
from base64 import b64encode
import hashlib
import hmac
from io import BytesIO
import struct
import sys

if not hasattr(sys.modules.get("cryptography"), "__file__"):  # the stand-in that fast_pdf_objects.py puts there, when another test came first
    for _name in [name for name in sys.modules if name.partition(".")[0] == "cryptography"]:
        del sys.modules[_name]
from cryptography.hazmat.decrepit.ciphers.algorithms import ARC4
from cryptography.hazmat.primitives.ciphers import Cipher, algorithms, modes
import olefile

from compound_file import compound_file

SALT, SECRET = bytes(range(16)), bytes(range(100, 116))
OFFICE = "http://schemas.microsoft.com/office/2006/"
XOR_KEY, XOR_CHECK = b"\x4a\x51", 0xCC1A  # what Excel stores for the password "abc"


def _aes(key, data, start=None):
    cipher = Cipher(algorithms.AES(key), modes.ECB() if start is None else modes.CBC(start)).encryptor()
    return cipher.update(data + bytes(-len(data) % 16)) + cipher.finalize()


def _rounds(digest, password, count):
    value = digest(SALT + password.encode("utf-16-le")).digest()
    for number in range(count):
        value = digest(struct.pack("<I", number) + value).digest()
    return value


def agile(package, password, *, bits=256, name="SHA512", rounds=1000, change=lambda text: text):
    """A .docx, .xlsx or .pptx as Office 2010 and later lock it; ``change`` edits the description of the lock."""
    size, chain = bits // 8, "ChainingModeCBC"

    def digest(data=b""):
        return hashlib.new(name, data)

    def cut(value, length):
        return value[:length].ljust(length, b"\x36")

    def text(data):
        return b64encode(data).decode()

    def locked(purpose, data):
        return text(_aes(cut(digest(value + bytes.fromhex(purpose)).digest(), size), data, SALT))

    def sealed(purpose, data):
        return text(_aes(key, data, cut(digest(SALT[::-1] + bytes.fromhex(purpose)).digest(), 16)))

    value, key, code = _rounds(digest, password, rounds), bytes(range(size)), bytes(range(digest().digest_size))
    stream = struct.pack("<Q", len(package)) + b"".join(
        _aes(key, package[at:at + 4096], cut(digest(SALT[::-1] + struct.pack("<I", at // 4096)).digest(), 16)) for at in range(0, len(package), 4096))
    look = (f'saltSize="16" blockSize="16" keyBits="{bits}" hashSize="{len(code)}" cipherAlgorithm="AES" cipherChaining="{chain}" '
            f'hashAlgorithm="{name}"')
    info = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<encryption xmlns="{OFFICE}encryption" xmlns:p="{OFFICE}keyEncryptor/password">'
            f'<keyData {look} saltValue="{text(SALT[::-1])}"/><dataIntegrity encryptedHmacKey="{sealed("5fb2ad010cb9e1f6", code)}" '
            f'encryptedHmacValue="{sealed("a0677f02b22c8433", hmac.digest(code, stream, name))}"/>'
            f'<keyEncryptors><keyEncryptor uri="{OFFICE}keyEncryptor/password"><p:encryptedKey spinCount="{rounds}" {look} saltValue="{text(SALT)}" '
            f'encryptedVerifierHashInput="{locked("fea7d2763b4b9e79", SECRET)}" '
            f'encryptedVerifierHashValue="{locked("d7aa0f6d3061344e", digest(SECRET).digest())}" '
            f'encryptedKeyValue="{locked("146e0be7abacd0d6", key)}"/></keyEncryptor></keyEncryptors></encryption>')
    return compound_file({"EncryptionInfo": struct.pack("<HHI", 4, 4, 0x40) + change(info).encode(), "EncryptedPackage": stream})


def _description(cipher, bits, check):
    """An encryption header with its verifier."""
    header = struct.pack("<8I", 0x24, 0, cipher, 0x8004, bits, 24 if cipher >> 8 == 0x66 else 1, 0, 0) + "Provider\0".encode("utf-16-le")
    return struct.pack("<HHII", 3, 2, 0x24, len(header)) + header + struct.pack("<I", 16) + SALT + check[:16] + struct.pack("<I", 20) + check[16:]


def standard(package, password, *, bits=128):
    """A .docx, .xlsx or .pptx as Office 2007 locks it."""
    value = hashlib.sha1(_rounds(hashlib.sha1, password, 50_000) + bytes(4)).digest()
    key = b"".join(hashlib.sha1(bytes(a ^ b for a, b in zip(value.ljust(64, b"\0"), bytes([mask]) * 64))).digest() for mask in (0x36, 0x5C))[:bits // 8]
    check = _aes(key, SECRET) + _aes(key, hashlib.sha1(SECRET).digest())
    return compound_file({"EncryptionInfo": _description({128: 0x660E, 192: 0x660F, 256: 0x6610}[bits], bits, check),
                          "EncryptedPackage": struct.pack("<Q", len(package)) + _aes(key, package)})


def _rc4(key, data):
    return Cipher(ARC4(key), None).encryptor().update(data)


def _old_lock(password, bits):
    """(description, block key function) of RC4: that of Office 97 without ``bits``, else that of the later versions."""
    wide = password.encode("utf-16-le")
    digest = hashlib.sha1 if bits else hashlib.md5
    value = digest(SALT + wide).digest() if bits else digest((digest(wide).digest()[:5] + SALT) * 16).digest()[:5]

    def key(block):
        found = digest(value + struct.pack("<I", block)).digest()[:(bits or 128) // 8]
        return found.ljust(16, b"\0") if bits == 40 else found
    check = _rc4(key(0), SECRET + digest(SECRET).digest())
    return _description(0x6801, bits, check) if bits else struct.pack("<HH", 1, 1) + SALT + check, key


def _blocks(key, data, size):
    return b"".join(_rc4(key(at // size), data[at:at + size]) for at in range(0, len(data), size))


def _xor_pad():
    filled = (b"abc" + bytes.fromhex("bbffffbaffffb98000be0f00bf"))[:16]
    return [(value ^ XOR_KEY[index % 2]) >> 1 | (value ^ XOR_KEY[index % 2]) << 7 & 255 for index, value in enumerate(filled)]


def _streams(data):
    with olefile.OleFileIO(BytesIO(data)) as container:
        return {"/".join(entry): container.openstream(entry).read() for entry in container.listdir()}


def old_word(data, password=None, bits=None):
    """A .doc locked with RC4, or without a password with the oldest encryption and "abc"."""
    streams = _streams(data)
    main, pad = bytearray(streams["WordDocument"]), _xor_pad()
    if password:
        info, key = _old_lock(password, bits)
        struct.pack_into("<I", main, 14, len(info))
        streams["1Table"] = info + streams["1Table"]
        # What the header counts from the start of the table moves by the description in front of it.
        for place in range(154, 154 + 8 * 93, 8):
            struct.pack_into("<I", main, place, struct.unpack_from("<I", main, place)[0] + len(info))
    else:
        struct.pack_into("<H2s", main, 14, XOR_CHECK, XOR_KEY)
    main[11] |= 1 if password else 0x81
    old = int.from_bytes(main[2:4], "little") < 0xC1
    for name, clear in (("WordDocument", 52 if old else 68), ("1Table", len(info) if password else 0), ("Data", 0)):
        stream = bytes(main) if name == "WordDocument" else streams.get(name, b"")
        locked = _blocks(key, stream, 512) if password else bytes(
            value if value in (0, pad[at % 16]) else value ^ pad[at % 16] for at, value in enumerate(stream))
        streams[name] = stream[:clear] + locked[clear:]
    return compound_file(streams)


def old_excel(stream, password=None, bits=None):
    """The stream of an .xls locked in the same ways."""
    info, key = _old_lock(password, bits) if password else (struct.pack("<2sH", XOR_KEY, XOR_CHECK), None)
    lock = struct.pack("<HHH", 0x2F, len(info) + 2, 1 if password else 0) + info
    first, pad = 4 + int.from_bytes(stream[2:4], "little"), _xor_pad()
    stream, output, at = stream[:first] + lock + stream[first:], b"", 0
    while at < len(stream):
        kind, size = struct.unpack_from("<HH", stream, at)
        body = stream[at + 4:at + 4 + size]
        clear = size if kind in (0x809, 0x2F) else 4 if kind == 0x85 else 0
        if kind == 0x85:
            body = struct.pack("<I", struct.unpack("<I", body[:4])[0] + len(lock)) + body[4:]
        if password:
            locked = _blocks(key, bytes(at + 4) + body, 1024)[at + 4:]
        else:  # the key starts at the end of the record
            locked = bytes((value >> 3 | value << 5 & 255) ^ pad[(at + 4 + size + index) % 16] for index, value in enumerate(body))
        output += stream[at:at + 4] + body[:clear] + locked[clear:]
        at += 4 + size
    return output


def old_slides(data, password, bits):
    """A .ppt locked with RC4; its directory must be the last but one record."""
    streams = _streams(data)
    stream, (info, key) = streams["PowerPoint Document"], _old_lock(password, bits)
    edit, = struct.unpack_from("<I", streams["Current User"], 16)
    table, = struct.unpack_from("<I", stream, edit + 8 + 12)
    entries = struct.unpack_from(f"<{(edit - table - 8) // 4}I", stream, table + 8)
    places, output = {head & 0xFFFFF: place for head, place in zip(entries[::2], entries[1::2])}, bytearray(stream[:table])
    for number, place in places.items():
        end = place + 8 + struct.unpack_from("<I", stream, place + 4)[0]
        output[place:end] = _rc4(key(number), stream[place:end])
    places[900] = len(output)
    output += struct.pack("<HHI", 0xF, 0x2F14, len(info)) + info
    directory = b"".join(struct.pack("<II", 1 << 20 | number, place) for number, place in places.items())
    newest = struct.pack("<HHI", 0, 0x1772, len(directory)) + directory
    edit = len(output) + len(newest)
    newest += struct.pack("<HHI8I", 0, 0xFF5, 32, 0, 0, 0, len(output), 1, 1000, 0, 900)
    streams["PowerPoint Document"] = bytes(output) + newest
    streams["Current User"] = streams["Current User"][:12] + struct.pack("<II", 0xF3D1C4DF, edit) + streams["Current User"][20:]
    pictures, at = b"", 0
    while at + 8 <= len(stored := streams.get("Pictures", b"")):
        head, kind, size = struct.unpack_from("<HHI", stored, at)
        digests = (16, 16) if head & 16 else (16,)
        for part in (8, *digests, 34 if kind in (0xF01A, 0xF01B, 0xF01C) else 1):
            pictures += _rc4(key(0), stored[at:at + part])
            at, size = at + part, size - part
        pictures += _rc4(key(0), stored[at:at + size + 8])
        at += size + 8
    return compound_file({**streams, "Pictures": pictures})
