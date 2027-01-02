"""Open Office files that are locked with a password ([MS-OFFCRYPTO]): the modern packages whole, .doc, .xls and .ppt by their keys.

The hashes come from Python, AES and RC4 from Windows itself (CNG). The password goes into hashes only: no message and no file has it.
"""
from base64 import b64decode
import ctypes
from functools import cache
from hashlib import md5, sha1, sha256, sha384, sha512
import struct

from ..core.models import UnsupportedSource
from ..core.progress import shared_usage
from .office_package import RIGHTS_MANAGED_MESSAGE, DAMAGED_MESSAGE, PASSWORD_NEEDED_MESSAGE, REPAIRED_WARNING, UNKNOWN_ENCRYPTION_MESSAGE, WRONG_PASSWORD_MESSAGE, open_compound_file

# Excel and PowerPoint try theirs before they ask: a file that is only protected against changes is locked with it.
_FIXED = {".x": "VelvetSweatshop", ".p": "/01Hannes Ruescher/01"}  # by the start of the extension; Word has none
_HASHES = {"SHA1": sha1, "SHA256": sha256, "SHA384": sha384, "SHA512": sha512}
_AES_KEYS = {0x660E: 16, 0x660F: 24, 0x6610: 32}  # bytes by the number of the cipher
_MAX_ROUNDS = 1_000_000  # ten times what Office writes, 2 seconds; the format allows 10,000,000, a minute on an old computer
_MAX_UNASKED = 200_000  # only a password that somebody typed is worth the longer wait
_ALL_UNASKED = 50 * _MAX_UNASKED  # for all the files inside one document: 50 in each of 50 would take minutes
_MAX_INFO = 64 * 1024  # a few kilobytes, and some more for each person with a certificate; a tag with 100,000 settings takes minutes to read
_SEGMENT = 4096
# What is mixed into the hash of the password, or into the salt, for each secret of an agile encryption.
_CHECK, _CHECK_HASH, _KEY = bytes.fromhex("fea7d2763b4b9e79"), bytes.fromhex("d7aa0f6d3061344e"), bytes.fromhex("146e0be7abacd0d6")
_SEAL_KEY, _SEAL = bytes.fromhex("5fb2ad010cb9e1f6"), bytes.fromhex("a0677f02b22c8433")


def _tried(password, key_of, fixed=tuple(_FIXED.values())):
    """What ``key_of`` finds with the password of the user, or with a fixed one of Office; it returns None for a wrong one."""
    for secret in filter(None, (password, *fixed)):
        found = key_of(secret)
        if found is not None:
            return found
    raise UnsupportedSource(WRONG_PASSWORD_MESSAGE if password else PASSWORD_NEEDED_MESSAGE)


def _wide(secret):
    return secret.encode("utf-16-le", "surrogatepass")


# The ciphers ------------------------------------------------------------------------------------------------


@cache
def _windows(cipher, mode):
    """The library of Windows with the ciphers, and one of them."""
    library, provider = ctypes.WinDLL("bcrypt.dll", winmode=0x800), ctypes.c_void_p()  # 0x800: from System32 only
    _checked(library.BCryptOpenAlgorithmProvider(ctypes.byref(provider), cipher, None, 0))
    if mode:
        _checked(library.BCryptSetProperty(provider, "ChainingMode", mode, 2 * len(mode) + 2, 0))
    return library, provider


def _checked(status):
    if status:  # a Windows without this cipher
        raise UnsupportedSource(UNKNOWN_ENCRYPTION_MESSAGE)


def _opened(key, data, cipher, mode=None, start=None):
    """Data opened with one of the ciphers of Windows."""
    library, provider = _windows(cipher, mode)
    handle, output, count = ctypes.c_void_p(), ctypes.create_string_buffer(len(data)), ctypes.c_ulong()
    chain = start and ctypes.create_string_buffer(start, 16)  # Windows writes into it
    _checked(library.BCryptGenerateSymmetricKey(provider, ctypes.byref(handle), None, 0, key, len(key), 0))
    try:
        _checked(library.BCryptDecrypt(handle, data, len(data), None, chain, 16 if chain else 0, output, len(data), ctypes.byref(count), 0))
    finally:
        library.BCryptDestroyKey(handle)
    return output.raw


def rc4_cipher(key, data):
    return _opened(key, data, "RC4")


def _aes(key, data, start=None):
    """AES: blocks chained from ``start`` (CBC), or each for itself (ECB)."""
    if len(data) % 16 or len(key) not in {16, 24, 32}:
        raise ValueError
    return _opened(key, data, "AES", "ChainingModeECB" if start is None else "ChainingModeCBC", start)


# .doc, .xls and .ppt ------------------------------------------------------------------------------------------


def _xor_number(secret):
    """The number that Office stores beside the check: with it, no wrong password in 30,000 passes as the right one."""
    def turned(value):
        value = (value << 1 | value >> 15) & 0xFFFF
        return value ^ 0x1020 if value & 1 else value

    number, bit, end = 0, 0x8000, 0xFFFF
    for char in reversed(secret):
        for place in range(8):
            bit, end = turned(bit), turned(end)
            number ^= bit if char & 0x7F & 1 << place else 0
    return number ^ end


def xor_obfuscation_key(password, key, check):
    """The 16 bytes of the oldest encryption, from the password and the two numbers in the file."""
    def key_of(secret):
        secret = secret.encode("mbcs", "replace")[:15]
        found = len(secret) ^ 0xCE4B
        for index, char in enumerate(secret, 1):
            found ^= (char << index % 15 | char >> 15 - index % 15) & 0x7FFF
        if found == check and _xor_number(secret) == int.from_bytes(key, "little"):
            padded = (secret + bytes.fromhex("bbffffbaffffb98000be0f00bf0f00"))[:16]
            mixed = [value ^ key[index & 1] for index, value in enumerate(padded)]
            return [(value << 7 | value >> 1) & 255 for value in mixed]
    return _tried(password, key_of)


def _header(info):
    """(number of the cipher, bits of its key, salt, locked check) of an encryption header and the verifier behind it."""
    size, = struct.unpack_from("<I", info, 8)
    verifier = info[12 + size:12 + size + 72]
    if size < 32 or len(verifier) < 60:
        raise UnsupportedSource(DAMAGED_MESSAGE)
    return *struct.unpack_from("<I4xI", info, 20), verifier[4:20], verifier[20:36] + verifier[40:]


def rc4_key_function(info, password):
    """The function that gives the RC4 key of each numbered block, from the encryption header of an old file."""
    if len(info) < 52:
        raise UnsupportedSource(DAMAGED_MESSAGE)
    version, kind = struct.unpack_from("<HH", info)
    if (version, kind) == (1, 1):
        digest, bits, salt, check = md5, 128, info[4:20], info[20:52]
    elif kind == 2 and 2 <= version <= 4:
        cipher, bits, salt, check = _header(info)
        digest, bits, check = sha1, bits or 40, check[:36]
        if cipher not in {0, 0x6801} or bits % 8 or not 40 <= bits <= 128:
            raise UnsupportedSource(UNKNOWN_ENCRYPTION_MESSAGE)
    else:
        raise UnsupportedSource(UNKNOWN_ENCRYPTION_MESSAGE)

    def key_of(secret):
        mixed = sha1(salt + _wide(secret)).digest() if digest is sha1 else md5((md5(_wide(secret)).digest()[:5] + salt) * 16).digest()[:5]

        def block(number):
            key = digest(mixed + number.to_bytes(4, "little")).digest()[:bits // 8]
            return key + bytes(11) if bits == 40 else key
        opened = rc4_cipher(block(0), check)
        return block if digest(opened[:16]).digest() == opened[16:] else None
    return _tried(password, key_of)


def decrypt_rc4_blocks(data, size, key_of):
    """Data opened in blocks of this size, each with the key of its number."""
    return b"".join(rc4_cipher(key_of(at // size), data[at:at + size]) for at in range(0, len(data), size))


def decrypt_word_streams(main, table, data, password):
    """The three streams of a locked Word document, without the mark that says so."""
    flags, check, key = struct.unpack_from("<H2xH2s", main, 10)
    old = int.from_bytes(main[2:4], "little") < 0xC1
    if old or flags & 0x8000:
        pad = xor_obfuscation_key(password, key, check)
        # A byte that is zero, or would become zero, stays as it is.
        turned = [bytes(value if value in {0, byte} else value ^ byte for value in range(256)) for byte in pad]

        def opened(stream):
            output = bytearray(stream)
            for place, letters in enumerate(turned):
                output[place::16] = stream[place::16].translate(letters)
            return bytes(output)
    else:
        key_of = rc4_key_function(table[:int.from_bytes(main[14:18], "little")], password)

        def opened(stream):
            return decrypt_rc4_blocks(stream, 512, key_of)
    clear = 52 if old else 68
    return main[:11] + bytes([main[11] & 0xFE]) + main[12:clear] + opened(main)[clear:], opened(table), opened(data)


# The modern packages ------------------------------------------------------------------------------------------


def _hashed(digest, salt, secret, rounds):
    value = digest(salt + _wide(secret)).digest()
    for number in range(rounds):
        value = digest(number.to_bytes(4, "little") + value).digest()
    return value


def _standard(info, password, fixed):
    """The function that opens a segment of a package from Office 2007; such a package has no seal."""
    cipher, _, salt, check = _header(info)
    size = _AES_KEYS.get(cipher)
    if size is None:
        raise UnsupportedSource(UNKNOWN_ENCRYPTION_MESSAGE)

    def key_of(secret):
        value = sha1(_hashed(sha1, salt, secret, 50_000) + bytes(4)).digest().ljust(64, b"\0")
        key = b"".join(sha1(bytes(byte ^ mask for byte in value)).digest() for mask in (0x36, 0x5C))[:size]
        opened = _aes(key, check)
        return key if sha1(opened[:16]).digest() == opened[16:36] else None
    key = _tried(password, key_of, fixed)
    return lambda _, content: _aes(key, content), None


def _agile(info, password, fixed):
    """The same for Office 2010 and later, with the function that tells whether the package is as Office left it."""
    from lxml import etree
    root = etree.fromstring(info[8:], etree.XMLParser(resolve_entities=False, no_network=True))

    def part(node):
        """(hash, salt, bytes of the key) of one of the two encryptions: that of the data, and that of its key."""
        digest, salt = _HASHES.get(node.get("hashAlgorithm", "").replace("-", "")), b64decode(node.get("saltValue"))
        size = int(node.get("keyBits")) // 8
        if digest is None or size not in _AES_KEYS.values() or (node.get("cipherAlgorithm"), node.get("cipherChaining")) != ("AES", "ChainingModeCBC"):
            raise UnsupportedSource(UNKNOWN_ENCRYPTION_MESSAGE)
        if len(salt) > 65536:  # it goes into the hash of every segment
            raise UnsupportedSource(DAMAGED_MESSAGE)
        return digest, salt, size

    def cut(value, size):
        return value[:size].ljust(size, b"\x36")

    lock = root.find(".//{http://schemas.microsoft.com/office/2006/keyEncryptor/password}encryptedKey")
    if lock is None:
        raise UnsupportedSource(RIGHTS_MANAGED_MESSAGE)
    data, seal = root.find("{*}keyData"), root.find("{*}dataIntegrity")
    digest, salt, size = part(lock)
    rounds = int(lock.get("spinCount"))
    if not 0 <= rounds <= _MAX_ROUNDS:
        raise UnsupportedSource(UNKNOWN_ENCRYPTION_MESSAGE)
    check, check_hash, locked_key = (b64decode(lock.get("encrypted" + name)) for name in ("VerifierHashInput", "VerifierHashValue", "KeyValue"))

    def key_of(secret):
        if secret != password:
            shared_usage["unasked rounds"] += rounds
            if rounds > _MAX_UNASKED or shared_usage["unasked rounds"] > _ALL_UNASKED:
                return None
        value = _hashed(digest, salt, secret, rounds)

        def opened(content, purpose):
            return _aes(cut(digest(value + purpose).digest(), size), content, cut(salt, 16))
        known = digest(opened(check, _CHECK)[:int(lock.get("saltSize"))]).digest()
        return opened(locked_key, _KEY) if known == opened(check_hash, _CHECK_HASH)[:len(known)] else None
    key = _tried(password, key_of, fixed)
    digest, salt, size = part(data)
    key = key[:size]

    def opened(place, content):
        return _aes(key, content, cut(digest(salt + place).digest(), 16))

    def sealed(package):
        import hmac
        code, value = (opened(purpose, b64decode(seal.get("encryptedHmac" + name)))[:digest().digest_size]
                       for purpose, name in ((_SEAL_KEY, "Key"), (_SEAL, "Value")))
        return hmac.digest(code, package, digest) == value
    return opened, sealed if seal is not None else None


def decrypt_package(source, folder, password):
    """(the package inside a locked .docx, .xlsx or .pptx as a file in ``folder``, notes)."""
    path = folder / ("unlocked" + source.suffix.lower())
    try:
        with open_compound_file(str(source)) as container:
            info, package = (container.openstream(name).read() for name in ("EncryptionInfo", "EncryptedPackage"))
        version, kind = struct.unpack_from("<HH", info)
        if len(info) > _MAX_INFO:
            raise UnsupportedSource(DAMAGED_MESSAGE)
        if (version, kind) != (4, 4) and (kind != 2 or not 2 <= version <= 4):
            raise UnsupportedSource(UNKNOWN_ENCRYPTION_MESSAGE)
        fixed = _FIXED.get(path.suffix[:2])  # one and not both: each may take a second on an old computer
        opened, sealed = (_agile if kind == 4 else _standard)(info, password, (fixed,))
        size, = struct.unpack_from("<Q", package)
        with path.open("w+b") as output:
            for number, at in enumerate(range(8, len(package) - 15, _SEGMENT)):
                piece = package[at:at + _SEGMENT]
                output.write(opened(number.to_bytes(4, "little"), piece[:len(piece) // 16 * 16]))
            output.truncate(min(size, output.tell()))
            output.seek(0)
            if output.read(2) != b"PK":
                raise UnsupportedSource(DAMAGED_MESSAGE)
        return path, [] if sealed is None or sealed(package) else [REPAIRED_WARNING]
    except (UnsupportedSource, MemoryError):
        raise
    except Exception as exc:  # olefile, lxml and damaged numbers fail in many ways
        if getattr(exc, "errno", None):  # the disk is full
            raise
        raise UnsupportedSource(DAMAGED_MESSAGE) from exc
