"""Open Office files that are locked with a password ([MS-OFFCRYPTO]).

``decrypt_package`` opens a whole .docx, .xlsx or .pptx. The readers of .doc, .xls and .ppt get the functions that
open their streams. The hashes come from Python, AES and RC4 from Windows itself (CNG). The password goes into hashes
only: no message and no file has it.
"""
from base64 import b64decode
import ctypes
from dataclasses import dataclass
from functools import cache
from hashlib import md5, sha1, sha256, sha384, sha512
import struct

from ..core.models import UnsupportedSource
from ..core.progress import shared_usage
from .office_package import (
    DAMAGED_MESSAGE, PASSWORD_NEEDED_MESSAGE, REPAIRED_WARNING, RIGHTS_MANAGED_MESSAGE, UNKNOWN_ENCRYPTION_MESSAGE,
    WRONG_PASSWORD_MESSAGE, open_compound_file)

# Excel and PowerPoint try a fixed password of their own before they ask: a file that is only protected against
# changes is locked with it. The keys are the start of the file name extension; Word has no such password.
_FIXED_PASSWORD_BY_SUFFIX = {".x": "VelvetSweatshop", ".p": "/01Hannes Ruescher/01"}
_HASH_BY_NAME = {"SHA1": sha1, "SHA256": sha256, "SHA384": sha384, "SHA512": sha512}

# Numbers of the ciphers in an encryption header
_CIPHER_DEFAULT, _CIPHER_RC4 = 0, 0x6801
_AES_KEY_SIZE_BY_CIPHER = {0x660E: 16, 0x660F: 24, 0x6610: 32}  # in bytes
# The second number of the version at the start of the encryption information
_KIND_OLD_RC4, _KIND_STANDARD, _KIND_AGILE = 1, 2, 4

# Ten times what Office writes, 2 seconds. The format allows 10,000,000, a minute on an old computer.
_MAX_HASH_ROUNDS = 1_000_000
_MAX_FIXED_PASSWORD_ROUNDS = 200_000  # only a password that somebody typed is worth the longer wait
# For all the files inside one document: 50 in each of 50 would take minutes.
_MAX_FIXED_PASSWORD_ROUNDS_IN_ALL = 50 * _MAX_FIXED_PASSWORD_ROUNDS
_STANDARD_HASH_ROUNDS = 50_000  # always, for a file of Office 2007
# The information takes a few kilobytes, and some more for each person with a certificate. A tag with 100,000
# settings would take minutes to read.
_MAX_INFO_BYTES = 64 * 1024
_SEGMENT_BYTES = 4096  # a package is encrypted in segments of this size
_WORD_BLOCK_BYTES = 512  # the same for the streams of a .doc file

# What is mixed into the hash of the password, or into the salt, for each secret of an agile encryption.
_PURPOSE_CHECK = bytes.fromhex("fea7d2763b4b9e79")
_PURPOSE_CHECK_HASH = bytes.fromhex("d7aa0f6d3061344e")
_PURPOSE_KEY = bytes.fromhex("146e0be7abacd0d6")
_PURPOSE_HMAC_KEY = bytes.fromhex("5fb2ad010cb9e1f6")
_PURPOSE_HMAC = bytes.fromhex("a0677f02b22c8433")
_PASSWORD_ENCRYPTED_KEY = ".//{http://schemas.microsoft.com/office/2006/keyEncryptor/password}encryptedKey"

# The header of a .doc file
_WORD_VERSION_97 = 0xC1
_WORD_FLAG_XOR_OBFUSCATED = 0x8000
_WORD_HIGH_FLAGS_OFFSET, _WORD_HIGH_FLAG_ENCRYPTED = 11, 0x01
_WORD_CLEAR_HEADER_BYTES, _WORD_95_CLEAR_HEADER_BYTES = 68, 52  # never encrypted


def _try_passwords(password, find_key, fixed_passwords=tuple(_FIXED_PASSWORD_BY_SUFFIX.values())):
    """What ``find_key`` returns for the password of the user, or for a fixed one of Office.

    ``find_key`` returns None for a wrong password.
    """
    for candidate in filter(None, (password, *fixed_passwords)):
        found = find_key(candidate)
        if found is not None:
            return found
    raise UnsupportedSource(WRONG_PASSWORD_MESSAGE if password else PASSWORD_NEEDED_MESSAGE)


def _encode_password(password):
    return password.encode("utf-16-le", "surrogatepass")


# The ciphers ------------------------------------------------------------------------------------------------


@cache
def _open_windows_cipher(cipher, mode):
    """(the library of Windows with the ciphers, the handle of one of them)"""
    library = ctypes.WinDLL("bcrypt.dll", winmode=0x800)  # 0x800: from System32 only
    provider = ctypes.c_void_p()
    _check_status(library.BCryptOpenAlgorithmProvider(ctypes.byref(provider), cipher, None, 0))
    if mode:
        _check_status(library.BCryptSetProperty(provider, "ChainingMode", mode, 2 * len(mode) + 2, 0))
    return library, provider


def _check_status(status):
    """Refuse the file when a function of Windows failed: this Windows does not have the cipher."""
    if status:
        raise UnsupportedSource(UNKNOWN_ENCRYPTION_MESSAGE)


def _decrypt(key, data, cipher, mode=None, start_vector=None):
    """Data decrypted with one of the ciphers of Windows."""
    library, provider = _open_windows_cipher(cipher, mode)
    key_handle, output, output_size = ctypes.c_void_p(), ctypes.create_string_buffer(len(data)), ctypes.c_ulong()
    vector = start_vector and ctypes.create_string_buffer(start_vector, 16)  # a copy, because Windows writes into it
    _check_status(library.BCryptGenerateSymmetricKey(
        provider, ctypes.byref(key_handle), None, 0, key, len(key), 0))
    try:
        _check_status(library.BCryptDecrypt(
            key_handle, data, len(data), None, vector, 16 if vector else 0,
            output, len(data), ctypes.byref(output_size), 0))
    finally:
        library.BCryptDestroyKey(key_handle)
    return output.raw


def rc4_cipher(key, data):
    """Data encrypted or decrypted with RC4, where both are the same."""
    return _decrypt(key, data, "RC4")


def _decrypt_aes(key, data, start_vector=None):
    """AES: blocks chained from ``start_vector`` (CBC), or each for itself (ECB)."""
    if len(data) % 16 or len(key) not in {16, 24, 32}:
        raise ValueError
    return _decrypt(key, data, "AES", "ChainingModeECB" if start_vector is None else "ChainingModeCBC", start_vector)


# .doc, .xls and .ppt ------------------------------------------------------------------------------------------


def _xor_key_number(password):
    """The key number that Office stores beside the check number of the password.

    Together they let no wrong password in 30,000 pass as the right one.
    """
    def rotate(value):
        value = (value << 1 | value >> 15) & 0xFFFF
        return value ^ 0x1020 if value & 1 else value

    number, mask, final_mask = 0, 0x8000, 0xFFFF
    for byte in reversed(password):
        for bit in range(8):
            mask, final_mask = rotate(mask), rotate(final_mask)
            number ^= mask if byte & 0x7F & 1 << bit else 0
    return number ^ final_mask


def _xor_check_number(password):
    """The check number that Office stores for a password."""
    number = len(password) ^ 0xCE4B
    for index, byte in enumerate(password, 1):
        number ^= (byte << index % 15 | byte >> 15 - index % 15) & 0x7FFF
    return number


def xor_obfuscation_key(password, key, check):
    """The 16 bytes of the oldest encryption, from the password and the two numbers in the file."""
    def find_key(candidate):
        candidate = candidate.encode("mbcs", "replace")[:15]
        if _xor_check_number(candidate) != check or _xor_key_number(candidate) != int.from_bytes(key, "little"):
            return None
        padded = (candidate + bytes.fromhex("bbffffbaffffb98000be0f00bf0f00"))[:16]
        mixed = [value ^ key[index & 1] for index, value in enumerate(padded)]
        return [(value << 7 | value >> 1) & 255 for value in mixed]
    return _try_passwords(password, find_key)


def _parse_encryption_header(info):
    """(number of the cipher, bits of its key, salt, encrypted check) of a header and the verifier behind it."""
    size, = struct.unpack_from("<I", info, 8)
    verifier = info[12 + size:12 + size + 72]
    if size < 32 or len(verifier) < 60:
        raise UnsupportedSource(DAMAGED_MESSAGE)
    cipher, key_bits = struct.unpack_from("<I4xI", info, 20)
    salt, check, check_hash = verifier[4:20], verifier[20:36], verifier[40:]
    return cipher, key_bits, salt, check + check_hash


def rc4_key_function(info, password):
    """The function that gives the RC4 key of each numbered block, from the encryption header of an old file."""
    if len(info) < 52:
        raise UnsupportedSource(DAMAGED_MESSAGE)
    version, kind = struct.unpack_from("<HH", info)
    if (version, kind) == (1, _KIND_OLD_RC4):
        digest, key_bits, salt, check = md5, 128, info[4:20], info[20:52]
    elif kind == _KIND_STANDARD and 2 <= version <= 4:
        cipher, key_bits, salt, check = _parse_encryption_header(info)
        digest, key_bits, check = sha1, key_bits or 40, check[:36]
        if cipher not in {_CIPHER_DEFAULT, _CIPHER_RC4} or key_bits % 8 or not 40 <= key_bits <= 128:
            raise UnsupportedSource(UNKNOWN_ENCRYPTION_MESSAGE)
    else:
        raise UnsupportedSource(UNKNOWN_ENCRYPTION_MESSAGE)

    def find_key(candidate):
        candidate = _encode_password(candidate)
        if digest is sha1:
            password_hash = sha1(salt + candidate).digest()
        else:
            password_hash = md5((md5(candidate).digest()[:5] + salt) * 16).digest()[:5]

        def key_of_block(block_number):
            key = digest(password_hash + block_number.to_bytes(4, "little")).digest()[:key_bits // 8]
            return key + bytes(11) if key_bits == 40 else key
        decrypted_check = rc4_cipher(key_of_block(0), check)
        is_right = digest(decrypted_check[:16]).digest() == decrypted_check[16:]
        return key_of_block if is_right else None
    return _try_passwords(password, find_key)


def decrypt_rc4_blocks(data, size, key_of_block):
    """Data decrypted in blocks of this size, each with the key of its number."""
    return b"".join(rc4_cipher(key_of_block(offset // size), data[offset:offset + size])
                    for offset in range(0, len(data), size))


def decrypt_word_streams(main, table, data, password):
    """The three streams of a locked Word document, without the mark that says that they are locked."""
    flags, check, key = struct.unpack_from("<H2xH2s", main, 10)
    is_before_word_97 = int.from_bytes(main[2:4], "little") < _WORD_VERSION_97
    if is_before_word_97 or flags & _WORD_FLAG_XOR_OBFUSCATED:
        key_bytes = xor_obfuscation_key(password, key, check)
        # A byte that is zero, or would become zero, stays as it is.
        translations = [bytes(value if value in {0, key_byte} else value ^ key_byte for value in range(256))
                        for key_byte in key_bytes]

        def decrypt_stream(stream):
            output = bytearray(stream)
            for index, translation in enumerate(translations):
                output[index::16] = stream[index::16].translate(translation)
            return bytes(output)
    else:
        key_info_size = int.from_bytes(main[14:18], "little")
        key_of_block = rc4_key_function(table[:key_info_size], password)

        def decrypt_stream(stream):
            return decrypt_rc4_blocks(stream, _WORD_BLOCK_BYTES, key_of_block)
    clear_size = _WORD_95_CLEAR_HEADER_BYTES if is_before_word_97 else _WORD_CLEAR_HEADER_BYTES
    high_flags = bytes([main[_WORD_HIGH_FLAGS_OFFSET] & ~_WORD_HIGH_FLAG_ENCRYPTED])
    header = main[:_WORD_HIGH_FLAGS_OFFSET] + high_flags + main[_WORD_HIGH_FLAGS_OFFSET + 1:clear_size]
    return header + decrypt_stream(main)[clear_size:], decrypt_stream(table), decrypt_stream(data)


# The modern packages ------------------------------------------------------------------------------------------


def _hash_password(digest, salt, password, rounds):
    value = digest(salt + _encode_password(password)).digest()
    for round_number in range(rounds):
        value = digest(round_number.to_bytes(4, "little") + value).digest()
    return value


def _prepare_standard_decryption(info, password, fixed_passwords):
    """(function that decrypts a segment, None) for a package of Office 2007, which has no integrity check."""
    cipher, _, salt, check = _parse_encryption_header(info)
    key_size = _AES_KEY_SIZE_BY_CIPHER.get(cipher)
    if key_size is None:
        raise UnsupportedSource(UNKNOWN_ENCRYPTION_MESSAGE)

    def find_key(candidate):
        password_hash = _hash_password(sha1, salt, candidate, _STANDARD_HASH_ROUNDS)
        value = sha1(password_hash + bytes(4)).digest().ljust(64, b"\0")
        key = b"".join(sha1(bytes(byte ^ mask for byte in value)).digest() for mask in (0x36, 0x5C))[:key_size]
        decrypted_check = _decrypt_aes(key, check)
        return key if sha1(decrypted_check[:16]).digest() == decrypted_check[16:36] else None
    key = _try_passwords(password, find_key, fixed_passwords)
    return lambda _, content: _decrypt_aes(key, content), None


@dataclass
class _AgileSettings:
    """How one of the two encryptions works: that of the data, or that of its key."""
    digest: object  # a hash function of hashlib
    salt: bytes
    key_size: int  # in bytes


def _parse_agile_settings(element):
    digest = _HASH_BY_NAME.get(element.get("hashAlgorithm", "").replace("-", ""))
    salt, key_size = b64decode(element.get("saltValue")), int(element.get("keyBits")) // 8
    cipher = element.get("cipherAlgorithm"), element.get("cipherChaining")
    if digest is None or key_size not in _AES_KEY_SIZE_BY_CIPHER.values() or cipher != ("AES", "ChainingModeCBC"):
        raise UnsupportedSource(UNKNOWN_ENCRYPTION_MESSAGE)
    if len(salt) > 65536:  # it goes into the hash of every segment
        raise UnsupportedSource(DAMAGED_MESSAGE)
    return _AgileSettings(digest, salt, key_size)


def _fit_length(value, size):
    """The start of a hash, or the whole with as much padding as the format asks for."""
    return value[:size].ljust(size, b"\x36")


def _find_agile_key(encrypted_key, password, fixed_passwords):
    """The key of the data, from the element that holds it locked with the password."""
    settings = _parse_agile_settings(encrypted_key)
    digest = settings.digest
    rounds = int(encrypted_key.get("spinCount"))
    if not 0 <= rounds <= _MAX_HASH_ROUNDS:
        raise UnsupportedSource(UNKNOWN_ENCRYPTION_MESSAGE)
    check, check_hash, locked_key = (b64decode(encrypted_key.get("encrypted" + name))
                                     for name in ("VerifierHashInput", "VerifierHashValue", "KeyValue"))

    def find_key(candidate):
        if candidate != password:
            shared_usage["fixed password rounds"] += rounds
            if (rounds > _MAX_FIXED_PASSWORD_ROUNDS
                    or shared_usage["fixed password rounds"] > _MAX_FIXED_PASSWORD_ROUNDS_IN_ALL):
                return None
        password_hash = _hash_password(digest, settings.salt, candidate, rounds)

        def decrypt_secret(content, purpose):
            key = _fit_length(digest(password_hash + purpose).digest(), settings.key_size)
            return _decrypt_aes(key, content, _fit_length(settings.salt, 16))
        salt_size = int(encrypted_key.get("saltSize"))
        expected_hash = digest(decrypt_secret(check, _PURPOSE_CHECK)[:salt_size]).digest()
        if expected_hash != decrypt_secret(check_hash, _PURPOSE_CHECK_HASH)[:len(expected_hash)]:
            return None
        return decrypt_secret(locked_key, _PURPOSE_KEY)
    return _try_passwords(password, find_key, fixed_passwords)


def _prepare_agile_decryption(info, password, fixed_passwords):
    """(function that decrypts a segment, function that tells whether the package is as Office left it or None).

    For the packages of Office 2010 and later.
    """
    from lxml import etree
    root = etree.fromstring(info[8:], etree.XMLParser(resolve_entities=False, no_network=True))
    encrypted_key = root.find(_PASSWORD_ENCRYPTED_KEY)
    if encrypted_key is None:
        raise UnsupportedSource(RIGHTS_MANAGED_MESSAGE)
    key_data, integrity = root.find("{*}keyData"), root.find("{*}dataIntegrity")
    key = _find_agile_key(encrypted_key, password, fixed_passwords)
    settings = _parse_agile_settings(key_data)
    digest, key = settings.digest, key[:settings.key_size]

    def decrypt_segment(salt_suffix, content):
        """Salt suffix: the number of the segment as bytes, or the purpose of another secret."""
        return _decrypt_aes(key, content, _fit_length(digest(settings.salt + salt_suffix).digest(), 16))

    def is_unchanged(package):
        import hmac
        hmac_key, expected_hmac = (
            decrypt_segment(purpose, b64decode(integrity.get("encryptedHmac" + name)))[:digest().digest_size]
            for purpose, name in ((_PURPOSE_HMAC_KEY, "Key"), (_PURPOSE_HMAC, "Value")))
        return hmac.digest(hmac_key, package, digest) == expected_hmac
    return decrypt_segment, is_unchanged if integrity is not None else None


def _write_decrypted_package(package, decrypt_segment, path):
    """Write the decrypted package, whose real size stands in its first eight bytes."""
    size, = struct.unpack_from("<Q", package)
    with path.open("w+b") as output:
        for segment_number, offset in enumerate(range(8, len(package) - 15, _SEGMENT_BYTES)):
            segment = package[offset:offset + _SEGMENT_BYTES]
            whole_blocks = segment[:len(segment) // 16 * 16]
            output.write(decrypt_segment(segment_number.to_bytes(4, "little"), whole_blocks))
        output.truncate(min(size, output.tell()))
        output.seek(0)
        if output.read(2) != b"PK":
            raise UnsupportedSource(DAMAGED_MESSAGE)


def decrypt_package(source, folder, password):
    """(the package inside a locked .docx, .xlsx or .pptx as a file in ``folder``, notes for the user)"""
    path = folder / ("unlocked" + source.suffix.lower())
    try:
        with open_compound_file(str(source)) as container:
            info, package = (container.openstream(name).read() for name in ("EncryptionInfo", "EncryptedPackage"))
        version, kind = struct.unpack_from("<HH", info)
        if len(info) > _MAX_INFO_BYTES:
            raise UnsupportedSource(DAMAGED_MESSAGE)
        is_agile = (version, kind) == (4, _KIND_AGILE)
        is_standard = kind == _KIND_STANDARD and 2 <= version <= 4
        if not is_agile and not is_standard:
            raise UnsupportedSource(UNKNOWN_ENCRYPTION_MESSAGE)
        # One fixed password and not both: each may take a second on an old computer.
        fixed_passwords = (_FIXED_PASSWORD_BY_SUFFIX.get(path.suffix[:2]),)
        prepare_decryption = _prepare_agile_decryption if is_agile else _prepare_standard_decryption
        decrypt_segment, is_unchanged = prepare_decryption(info, password, fixed_passwords)
        _write_decrypted_package(package, decrypt_segment, path)
        return path, [] if is_unchanged is None or is_unchanged(package) else [REPAIRED_WARNING]
    except (UnsupportedSource, MemoryError):
        raise
    except Exception as exc:  # olefile, lxml and damaged numbers fail in many ways
        if getattr(exc, "errno", None):  # the disk is full
            raise
        raise UnsupportedSource(DAMAGED_MESSAGE) from exc
