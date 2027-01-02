"""Opens old Excel workbooks that are only protected against changes.

Excel encrypts such a workbook with a password of its own, always the same one, and opens it without a question. A
workbook that has a password of its owner is refused.
"""
from hashlib import md5, sha1
import struct

from ..core.models import UnsupportedSource
from .office_package import DAMAGED_MESSAGE, PASSWORD_NEEDED_MESSAGE

_EXCEL_PASSWORD = "VelvetSweatshop".encode("utf-16-le")

# The oldest method stores two numbers that stand for the password, and changes each byte of the file with one of 16 key
# bytes. These are the numbers and the key bytes of Excel's own password.
_XOR_PASSWORD_NUMBERS = bytes.fromhex("59b30a9a")
_XOR_KEY_BYTES = bytes.fromhex("876b9ae21ee305621e699660986e9404")

_RC4_BLOCK_BYTES = 1024  # each block of this size has a key of its own


def xor_key_bytes(password_numbers):
    """The 16 key bytes of the oldest method, when the numbers in the file are those of Excel's own password."""
    if password_numbers != _XOR_PASSWORD_NUMBERS:
        raise UnsupportedSource(PASSWORD_NEEDED_MESSAGE)
    return _XOR_KEY_BYTES


def decrypt_rc4_stream(data, encryption_info):
    """The data of a workbook that Excel 97 or later encrypted with its own password."""
    key_of_block = _find_rc4_key_function(encryption_info)
    return b"".join(_apply_rc4(key_of_block(offset // _RC4_BLOCK_BYTES), data[offset:offset + _RC4_BLOCK_BYTES])
                    for offset in range(0, len(data), _RC4_BLOCK_BYTES))


def _find_rc4_key_function(info):
    """The function that gives the key of each numbered block."""
    if len(info) < 52:
        raise UnsupportedSource(DAMAGED_MESSAGE)
    if info[:4] == b"\1\0\1\0":  # Excel 97
        digest, key_bytes, salt, encrypted_check = md5, 16, info[4:20], info[20:52]
        password_hash = md5((md5(_EXCEL_PASSWORD).digest()[:5] + salt) * 16).digest()[:5]
    else:  # a header that names the cipher; behind it stand the salt and the encrypted check
        header_size, = struct.unpack_from("<I", info, 8)
        key_bits, = struct.unpack_from("<I", info, 28)
        check_start = 12 + header_size
        salt = info[check_start + 4:check_start + 20]
        encrypted_check = info[check_start + 20:check_start + 36] + info[check_start + 40:check_start + 60]
        digest, key_bytes = sha1, min(key_bits, 128) // 8 or 5
        password_hash = sha1(salt + _EXCEL_PASSWORD).digest()

    def key_of_block(block_number):
        key = digest(password_hash + block_number.to_bytes(4, "little")).digest()[:key_bytes]
        return key + bytes(11) if key_bytes == 5 else key  # Windows fills a key of 40 bits up with zeros

    check = _apply_rc4(key_of_block(0), encrypted_check)
    if digest(check[:16]).digest() != check[16:]:
        raise UnsupportedSource(PASSWORD_NEEDED_MESSAGE)
    return key_of_block


def _apply_rc4(key, data):
    """Data encrypted or decrypted with RC4, where both are the same."""
    state, j = list(range(256)), 0
    for i in range(256):
        j = (j + state[i] + key[i % len(key)]) & 255
        state[i], state[j] = state[j], state[i]
    output, i, j = bytearray(), 0, 0
    for byte in data:
        i = (i + 1) & 255
        j = (j + state[i]) & 255
        state[i], state[j] = state[j], state[i]
        output.append(byte ^ state[(state[i] + state[j]) & 255])
    return bytes(output)
