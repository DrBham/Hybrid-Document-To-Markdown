"""Office files that are locked with a password: opened with it, refused in plain words without it."""
from pathlib import Path
import struct
import traceback
from zipfile import ZIP_DEFLATED, ZipFile
import zlib

from docx import Document
from openpyxl import Workbook
from pptx import Presentation
import pytest

from compound_file import compound_file
from document_converter.converters import legacy_powerpoint, office_crypto, office_package
from document_converter.converters.office_package import RIGHTS_MANAGED_MESSAGE, DAMAGED_MESSAGE, PASSWORD_NEEDED_MESSAGE, REPAIRED_WARNING, UNKNOWN_ENCRYPTION_MESSAGE, WRONG_PASSWORD_MESSAGE
from document_converter.core.models import UnsupportedSource
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter
from document_converter.services.process_converter import ProcessConverter
from office_lock import agile, old_excel, old_slides, old_word, standard
from release_samples import VARIANTS
from test_legacy_excel import label, workbook
from test_legacy_powerpoint import FOOTER, deck, page, record, shape, text
from test_legacy_word import old, word
from test_office_variants_and_epub import rewrite

WORDS, PASSWORD = "Rencana kerja 2025", "Kunci \u00e9\u4e2d\U0001f511"


def convert(path, password=None, **options):
    return ConverterRouter(options=ConversionOptions(metadata_mode="omit", **options), password=password).convert(path)


def refusal(path, password=None):
    """The words for the user; the password is in no text of the whole chain of errors."""
    with pytest.raises(UnsupportedSource) as caught:
        convert(path, password)
    if password:
        assert password not in "".join(traceback.format_exception(caught.value)) + repr(caught.value.__dict__)
    return str(caught.value)


def package(folder, suffix=".docx"):
    """A small file of one of the modern formats."""
    plain = next(kind for kind, (_, others) in VARIANTS.items() if suffix == kind or suffix in others)
    path = folder / ("plain" + plain)
    if plain == ".docx":
        document = Document()
        document.add_heading(WORDS, 1)
    elif plain == ".xlsx":
        document = Workbook()
        document.active.append([WORDS, 7])
    else:
        document = Presentation()
        document.slides.add_slide(document.slide_layouts[5]).shapes.title.text = WORDS
    document.save(path)
    if suffix != plain:
        kind, others = VARIANTS[plain]
        path = folder / ("plain" + suffix)
        rewrite(folder / ("plain" + plain), path, lambda _, data: data.replace(kind.encode(), others[suffix].encode()))
    return path


@pytest.mark.parametrize("suffix, lock, look", [
    (".docx", agile, {}), (".docm", standard, {}), (".xlsx", agile, {"bits": 128, "name": "SHA1"}), (".xlsm", standard, {"bits": 256}),
    (".pptx", agile, {"bits": 192, "name": "SHA384"}), (".pptm", agile, {"name": "SHA256"}), (".ppsx", standard, {"bits": 192}),
    (".ppsm", agile, {"bits": 128})])
def test_modern_files_open_with_their_password(tmp_path, monkeypatch, suffix, lock, look):
    plain, path = package(tmp_path, suffix), tmp_path / ("a" + suffix)
    path.write_bytes(lock(plain.read_bytes(), PASSWORD, **look))
    (tmp_path / "work").mkdir()
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path / "work"))
    assert refusal(path) == PASSWORD_NEEDED_MESSAGE and refusal(path, "kunci") == refusal(path, "half a letter \ud83d") == WRONG_PASSWORD_MESSAGE
    result = convert(path, PASSWORD)
    assert WORDS in result.markdown and (result.markdown, result.warnings) == (convert(plain).markdown, ())
    assert result.source_path == path and result.source_format == suffix[1:]
    assert not [*(tmp_path / "work").iterdir()]  # the unlocked copy is gone


def test_the_check_of_a_lock_that_another_program_wrote(tmp_path):
    """Salt and check values of a published example for Office 2007; only they are known, so its content is damaged."""
    info = (struct.pack("<HHII8I", 3, 2, 0x24, 32, 0x24, 0, 0x660E, 0x8004, 128, 24, 0, 0) + struct.pack("<I", 16)
            + bytes.fromhex("e88266490c5bd1eebd2b4394e3f830ef 516f732e966fac17b1c5d7d8cc36c928 14000000"
                            "2b6168dabe2911ad2bd37c1746745c14d3cf1bb140a48f4e6f3d23880872b16a"))
    path = tmp_path / "a.docx"
    path.write_bytes(compound_file({"EncryptionInfo": info, "EncryptedPackage": bytes(5000)}))
    assert refusal(path, "Password1234_") == DAMAGED_MESSAGE and refusal(path, "password1234_") == WRONG_PASSWORD_MESSAGE


def small_deck(folder):
    """Two slides, each with a footer of its own master, and three pictures: with one digest, with two, and a compressed metafile."""
    bitmap = struct.pack("<IiiHHIIiiII", 40, 2, 2, 1, 24, 0, 16, 0, 0, 0, 0)
    drawing = (struct.pack("<IHhh", 5, 0x20B, 0, 0) + struct.pack("<IHhh", 5, 0x20C, 200, 400) + struct.pack("<IHhhhh", 7, 0x41B, 150, 300, 50, 50)
               + struct.pack("<IH", 3, 0))
    metafile = zlib.compress(struct.pack("<HHHIHIH", 1, 9, 0x300, 9 + len(drawing) // 2, 1, 7, 0) + drawing)
    stored = (record(0xF01F, bytes(17) + bitmap + b"\xff" * 16, instance=0x7A8) + record(0xF01F, bytes(33) + bitmap + b"\x99" * 16, instance=0x7A9)
              + record(0xF01B, bytes(50) + metafile, instance=0x216))
    places = [0, 8 + 17 + 56, 8 + 17 + 56 + 8 + 33 + 56]
    store = record(0x40B, record(0xF000, record(0xF001, *(record(0xF007, bytes(28) + struct.pack("<II", place, 0)) for place in places))))
    footer = record(0xFD9, record(0xFDA, bytes([0, 0, 32, 0])), instance=3)
    return deck(folder, page(shape(text(WORDS)), *(shape(properties=[(0x104, number + 1)], kind=75) for number in range(3)), master=90),
                page(shape(text("Dua")), master=91), document=store + footer, pictures=stored,
                master=[page(shape(text(words), placeholder=FOOTER), kind=0x3F8) for words in ("Kaki A", "Kaki B")])


@pytest.mark.parametrize("bits", [None, 40, 56, 128])
def test_old_files_open_with_their_password(tmp_path, bits):
    plain = word([WORDS + "\r", "Dua\r" * 400], data=b"data" * 300)
    sheet = workbook([("Data", 0, b"".join(label(row, 0, row % 2) for row in range(200))), ("Lain", 0, label(0, 0, 0))], [WORDS, "Dua"])
    for name, data, locked in (
            ("a.doc", plain, old_word(plain, PASSWORD, bits)),
            ("a.xls", compound_file({"Workbook": sheet}), compound_file({"Workbook": old_excel(sheet, PASSWORD, bits)})),
            *([("a.ppt", small_deck(tmp_path).read_bytes(), old_slides(small_deck(tmp_path).read_bytes(), PASSWORD, bits))] if bits else [])):
        path = tmp_path / name
        path.write_bytes(data)
        expected = convert(path)
        assert WORDS in expected.markdown
        path.write_bytes(locked)
        assert refusal(path) == PASSWORD_NEEDED_MESSAGE and refusal(path, "kunci") == WRONG_PASSWORD_MESSAGE
        assert convert(path, PASSWORD) == expected
    assert bits is None or expected.markdown.count("data:image/png") == 3 and "- Kaki A\n- Kaki B" in expected.markdown


def test_the_oldest_encryption_opens_too(tmp_path):
    plain = word([WORDS + "\r", "a\0\x01\r"])
    older = compound_file({"WordDocument": old(b"Word 95 says hi\r", 0x68)})
    sheet = workbook([("Data", 0, label(0, 0, 0))], [WORDS])
    for name, data, locked in (("a.doc", plain, old_word(plain)), ("b.doc", older, old_word(older)),
                               ("a.xls", compound_file({"Workbook": sheet}), compound_file({"Workbook": old_excel(sheet)}))):
        path = tmp_path / name
        path.write_bytes(data)
        expected = convert(path)
        path.write_bytes(locked)
        assert refusal(path) == PASSWORD_NEEDED_MESSAGE and refusal(path, "Abc") == WRONG_PASSWORD_MESSAGE
        assert refusal(path, "hof46xw2k7c") == WRONG_PASSWORD_MESSAGE  # the same check as "abc", and another number beside it
        assert convert(path, "abc") == expected


def test_the_fixed_passwords_of_office_are_tried_without_asking(tmp_path, monkeypatch):
    for suffix, lock, fixed in ((".pptx", standard, "/01Hannes Ruescher/01"), (".xlsx", agile, "VelvetSweatshop")):
        data, path = package(tmp_path, suffix).read_bytes(), tmp_path / ("a" + suffix)
        path.write_bytes(lock(data, fixed))
        assert WORDS in convert(path).markdown and WORDS in convert(path, "something else").markdown
    sheet = tmp_path / "a.xls"
    sheet.write_bytes(compound_file({"Workbook": old_excel(workbook([("Data", 0, label(0, 0, 0))], [WORDS]), "VelvetSweatshop")}))
    assert WORDS in convert(sheet).markdown
    document = tmp_path / "a.docx"
    document.write_bytes(agile(package(tmp_path).read_bytes(), "VelvetSweatshop"))
    assert refusal(document) == PASSWORD_NEEDED_MESSAGE  # Word has no such password, and each one costs time
    # Limits below the 1,000 rounds of this file: a file with more rounds than the real ones waits for the virus scanner.
    monkeypatch.setattr(office_crypto, "_MAX_FIXED_PASSWORD_ROUNDS", 999)
    assert refusal(path) == PASSWORD_NEEDED_MESSAGE
    assert WORDS in convert(path, "VelvetSweatshop").markdown
    monkeypatch.setattr(office_crypto, "_MAX_HASH_ROUNDS", 999)
    assert refusal(path, "VelvetSweatshop") == UNKNOWN_ENCRYPTION_MESSAGE


@pytest.mark.parametrize("old_text, new_text, words", [
    ('spinCount="1000"', 'spinCount="-1"', UNKNOWN_ENCRYPTION_MESSAGE), ('spinCount="1000"', "", DAMAGED_MESSAGE), ('keyBits="256"', 'keyBits="2147483640"', UNKNOWN_ENCRYPTION_MESSAGE),
    ('cipherAlgorithm="AES"', 'cipherAlgorithm="DES"', UNKNOWN_ENCRYPTION_MESSAGE), ("ChainingModeCBC", "ChainingModeCFB", UNKNOWN_ENCRYPTION_MESSAGE),
    ('hashAlgorithm="SHA512"', 'hashAlgorithm="WHIRLPOOL"', UNKNOWN_ENCRYPTION_MESSAGE), ("encryptedKeyValue=", "other=", DAMAGED_MESSAGE),
    ("p:encryptedKey", "encryptedKey", RIGHTS_MANAGED_MESSAGE), ('encryptedKeyValue="', 'encryptedKeyValue="AAAA', DAMAGED_MESSAGE),
    ('saltValue="', 'saltValue="' + "AAAA" * 30_000, DAMAGED_MESSAGE), ("</encryption>", "", DAMAGED_MESSAGE),
    ("</encryption>", "<a/>" * 17_000 + "</encryption>", DAMAGED_MESSAGE), ("<keyData", "<keyDatum", DAMAGED_MESSAGE)])
def test_a_lock_that_makes_no_sense_is_refused(tmp_path, old_text, new_text, words):
    path = tmp_path / "a.docx"
    path.write_bytes(agile(package(tmp_path).read_bytes(), PASSWORD, change=lambda info: info.replace(old_text, new_text)))
    assert refusal(path, PASSWORD) == words


def test_a_windows_without_the_cipher_says_so():
    with pytest.raises(UnsupportedSource, match=UNKNOWN_ENCRYPTION_MESSAGE):
        office_crypto._decrypt(bytes(16), b"", "RC5")


def test_what_no_password_opens_says_so(tmp_path):
    data, path = package(tmp_path).read_bytes(), tmp_path / "a.docx"
    for streams, words in (
            ({"EncryptedPackage": data, "\6DataSpaces/DataSpaceInfo/DRMEncryptedDataSpace": b"x"}, RIGHTS_MANAGED_MESSAGE),
            ({"WordDocument": bytes(600), "\tDRMContent": data}, RIGHTS_MANAGED_MESSAGE),
            ({"EncryptedPackage": data, "EncryptionInfo": struct.pack("<HHI", 4, 3, 0x10) + bytes(200)}, UNKNOWN_ENCRYPTION_MESSAGE),
            ({"EncryptedPackage": data, "EncryptionInfo": struct.pack("<HHIIIII", 3, 2, 4, 32, 4, 0, 0x6801) + bytes(200)}, UNKNOWN_ENCRYPTION_MESSAGE),
            ({"EncryptedPackage": data, "EncryptionInfo": struct.pack("<HHII", 3, 2, 0x24, 0xFFFFFFFF) + bytes(200)}, DAMAGED_MESSAGE),
            ({"EncryptedPackage": data, "EncryptionInfo": b"\4"}, DAMAGED_MESSAGE), ({"EncryptedPackage/a": data, "EncryptionInfo": bytes(99)}, DAMAGED_MESSAGE)):
        path.write_bytes(compound_file(streams))
        assert refusal(path) == refusal(path, PASSWORD) == words
    source = tmp_path / "a.doc"
    source.write_bytes(old(b"Word 2 says hi\r", 0x2D, flags=0x100))
    assert refusal(source, PASSWORD) == UNKNOWN_ENCRYPTION_MESSAGE
    for body in (b"", b"\1", b"\1\0\1\0\1\0", b"\1\0\2\0\2\0" + bytes(90), b"\1\0\3\0\3\0" + bytes(90)):
        source = tmp_path / "a.xls"
        stream = workbook([("S", 0, label(0, 0, 0))], [WORDS])
        source.write_bytes(compound_file({"Workbook": stream[:20] + struct.pack("<HH", 0x2F, len(body)) + body + stream[20:]}))
        assert refusal(source, PASSWORD) in {DAMAGED_MESSAGE, UNKNOWN_ENCRYPTION_MESSAGE}


def test_a_locked_package_is_checked_like_any_other(tmp_path):
    path, bomb = tmp_path / "a.docx", tmp_path / "bomb.zip"
    with ZipFile(bomb, "w", ZIP_DEFLATED) as archive:
        archive.writestr("word/document.xml", bytes(3_000_000))
    path.write_bytes(agile(bomb.read_bytes(), PASSWORD))
    with pytest.raises(UnsupportedSource, match="unpacks to more data"):
        convert(path, PASSWORD, max_uncompressed_bytes=1_000_000)
    path.write_bytes(agile(agile(package(tmp_path).read_bytes(), PASSWORD), PASSWORD))
    assert refusal(path, PASSWORD) == DAMAGED_MESSAGE  # no lock inside a lock
    path.write_bytes(agile(package(tmp_path, ".xlsx").read_bytes(), PASSWORD))
    result = convert(path, PASSWORD)
    assert WORDS in result.markdown and result.warnings == ("This .docx file holds .xlsx content and was read as .xlsx.",)


def test_a_stream_is_never_longer_than_its_file(tmp_path):
    """Ten sectors that go in a circle, and a length of 50 MB: two gigabytes would take the memory of the computer."""
    path, data = tmp_path / "a.xls", bytearray(compound_file({"Workbook": bytes(5120)}))
    struct.pack_into("<I", data, data.index("Workbook".encode("utf-16-le")) + 120, 50_000_000)
    struct.pack_into("<I", data, 512 * (struct.unpack_from("<I", data, 76)[0] + 1) + 4 * 9, 0)
    path.write_bytes(data)
    with office_package.open_compound_file(str(path)) as container:
        assert len(container.openstream("Workbook").read()) == len(data)


def test_a_changed_package_gets_a_note(tmp_path):
    path, plain = tmp_path / "a.docx", package(tmp_path)
    with ZipFile(plain, "a") as archive:
        archive.writestr("customXml/item9.bin", bytes(range(256)) * 40)  # stored as it is, where no reader looks
    locked = bytearray(agile(plain.read_bytes(), PASSWORD))
    place = plain.read_bytes().index(bytes(range(256)))
    first = int.from_bytes(locked[locked.index("EncryptedPackage".encode("utf-16-le")) + 116:][:4], "little")  # its first sector
    locked[512 * (first + 1) + 8 + place + 5000] ^= 1
    path.write_bytes(locked)
    result = convert(path, PASSWORD)
    assert WORDS in result.markdown and result.warnings == (REPAIRED_WARNING,)


def test_a_locked_presentation_cannot_unpack_without_end(tmp_path, monkeypatch):
    """Every record is opened on its own: thousands that start inside each other would take hours."""
    path = deck(tmp_path, *[page(shape(text(WORDS)))] * 49, objects=[record(0x3EE, bytes(4_000_000))])
    data = bytearray(path.read_bytes())
    entries = data.index(struct.pack("<HI", 0x1772, 8 * 51)) + 6  # the document, 49 slides and the object, which is the last
    inside, = struct.unpack_from("<I", data, entries + 8 * 50 + 4)
    for number in range(2, 48):  # all but the first and the last slide
        struct.pack_into("<I", data, entries + 8 * number + 4, inside + 8 * number)
    path.write_bytes(data)
    path.write_bytes(old_slides(path.read_bytes(), PASSWORD, 128))
    opened = []
    monkeypatch.setattr(legacy_powerpoint, "rc4_cipher", lambda key, data: opened.append(len(data)) or office_crypto.rc4_cipher(key, data))
    assert convert(path, PASSWORD).markdown.count(WORDS) >= 2
    assert sum(opened) < 2 * path.stat().st_size


def test_locked_files_inside_others_ask_nothing(tmp_path):
    from email.message import EmailMessage
    mail = EmailMessage()
    mail["Subject"], mail["From"] = "Surat", "rina@example.org"
    mail.set_content("Isi")
    for name, password in (("locked.docx", PASSWORD), ("fixed.xlsx", "VelvetSweatshop")):
        mail.add_attachment(agile(package(tmp_path, name[-5:]).read_bytes(), password), maintype="application", subtype="octet-stream", filename=name)
    path = tmp_path / "a.eml"
    path.write_bytes(mail.as_bytes())
    result = convert(path, PASSWORD)
    assert f"locked.docx: {PASSWORD_NEEDED_MESSAGE}" in result.warnings and result.markdown.count(WORDS) == 1


def test_the_passwords_that_nobody_typed_share_a_limit(tmp_path, monkeypatch):
    from email.message import EmailMessage
    monkeypatch.setattr(office_crypto, "_MAX_FIXED_PASSWORD_ROUNDS_IN_ALL", 1500)  # each of these files has 1,000 rounds
    mail = EmailMessage()
    mail.set_content("Isi")
    for name in ("a.xlsx", "b.xlsx"):
        mail.add_attachment(agile(package(tmp_path, ".xlsx").read_bytes(), "VelvetSweatshop"), maintype="application", subtype="octet-stream", filename=name)
    path = tmp_path / "a.eml"
    path.write_bytes(mail.as_bytes())
    for _ in range(2):  # the next document starts from nothing
        result = convert(path)
        assert result.markdown.count(WORDS) == 1 and f"b.xlsx: {PASSWORD_NEEDED_MESSAGE}" in result.warnings


def test_the_password_reaches_the_worker_for_office_files(tmp_path):
    path = tmp_path / "a.docx"
    path.write_bytes(agile(package(tmp_path).read_bytes(), PASSWORD))
    converter = ProcessConverter(scratch_root=tmp_path / "work")
    try:
        for password, words in ((None, PASSWORD_NEEDED_MESSAGE), ("kunci", WRONG_PASSWORD_MESSAGE)):
            with pytest.raises(Exception) as caught:
                converter.convert(path, password=password)
            assert str(caught.value) == words
        assert WORDS in converter.convert(path, password=PASSWORD).markdown
    finally:
        converter.close()
    assert not [found for found in Path(tmp_path / "work").rglob("*") if found.is_file()]
