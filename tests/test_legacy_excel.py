"""Excel 97-2003 and XML Spreadsheet 2003 workbooks, written here record by record."""
from hashlib import md5, sha1
from io import BytesIO
from struct import pack, unpack, unpack_from
from zipfile import ZipFile

import pytest
import xlsxwriter
from compound_file import compound_file
from PIL import Image

from document_converter.converters.excel_formulas import convert_r1c1_formula
from document_converter.converters.legacy_excel import OldWorkbook, OldSheet, _write_workbook
from document_converter.converters.office_package import DAMAGED_MESSAGE, PASSWORD_NEEDED_MESSAGE
from document_converter.converters.cell_format import format_number
from document_converter.converters.xls_encryption import _apply_rc4
from document_converter.core.models import UnsupportedSource
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter


def convert(path, **options):
    return ConverterRouter(options=ConversionOptions(metadata_mode="omit", **options)).convert(path)


def rec(kind, body=b""):
    return pack("<HH", kind, len(body)) + body


def text(value, width=2):
    wide = not value.isascii()
    return len(value).to_bytes(width, "little") + bytes([wide]) + value.encode("utf-16-le" if wide else "ascii")


def bof(kind):
    return rec(0x809, pack("<HHHHII", 0x600, kind, 0, 0, 0, 0))


def formula(row, column, value, tokens, style=0):
    result = pack("<d", value) if isinstance(value, float) else value
    return rec(6, pack("<HHH", row, column, style) + result + bytes(6) + pack("<H", len(tokens)) + tokens)


def workbook(sheets, texts=(), extra=b"", formats=(), sst=None):
    """The stream of a workbook: sheets as (name, state, records), cell styles as (number, format)."""
    styles = b"".join(rec(0x41E, pack("<H", number) + text(name)) for number, name in formats)
    styles += b"".join(rec(0xE0, pack("<HH", 0, number) + bytes(16)) for number in (0, *(number for number, _ in formats)))
    sst = rec(0xFC, pack("<II", len(texts), len(texts)) + b"".join(map(text, texts))) if sst is None else sst
    head, tail = bof(5) + extra + styles, sst + rec(0x0A)
    bodies = [bof(0x10) + records + rec(0x0A) for _, _, records in sheets]
    start = len(head) + len(tail) + sum(12 + len(text(name, 1)) - 2 for name, _, _ in sheets)
    entries = b""
    for (name, state, _), body in zip(sheets, bodies):
        entries += rec(0x85, pack("<IBB", start, state, 0) + text(name, 1))
        start += len(body)
    return head + entries + tail + b"".join(bodies)


def save(path, stream):
    path.write_bytes(compound_file({"Workbook": stream}))
    return path


def label(row, column, number):
    return rec(0xFD, pack("<HHHI", row, column, 0, number))


def number(row, column, value, style=0):
    return rec(0x203, pack("<HHHd", row, column, style, value))


def test_a_hidden_first_sheet_is_skipped_with_a_word(tmp_path):
    source = save(tmp_path / "a.xls", workbook([("Secret", 1, label(0, 0, 0)), ("Data", 0, label(0, 0, 1))], ["hidden", "Words"]))
    result = convert(source)
    assert result.markdown == "## Data\n\nWords\n" and result.warnings == ("Hidden worksheet skipped: Secret",)


def test_xls_values_formats_links_notes_and_hidden_parts(tmp_path):
    url = "https://example.org/a".encode("utf-16-le") + b"\0\0"
    link = (pack("<4H", 1, 1, 0, 0) + bytes(16) + pack("<II", 2, 3)
            + bytes.fromhex("e0c9ea79f9bace118c8200aa004ba90b") + pack("<I", len(url)) + url)
    records = (label(0, 0, 0) + label(0, 1, 1) + label(1, 0, 2) + number(1, 1, 45000.0, 1)
               + rec(0x27E, pack("<HHHI", 2, 0, 2, 1250 << 2 | 3)) + rec(0x205, pack("<HHHBB", 2, 1, 0, 1, 0))
               + rec(0x205, pack("<HHHBB", 3, 0, 0, 42, 1)) + label(3, 1, 3) + rec(0x1B8, link)
               + rec(0x208, pack("<8H", 4, 0, 0, 0, 0, 0, 0x20, 0)) + label(4, 0, 4)
               + rec(0x5D, pack("<HHHHH", 0x15, 18, 0x19, 7, 0) + bytes(12))
               + rec(0x1B6, pack("<HH6xHH4x", 0, 0, 5, 0)) + rec(0x3C, b"\0Hello") + rec(0x1C, pack("<HHHH", 2, 0, 0, 7) + text("Rina")))
    path = save(tmp_path / "book.xls", workbook(
        [("Data", 0, records), ("Secret", 1, label(0, 0, 4))],
        ["Név", "<b>| x", "Link", "[a](javascript:alert(1))", "hidden"], formats=[(164, "yyyy\\-mm\\-dd"), (165, '"Rp "0.00')]))
    result = convert(path)
    assert "| Név | \\<b>\\| x |" in result.markdown
    assert "| [Link](<https://example.org/a>) | 2023-03-15 |" in result.markdown
    assert "| Rp 12.50 | TRUE |" in result.markdown
    assert "| #N/A | [a\\](javascript:alert(1)) |" in result.markdown
    assert "- A3 (Rina): Hello" in result.markdown
    assert "hidden" not in result.markdown
    assert "Hidden worksheet skipped: Secret" in result.warnings


def test_texts_go_on_in_the_next_record_with_another_width(tmp_path):
    first = pack("<II", 2, 2) + pack("<HB", 6, 0) + b"abc"
    path = save(tmp_path / "book.xls", workbook([("S", 0, label(0, 0, 0) + label(1, 0, 1))], sst=(
        rec(0xFC, first) + rec(0x3C, b"\1" + "déf".encode("utf-16-le") + text("next")))))
    assert "abcdéf\n\nnext\n" in convert(path).markdown


def test_numbers_of_footnotes_stay_raised(tmp_path):
    fonts = b"".join(rec(0x31, pack("<4HH", 200, 0, 0, 400, raised) + bytes(4) + text("Arial", 1)) for raised in (0, 0, 0, 0, 1))
    rich = pack("<HBH", 7, 8, 2) + b"1Data<b" + pack("<4H", 0, 5, 1, 0)  # font 5 is the fifth: there is no font 4
    sst = rec(0xFC, pack("<II", 2, 2) + rich + text("<r><</r>"))
    markdown = convert(save(tmp_path / "book.xls", workbook([("S", 0, label(0, 0, 0) + label(2, 0, 1))], extra=fonts, sst=sst))).markdown
    assert "<sup>1</sup>Data\\<b\n" in markdown and "\\<r><\\</r>" in markdown


def test_formulas_shared_array_other_sheets_and_unknown_ones(tmp_path):
    here = pack("<BHH", 0x01, 0, 1)
    shared = rec(0x4BC, pack("<HHBBBBH", 0, 1, 1, 1, 0, 2, 9) + bytes([0x4C]) + pack("<HH", 0, 0xC0FF) + b"\x1e\x02\0\x05")
    array = rec(0x221, pack("<HHBBHIH", 2, 2, 1, 1, 0, 0, 9) + pack("<BHHHH", 0x25, 0, 1, 0xC000, 0xC000))
    outside = pack("<BHHH", 0x3A, 0, 0, 0)
    records = (number(0, 0, 3.0) + formula(0, 1, 6.0, here) + shared + number(1, 0, 4.0) + formula(1, 1, 8.0, here)
               + formula(2, 1, 7.0, pack("<BHH", 0x01, 2, 1)) + array
               + formula(3, 0, b"\0\0\0\0\0\0\xff\xff", outside + b"\x17\2\0ab\x08") + rec(0x207, text("1ab"))
               + formula(4, 0, 9.0, b"\x18\0\0"))
    extra = rec(0x1AE, pack("<HH", 2, 0x401)) + rec(0x17, pack("<HHhh", 1, 0, 1, 1))
    result = convert(save(tmp_path / "book.xls", workbook([("One", 0, records), ("Two 2", 0, number(0, 0, 1.0))], extra=extra)))
    assert "| 3 | 6 |" in result.markdown and "| 4 | 8 |" in result.markdown and "- B1:B2: `=A1*2`" in result.markdown
    assert "- B3: `{=A1:A2}`" in result.markdown
    assert "- A4: `='Two 2'!$A$1&\"ab\"`" in result.markdown
    assert "| 9 |" in result.markdown
    assert any(warning.startswith("Some formulas could not be read") for warning in result.warnings)


def art(kind, body, flags=0):
    return pack("<HHI", flags, kind, len(body)) + body


def test_pictures_text_boxes_and_charts_stand_at_their_cell(tmp_path):
    picture = BytesIO()
    Image.new("RGB", (4, 4), "red").save(picture, "PNG")
    blip = art(0xF01E, bytes(17) + picture.getvalue(), 0x6E00)
    group = rec(0xEB, art(0xF000, art(0xF001, art(0xF007, bytes(36) + blip), 15), 15))

    def shape(row, column, options=b""):
        return art(0xF004, art(0xF00B, options, len(options) // 6 << 4 | 3) + art(0xF010, pack("<9H", 0, column, 0, row, 0, 0, 0, 0, 0))
                   + art(0xF011, b""), 15)

    def obj(kind):
        return rec(0x5D, pack("<HHHHH", 0x15, 18, kind, kind, 0) + bytes(12))

    def title(link, value):
        return rec(0x1025) + rec(0x1033) + rec(0x100D, b"\0\0" + text(value, 1)) + rec(0x1027, pack("<HHH", link, 0, 0)) + rec(0x1034)

    chart = (bof(0x20) + title(2, "Units") + rec(0x1003) + rec(0x1033) + rec(0x100D, b"\0\0" + text("North", 1))
             + rec(0x1051, pack("<BBHHHBHHHH", 1, 2, 0, 0, 9, 0x25, 0, 3, 1, 1)) + rec(0x1034) + title(1, "Sales") + rec(0x0A))
    records = (number(0, 0, 1.0) + rec(0xEC, shape(4, 2, pack("<HI", 0x104, 1))) + obj(8) + rec(0xEC, shape(6, 1)) + obj(5) + chart
               + rec(0xEC, shape(8, 0)) + obj(6) + rec(0x1B6, pack("<HH6xHH4x", 0, 0, 3, 0)) + rec(0x3C, b"\0Box"))
    markdown = convert(save(tmp_path / "book.xls", workbook([("S", 0, records)], extra=group))).markdown
    assert "Image anchored at C5:" in markdown and "data:image/png" in markdown
    assert "Chart anchored at B7: Sales; North; Units (data: `$B$1:$B$4`)\n\n" in markdown
    assert "- A9: Box" in markdown


def test_merged_cells_of_old_workbooks_span_their_columns(tmp_path):
    texts = ["Year", "Awards", "First", "Second"]
    records = (label(0, 0, 0) + label(0, 1, 1) + label(1, 1, 2) + label(1, 2, 3) + number(2, 0, 2003.0) + number(2, 1, 5.0) + number(2, 2, 6.0)
               + rec(0xE5, pack("<9H", 2, 0, 0, 1, 2, 0, 1, 0, 0)) + rec(0xE5, pack("<5H", 9, 0, 0, 0, 0)))  # the last one is damaged
    head = '<th rowspan="2">Year</th><th colspan="2">Awards</th>'
    assert head in convert(save(tmp_path / "book.xls", workbook([("S", 0, records)], texts))).markdown
    path = tmp_path / "export.xls"
    path.write_text('<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">'
                    '<Worksheet ss:Name="S"><Table><Row><Cell ss:MergeDown="1"><Data ss:Type="String">Year</Data></Cell>'
                    '<Cell ss:MergeAcross="1"><Data ss:Type="String">Awards</Data></Cell></Row><Row><Cell ss:Index="2"><Data ss:Type="String">First</Data></Cell>'
                    '<Cell><Data ss:Type="String">Second</Data></Cell></Row><Row><Cell><Data ss:Type="Number">2003</Data></Cell>'
                    '<Cell><Data ss:Type="Number">5</Data></Cell><Cell><Data ss:Type="Number">6</Data></Cell></Row></Table></Worksheet></Workbook>')
    assert head in convert(path).markdown


def rc4_lock(password, bits):
    """(encryption info, function for the key of a block): as Excel 97 writes it without ``bits``, else as a later one."""
    wide, salt, check = password.encode("utf-16-le"), bytes(range(16)), bytes(range(100, 116))
    digest = sha1 if bits else md5
    value = digest(salt + wide).digest() if bits else digest((digest(wide).digest()[:5] + salt) * 16).digest()[:5]

    def key(block):
        found = digest(value + pack("<I", block)).digest()[:(bits or 128) // 8]
        return found.ljust(16, b"\0") if bits == 40 else found
    check = _apply_rc4(key(0), check + digest(check).digest())
    if not bits:
        return pack("<HH", 1, 1) + salt + check, key
    header = pack("<8I", 0x24, 0, 0x6801, 0x8004, bits, 1, 0, 0) + "Provider\0".encode("utf-16-le")
    return pack("<HHII", 3, 2, 0x24, len(header)) + header + pack("<I", 16) + salt + check[:16] + pack("<I", 20) + check[16:], key


def xor_pad(numbers):
    """What the oldest method does to each of 16 bytes, for the password that Excel always uses."""
    filled = b"VelvetSweatshop\xbb"
    return [(value ^ numbers[index % 2]) >> 1 | (value ^ numbers[index % 2]) << 7 & 255 for index, value in enumerate(filled)]


def encrypted(stream, password, bits=None, xor_numbers=None):
    """The stream of a workbook that Excel encrypted with RC4, or with the oldest method when it gets ``xor_numbers``."""
    info, key = (xor_numbers, None) if xor_numbers else rc4_lock(password, bits)
    lock = rec(0x2F, pack("<H", 0 if xor_numbers else 1) + info)
    first = 4 + int.from_bytes(stream[2:4], "little")
    stream, output, at = stream[:first] + lock + stream[first:], b"", 0
    while at < len(stream):
        kind, size = unpack_from("<HH", stream, at)
        body = stream[at + 4:at + 4 + size]
        clear = size if kind in (0x809, 0x2F) else 4 if kind == 0x85 else 0
        if kind == 0x85:  # the sheet moves by the record that was put in
            body = pack("<I", unpack("<I", body[:4])[0] + len(lock)) + body[4:]
        if xor_numbers:  # the key starts at the end of the record
            pad = xor_pad(xor_numbers)
            locked = bytes((value >> 3 | value << 5 & 255) ^ pad[(at + 4 + size + index) % 16] for index, value in enumerate(body))
        else:
            padded = bytes(at + 4) + body
            locked = b"".join(_apply_rc4(key(start // 1024), padded[start:start + 1024]) for start in range(0, len(padded), 1024))[at + 4:]
        output += stream[at:at + 4] + body[:clear] + locked[clear:]
        at += 4 + size
    return output


@pytest.mark.parametrize("bits, xor_numbers", [(None, None), (40, None), (56, None), (128, None), (None, bytes.fromhex("59b30a9a"))])
def test_only_a_workbook_with_the_fixed_password_of_excel_opens(tmp_path, bits, xor_numbers):
    """Excel writes it into workbooks that are only protected against changes, and never asks for it."""
    assert _apply_rc4(b"Key", b"Plaintext").hex() == "bbf316e8d940af0ad3"  # a published example
    plain = workbook([("Data", 0, b"".join(label(row, 0, row % 2) for row in range(200))), ("Lain", 0, label(0, 0, 0))], ["open", "sesame"])
    expected = convert(save(tmp_path / "book.xls", plain))
    assert "sesame" in expected.markdown
    assert convert(save(tmp_path / "book.xls", encrypted(plain, "VelvetSweatshop", bits, xor_numbers))) == expected
    other = encrypted(plain, "another", bits, xor_numbers and b"\x4a\x51\x1a\xcc")
    with pytest.raises(UnsupportedSource) as caught:
        convert(save(tmp_path / "book.xls", other))
    assert str(caught.value) == PASSWORD_NEEDED_MESSAGE


@pytest.mark.parametrize("body", [b"", b"\1", b"\1\0\1\0\1\0", b"\1\0\2\0\2\0" + bytes(90), b"\1\0\3\0\3\0" + b"\xff" * 90, b"\0\0\1"])
def test_an_encryption_record_that_makes_no_sense_is_refused(tmp_path, body):
    stream = workbook([("S", 0, label(0, 0, 0))], ["secret"])
    with pytest.raises(UnsupportedSource) as caught:
        convert(save(tmp_path / "book.xls", stream[:20] + rec(0x2F, body) + stream[20:]))
    assert str(caught.value) in {DAMAGED_MESSAGE, PASSWORD_NEEDED_MESSAGE}


def test_damaged_workbooks_keep_what_can_be_read(tmp_path):
    stream = workbook([("S", 0, number(0, 0, 7.0) + rec(0x203, b"\1") + number(1, 0, 8.0) + number(2, 0, 9.0))])
    result = convert(save(tmp_path / "cut.xls", stream[:-10]))
    assert "| 7 |" in result.markdown and "| 8 |" in result.markdown
    assert any("damaged" in warning and warning.endswith("S") for warning in result.warnings)
    with pytest.raises(UnsupportedSource) as caught:
        convert(save(tmp_path / "broken.xls", bytes(600)))
    assert str(caught.value) == DAMAGED_MESSAGE


def test_excel_2_files_have_no_container(tmp_path):
    path = tmp_path / "old.xls"
    path.write_bytes(rec(9, pack("<HH", 2, 0x10)) + rec(0x1E, b"\7General") + rec(4, pack("<HH", 0, 0) + bytes(3) + b"\3abc")
                     + rec(2, pack("<HH", 1, 0) + bytes(3) + pack("<H", 12)) + rec(0x0A))
    assert "## old\n\n| abc |\n| --- |\n| 12 |" in convert(path).markdown


def test_too_many_cells_are_refused_with_a_reason(tmp_path):
    path = save(tmp_path / "book.xls", workbook([("S", 0, b"".join(number(row, 0, 1.0) for row in range(50)))]))
    with pytest.raises(UnsupportedSource, match="more than 40 cells"):
        convert(path, max_cells=10)


SPREADSHEET = ('<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"'
               ' xmlns:x="urn:schemas-microsoft-com:office:excel">{}</Workbook>')


def test_xml_spreadsheet_2003(tmp_path):
    path = tmp_path / "book.xls"
    path.write_text('<?xml version="1.0"?>' + SPREADSHEET.format(
        '<Styles><Style ss:ID="p"><NumberFormat ss:Format="Percent"/></Style></Styles><Worksheet ss:Name="A &amp; B"><Table>'
        '<Row><Cell><Data ss:Type="String">Tom & Ann</Data><Comment ss:Author="Rina"><Data>Check</Data></Comment></Cell>'
        '<Cell ss:Index="3" ss:HRef="https://example.org/"><Data ss:Type="String">Site</Data></Cell></Row>'
        '<Row ss:Index="3"><Cell ss:StyleID="p"><Data ss:Type="Number">0.125</Data></Cell>'
        '<Cell ss:Formula="=RC[-1]*R3C1"><Data ss:Type="Number">2</Data></Cell>'
        '<Cell><Data ss:Type="DateTime">2024-01-05T00:00:00.000</Data></Cell></Row></Table></Worksheet>'
        '<Worksheet ss:Name="Gone"><Table/><x:WorksheetOptions><x:Visible>SheetHidden</x:Visible></x:WorksheetOptions></Worksheet>'),
        encoding="utf-8")
    result = convert(path)
    assert "## A & B\n\n| Tom & Ann |  | [Site](<https://example.org/>) |" in result.markdown
    assert "| 12.50% | 2 | 2024-01-05 |" in result.markdown
    assert "- B3: `=A3*$A$3`" in result.markdown and "- A1 (Rina): Check" in result.markdown
    assert "Hidden worksheet skipped: Gone" in result.warnings


def test_r1c1_formulas():
    assert convert_r1c1_formula('SUM(R[-2]C:R[-1]C)&"RC"&RATE(R2)', 4, 1) == 'SUM(B3:B4)&"RC"&RATE($2:$2)'


@pytest.mark.parametrize(("data", "expected"), [
    (b"<b>Report</b><table><tr><td>a</td><td>b</td></tr></table>", "**Report**"),
    ("No;Nama;Harga\r\n1;Andr\xe9;2.500,00\r\n".encode("cp1252"), "| 1 | Andr\xe9 | 2.500,00 |"),
    ("No\tNama\r\n1\tAndr\xe9\r\n".encode("utf-16"), "| 1 | Andr\xe9 |"),
    (b'<ss:Workbook xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><ss:Worksheet ss:Name="S"><ss:Table><ss:Row><ss:Cell>'
     b'<ss:Data ss:Type="Number">12</ss:Data></ss:Cell></ss:Row></ss:Table></ss:Worksheet></ss:Workbook>', "## S\n\n12\n"),
])
def test_exports_of_web_applications(tmp_path, data, expected):
    path = tmp_path / "export.xls"
    path.write_bytes(data)
    assert expected in convert(path, encoding="auto").markdown


def test_control_characters_in_a_number_format_do_no_harm(tmp_path):
    path = save(tmp_path / "book.xls", workbook([("S", 0, number(0, 0, 2.5, 1))], formats=[(164, "0.00\x01")]))
    assert "2.50" in convert(path).markdown


def test_one_picture_in_many_places_stays_below_the_size_limit(tmp_path):
    image = BytesIO()
    Image.effect_noise((60, 60), 90).save(image, "PNG")
    book = OldWorkbook(ConversionOptions(max_uncompressed_bytes=2 * len(image.getvalue())))
    sheet = OldSheet("S")
    sheet.objects = [(row, 0, "picture", image.getvalue(), "Noise") for row in range(5)]
    book.sheets.append(sheet)
    _write_workbook(book, tmp_path / "book.xlsx")
    with ZipFile(tmp_path / "book.xlsx") as archive:
        assert archive.read("xl/drawings/drawing1.xml").count(b"Picture not included") == 3
    assert book.notes[0].startswith("3 picture(s) are damaged, too large")


def test_xlsx_shows_array_formulas_and_chart_sheets(tmp_path):
    path = tmp_path / "book.xlsx"
    with xlsxwriter.Workbook(str(path)) as book:
        sheet = book.add_worksheet("A")
        sheet.write_array_formula(0, 0, 0, 0, "{=SUM(B1:B2*2)}", None, 4)
        sheet.write_formula(2, 0, "=_xlfn.CONCAT(B1,B2)", None, "x")
        sheet.write_formula(3, 0, "=B1+1", book.add_format({"num_format": "yyyy-mm-dd"}), 45000)
        sheet.write_comment(3, 0, "Checked")
        chart = book.add_chart({"type": "bar"})
        chart.add_series({"name": "North", "values": "=A!$A$1:$A$1"})
        book.add_chartsheet("Picture").set_chart(chart)
    markdown = convert(path).markdown
    assert "- A1: `{=SUM(B1:B2*2)}`" in markdown
    assert "- A3: `=CONCAT(B1,B2)`" in markdown
    assert "| 2023-03-15 |" in markdown
    assert "- A4: Checked" in markdown
    assert "## Picture\n\nChart sheet: North" in markdown


def test_a_quoted_percent_sign_does_not_change_the_number():
    assert format_number("15.5", '0.0" %"') == "15.5 %"
