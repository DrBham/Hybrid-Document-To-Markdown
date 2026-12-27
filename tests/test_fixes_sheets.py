"""What Excel, WPS Office and LibreOffice show in a sheet and around it: pictures in cells, newer charts, struck text, page texts."""
from io import BytesIO
import json
import re
from struct import pack
import time
from zipfile import ZIP_DEFLATED, ZipFile

from compound_file import compound_file
from PIL import Image
import pytest
import xlsxwriter

from document_converter.converters.cell_format import number_text
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter

OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NEWER_CHART = "http://schemas.microsoft.com/office/drawing/2014/chartex"
DRAWING = ('xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
           f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{OFFICE}"')
OPEN = " ".join(f'xmlns:{prefix}="urn:oasis:names:tc:opendocument:xmlns:{path}:1.0"' for prefix, path in {
    "office": "office", "style": "style", "text": "text", "table": "table", "number": "datastyle"}.items()) + (
    ' xmlns:xlink="http://www.w3.org/1999/xlink"')


def convert(path, **options):
    return ConverterRouter(options=ConversionOptions(**{"metadata_mode": "omit", **options})).convert(path)


def workbook(path, fill, change=None):
    """A workbook whose first sheet ``fill(sheet, book)`` writes; ``change({part: bytes})`` edits the package."""
    with xlsxwriter.Workbook(str(path)) as book:
        fill(book.add_worksheet("Data"), book)
    if change:
        with ZipFile(path) as archive:
            parts = {name: archive.read(name) for name in archive.namelist()}
        change(parts)
        with ZipFile(path, "w", ZIP_DEFLATED) as archive:
            for name, data in parts.items():
                archive.writestr(name, data)
    return path


def open_sheet(path, cells, styles="", pages="", copies=1):
    """An OpenDocument sheet with one row, or several copies of it."""
    sheet = f'<table:table table:name="Data"><table:table-row>{cells}</table:table-row></table:table>'
    with ZipFile(path, "w", ZIP_DEFLATED) as archive:
        archive.writestr("content.xml", f"<office:document-content {OPEN}><office:automatic-styles>{styles}</office:automatic-styles>"
                         f"<office:body><office:spreadsheet>{sheet * copies}</office:spreadsheet></office:body></office:document-content>")
        archive.writestr("styles.xml", f"<office:document-styles {OPEN}><office:master-styles>{pages}</office:master-styles></office:document-styles>")
    return path


def picture(colour):
    data = BytesIO()
    Image.new("RGB", (30, 30), colour).save(data, "PNG")
    return data


def relations(*entries):
    return ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + "".join(
        f'<Relationship Id="{name}" Type="{kind}" Target="{target}"/>' for name, kind, target in entries) + "</Relationships>").encode()


def newer_graphic(parts, content, fallback):
    """Put a graphic that Excel 2007 does not know in the place of the first drawing; it shows the text ``fallback`` there."""
    start = parts["xl/drawings/drawing1.xml"].partition(b"<xdr:sp ")[0].decode()
    parts["xl/drawings/drawing1.xml"] = (
        start + '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x">'
        f'<xdr:graphicFrame xmlns:r="{OFFICE}"><a:graphic>{content}</a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp><xdr:txBody>'
        f"<a:p><a:r><a:t>{fallback}</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/>"
        "</xdr:twoCellAnchor></xdr:wsDr>").encode()


def newer_chart(parts, names, numbers):
    """The same with a chart of Excel 2016; ``names`` and ``numbers`` are (range, {number of a point: value})."""
    def side(tag, cells, points):
        stored = "".join(f'<cx:pt idx="{place}">{value}</cx:pt>' for place, value in points.items())
        return f"<cx:{tag}><cx:f>{cells}</cx:f>" + (f'<cx:lvl ptCount="3">{stored}</cx:lvl>' if points else "") + f"</cx:{tag}>"

    newer_graphic(parts, f'<a:graphicData uri="{NEWER_CHART}"><cx:chart xmlns:cx="{NEWER_CHART}" r:id="rId1"/></a:graphicData>',
                  "This chart isn't available in your version of Excel.")
    parts["xl/drawings/_rels/drawing1.xml.rels"] = relations(
        ("rId1", "http://schemas.microsoft.com/office/2014/relationships/chartEx", "../charts/chartEx1.xml"))
    parts["xl/charts/chartEx1.xml"] = (
        f'<cx:chartSpace xmlns:cx="{NEWER_CHART}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><cx:chartData><cx:data id="0">'
        + side("strDim", *names) + side("numDim", *numbers) + "</cx:data></cx:chartData><cx:chart><cx:title><cx:tx><cx:rich>"
        "<a:p><a:r><a:t>Net income</a:t></a:r></a:p></cx:rich></cx:tx></cx:title></cx:chart></cx:chartSpace>").encode()


def old_workbook(path, version, header, footer):
    """A workbook of Excel 97 (8) or 95 (5) with the number 5 and these records for its page."""
    def record(kind, body=b""):
        return pack("<HH", kind, len(body)) + body

    def start(kind):
        return record(0x809, pack("<HHHH", 0x600 if version == 8 else 0x500, kind, 0, 0) + bytes(8 if version == 8 else 0))

    sheet = start(0x10) + record(0x14, header) + record(0x15, footer) + record(0x203, pack("<HHHd", 0, 0, 0, 5)) + record(0x0A)
    name = pack("<BB", 0, 0) + old_text("Data", 1, version)
    head = start(5) + record(0xE0, bytes(20 if version == 8 else 16))
    head += record(0x85, pack("<I", len(head) + len(name) + 12) + name) + record(0x0A)
    path.write_bytes(compound_file({"Workbook" if version == 8 else "Book": head + sheet}))
    return path


def old_text(value, width, version):
    return len(value).to_bytes(width, "little") + b"\0" * (version == 8) + value.encode()


def lines(result):
    return result.markdown.splitlines()


@pytest.mark.parametrize("mode", ["omit", "embedded"])
def test_a_picture_placed_in_a_cell_stands_with_the_name_of_its_cell(tmp_path, mode):
    def fill(sheet, _):
        sheet.write_row("A1", ["Item", "Photo"])
        for row, (name, colour) in enumerate((("Coffee", "red"), ("Tea", "blue"), ("Milk", "red")), 2):
            sheet.write(f"A{row}", name)
            sheet.embed_image(f"B{row}", f"{colour}.png", {"image_data": picture(colour)})

    result = convert(workbook(tmp_path / "a.xlsx", fill), metadata_mode=mode)
    assert {"| Coffee | [Picture] |", "| Tea | [Picture] |", "| Milk | [Picture] |"} <= set(lines(result))
    shown = dict(re.findall(r"^Image in (B\d):\n\n!\[[^\]]*\]\[([^\]]+)\]", result.markdown, re.M))
    assert set(shown) == {"B2", "B3", "B4"} and shown["B2"] == shown["B4"] != shown["B3"]
    assert not result.warnings and "# Embedded document images" not in result.markdown
    if mode == "embedded":  # the record of the cell says what the file has
        cells = json.loads(re.search(r"```json\n(.*?)\n```", result.markdown, re.S)[1])["cells"]
        assert next(cell for cell in cells if cell["cell"] == "B3")["xml_value"] == "#VALUE!"


def two_pictures(sheet, _):
    sheet.write_row("A1", ["Item", "Photo"])
    for row, (name, colour) in enumerate((("Coffee", "red"), ("Tea", "blue")), 2):
        sheet.write(f"A{row}", name)
        sheet.embed_image(f"B{row}", f"{colour}.png", {"image_data": picture(colour), "description": f"a {colour} cup"})
    sheet.write_row("A4", ["Milk", "none"])


def test_an_error_beside_pictures_in_cells_stays_an_error(tmp_path):
    def change(parts):
        name, values = "xl/richData/rdrichvaluestructure.xml", "xl/richData/rdrichvalue.xml"
        parts[name] = parts[name].replace(b"</rvStructures>", b'<s t="_error"><k n="errorType" t="i"/><k n="subType" t="i"/></s></rvStructures>')
        before, _, after = parts[values].rpartition(b'<rv s="0"><v>1</v>')
        parts[values] = before + b'<rv s="1"><v>0</v>' + after  # the kind of the error, not the number of a picture

    result = convert(workbook(tmp_path / "a.xlsx", two_pictures, change))
    assert {"| Coffee | [Picture] |", "| Tea | #VALUE! |"} <= set(lines(result))
    assert "Image in B2" in result.markdown and "Image in B3" not in result.markdown


def test_a_damaged_list_of_cell_pictures_costs_no_rows(tmp_path):
    def change(parts):
        parts["xl/richData/_rels/richValueRel.xml.rels"] = b"<Relationships><broken"

    result = convert(workbook(tmp_path / "a.xlsx", two_pictures, change))
    assert {"| Coffee | #VALUE! |", "| Tea | #VALUE! |", "| Milk | none |"} <= set(lines(result))
    assert any("damaged" in warning for warning in result.warnings)


def test_a_picture_in_a_cell_keeps_its_description(tmp_path):
    markdown = convert(workbook(tmp_path / "a.xlsx", two_pictures)).markdown
    assert "![Data — B2: a red cup]" in markdown and "![Data — B3: a blue cup]" in markdown


def test_a_picture_that_stands_in_many_cells_is_unpacked_once(tmp_path, monkeypatch):
    def fill(sheet, _):
        for row in range(60):
            sheet.write(row, 0, f"Item {row}")
            sheet.embed_image(row, 1, "red.png", {"image_data": picture("red")})

    path, read, seen = workbook(tmp_path / "a.xlsx", fill), ZipFile.read, []
    monkeypatch.setattr(ZipFile, "read", lambda self, name, *rest: seen.append(getattr(name, "filename", name)) or read(self, name, *rest))
    assert convert(path).markdown.count("Image in B") == 60
    assert sum("media/image" in name for name in seen) < 10


def test_a_picture_in_a_cell_of_wps_office(tmp_path):
    def fill(sheet, _):
        sheet.write_row("A1", ["Item", "Photo"])
        sheet.write("A2", "Coffee")
        sheet.write_formula("B2", '=_xlfn.DISPIMG("ID_1F",1)', None, '=DISPIMG("ID_1F",1)')

    def change(parts):
        parts["xl/media/image1.png"] = picture("green").getvalue()
        parts["xl/_rels/cellimages.xml.rels"] = relations(("rId1", OFFICE + "/image", "media/image1.png"))
        parts["xl/cellimages.xml"] = (
            f'<etc:cellImages xmlns:etc="http://www.wps.cn/officeDocument/2017/etCustomData" {DRAWING}><etc:cellImage><xdr:pic>'
            '<xdr:nvPicPr><xdr:cNvPr id="2" name="ID_1F" descr="a green cup"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/>'
            "</xdr:blipFill></xdr:pic></etc:cellImage></etc:cellImages>").encode()

    result = convert(workbook(tmp_path / "a.xlsx", fill, change))
    assert "| Coffee | [Picture] |" in lines(result) and "Image in B2:\n\n![Data — B2: a green cup]" in result.markdown
    assert not result.warnings


def test_a_chart_of_excel_2016_keeps_its_title_and_numbers(tmp_path):
    def fill(sheet, book):
        sheet.write("A1", "Summary")
        sheet.insert_textbox("D5", "replaced")
        hidden = book.add_worksheet("Sums")
        hidden.write_row("A1", ["Gross", 7750])
        hidden.hide()

    def change(parts):
        newer_chart(parts, ("Sums!$A$1:$A$2", {0: "Gross", 1: "Taxes"}), ("Sums!$B$1:$B$2", {0: 7750, 1: -880}))

    markdown = convert(workbook(tmp_path / "a.xlsx", fill, change)).markdown
    assert re.search(r"^Chart anchored at D5: Net income\b", markdown, re.M)
    assert "| Gross | 7750 |" in markdown and "| Taxes | -880 |" in markdown
    assert "isn't available" not in markdown and "Text boxes" not in markdown


def names_and_numbers(sheet, _):
    sheet.write_column("A1", ["Gross", "Taxes", "Interest"])
    sheet.write_column("B1", [7750, None, 120])
    sheet.insert_textbox("D5", "replaced")


@pytest.mark.parametrize("named", [False, True])
def test_a_chart_of_excel_2016_beside_its_numbers_names_their_cells(tmp_path, named):
    def change(parts):
        cells, places = ("Data!$A$1:$A$3", "Data!$B$1:$B$3"), ("_xlchart.v1.0", "_xlchart.v1.1")
        if named:  # Excel keeps the cells in hidden names and stores no points
            parts["xl/workbook.xml"] = parts["xl/workbook.xml"].replace(b"</sheets>", b"</sheets><definedNames>" + "".join(
                f'<definedName name="{name}" hidden="1">{area}</definedName>' for name, area in zip(places, cells)).encode() + b"</definedNames>")
            newer_chart(parts, (places[0], {}), (places[1], {}))
        else:
            newer_chart(parts, (cells[0], {0: "Gross", 1: "Taxes", 2: "Interest"}), (cells[1], {0: 7750, 2: 120}))

    markdown = convert(workbook(tmp_path / "a.xlsx", names_and_numbers, change)).markdown
    assert "Chart anchored at D5: Net income (data: `Data!$A$1:$A$3`, `Data!$B$1:$B$3`)" in markdown
    assert markdown.count("Interest") == 1 and "_xlchart" not in markdown


def test_a_chart_of_excel_2016_with_an_empty_point_keeps_each_number_at_its_name(tmp_path):
    def change(parts):
        newer_chart(parts, ("Gone!$A$1:$A$3", {0: "Sold", 1: "Lost", 2: "Found"}), ("Gone!$B$1:$B$3", {0: 41, 2: 43}))

    markdown = convert(workbook(tmp_path / "a.xlsx", names_and_numbers, change)).markdown
    assert "| Sold | 41 |" in markdown and "| Lost |  |" in markdown and "| Found | 43 |" in markdown


def test_the_sentence_that_stands_for_a_slicer_in_older_versions_is_left_out(tmp_path):
    def change(parts):
        slicer = "http://schemas.microsoft.com/office/drawing/2010/slicer"
        newer_graphic(parts, f'<a:graphicData uri="{slicer}"><s:slicer xmlns:s="{slicer}" name="City"/></a:graphicData>', "This shape represents a slicer.")

    markdown = convert(workbook(tmp_path / "a.xlsx", names_and_numbers, change)).markdown
    assert "| Interest | 120 |" in markdown and "slicer" not in markdown


def test_every_line_of_a_struck_cell_above_a_table_is_struck(tmp_path):
    def fill(sheet, book):
        struck = book.add_format({"font_strikeout": True})
        sheet.write("A1", "Cancelled: meeting\nmoved to Tuesday", struck)
        sheet.write_rich_string("A3", "still ", struck, "one\ntwo")
        sheet.write_row("A5", ["a", "b"])
        sheet.write_row("A6", [1, 2])

    shown = lines(convert(workbook(tmp_path / "a.xlsx", fill)))
    assert [line for line in shown if line][1:5] == ["<s>Cancelled: meeting</s>", "<s>moved to Tuesday</s>", "still <s>one</s>", "<s>two</s>"]


def test_only_the_beginning_of_a_text_has_the_struck_font_of_its_cell(tmp_path):
    def fill(sheet, book):
        struck, plain, bold = (book.add_format(look) for look in ({"font_strikeout": True}, {"font_size": 11}, {"bold": True}))
        sheet.write_row("A1", ["Item", "Price"])
        sheet.write("A2", "Coffee")
        sheet.write_rich_string("B2", "100", plain, " 80", struck)
        sheet.write("A3", "Tea")
        sheet.write_rich_string("B3", plain, "75", bold, " net", struck)

    assert lines(convert(workbook(tmp_path / "a.xlsx", fill)))[-2:] == ["| Coffee | <s>100</s> 80 |", "| Tea | 75 net |"]


def test_a_backslash_does_not_break_the_closing_tag_of_a_struck_text(tmp_path):
    def fill(sheet, book):
        sheet.write("A1", "D:\\old\\", book.add_format({"font_strikeout": True}))

    assert lines(convert(workbook(tmp_path / "a.xlsx", fill)))[-1] == r"<s>D:\old\\</s>"


def test_the_records_of_cells_say_what_the_file_has(tmp_path):
    def fill(sheet, book):
        two_pictures(sheet, book)
        sheet.write_rich_string("A5", book.add_format({"font_strikeout": True}), "100", " 80 ", book.add_format({"font_script": 1}), "a")

    markdown = convert(workbook(tmp_path / "a.xlsx", fill), metadata_mode="embedded").markdown
    cells = {cell["cell"]: cell for cell in json.loads(re.search(r"```json\n(.*?)\n```", markdown, re.S)[1])["cells"]}
    assert (cells["B2"]["type"], cells["B2"]["xml_type"]) == ("e", "e") and cells["A5"]["value"] == "100 80 a"


def test_struck_cells_and_parts_of_a_text_stay_struck(tmp_path):
    def fill(sheet, book):
        struck, raised = book.add_format({"font_strikeout": True}), book.add_format({"font_strikeout": True, "font_script": 1})
        sheet.write_row("A1", ["Item", "Price"])
        sheet.write("A2", "Coffee", struck)
        sheet.write("B2", 5, struck)
        sheet.write("A3", "Tea <b>")
        sheet.write_rich_string("B3", struck, "100", " 80 ", raised, "a")
        sheet.write("A4", "No <b>", struck)
        sheet.write("B4", 7)

    markdown = convert(workbook(tmp_path / "a.xlsx", fill)).markdown
    assert "| <s>Coffee</s> | <s>5</s> |" in markdown
    assert "| Tea \\<b> | <s>100</s> 80 <s><sup>a</sup></s> |" in markdown
    assert "| <s>No \\<b></s> | 7 |" in markdown
    assert not re.search("[\0-\x08]", markdown)


def test_a_doubled_ampersand_in_a_page_header_is_one_character(tmp_path):
    def fill(sheet, _):
        sheet.write("A1", "x")
        sheet.set_header('&L&"Arial,Bold"&12R&&D &KFF0000report&R&D')
        sheet.set_footer("&CPage &P of &N")

    markdown = convert(workbook(tmp_path / "a.xlsx", fill)).markdown
    assert re.findall(r"^- (?:Header|Footer): .*\b", markdown, re.M) == ["- Header: R&D report"]


def test_page_header_and_footer_of_an_open_document_sheet(tmp_path):
    pages = ('<style:master-page style:name="Default"><style:header><text:p>Research &amp; Design</text:p>'
             '<text:p><text:sheet-name>???</text:sheet-name></text:p></style:header><style:header-left style:display="false"><text:p>unseen</text:p>'
             "</style:header-left><style:footer><text:p>Printed by the office, <text:date>2024-02-01</text:date></text:p></style:footer></style:master-page>"
             '<style:master-page style:name="Other"><style:header><text:p>another page</text:p></style:header></style:master-page>')
    cells = '<table:table-cell office:value-type="string"><text:p>x</text:p></table:table-cell>'
    markdown = convert(open_sheet(tmp_path / "a.ods", cells, pages=pages)).markdown
    assert "- Header: Research & Design\n- Footer: Printed by the office," in markdown
    assert not re.search(r"\?\?\?|2024|unseen|another", markdown)
    plain = ('<style:master-page style:name="Default"><style:footer><text:p>Page <text:page-number>1</text:page-number></text:p>'
             "</style:footer></style:master-page>")
    assert "Footer" not in convert(open_sheet(tmp_path / "b.ods", cells, pages=plain)).markdown


@pytest.mark.parametrize("word", ["Página", "页面", "Страница", "Strona"])
def test_the_default_footer_of_other_languages_is_left_out(tmp_path, word):
    pages = (f'<style:master-page style:name="Default"><style:footer><text:p>{word} <text:page-number>1</text:page-number></text:p></style:footer>'
             "</style:master-page>")
    cells = '<table:table-cell office:value-type="string"><text:p>x</text:p></table:table-cell>'
    assert "Footer" not in convert(open_sheet(tmp_path / "a.ods", cells, pages=pages)).markdown


def test_a_very_long_page_header_is_not_repeated_in_full_for_every_sheet(tmp_path):
    pages = f'<style:master-page style:name="Default"><style:header><text:p>{"word " * 20_000}</text:p></style:header></style:master-page>'
    cells = '<table:table-cell office:value-type="string"><text:p>x</text:p></table:table-cell>'
    markdown = convert(open_sheet(tmp_path / "a.ods", cells, pages=pages, copies=10)).markdown
    assert markdown.count("- Header: word word") == 10 and len(markdown) < 100_000


def test_all_links_of_an_open_document_cell_are_kept(tmp_path):
    link = '<text:a xlink:href="{0}">{1}</text:a>'.format
    several = link("https://a.example/", "one") + " and " + link("https://b.example/", "https://b.example/") + " or " + link("../c.pdf", "three")
    cells = "".join(f'<table:table-cell office:value-type="string"><text:p>{text}</text:p></table:table-cell>'
                    for text in (several, link("https://d.example/", "alone"), link("https://e.example/", "sp") + link("https://e.example/", "lit")))
    markdown = convert(open_sheet(tmp_path / "a.ods", cells)).markdown
    assert "one (https://a.example/) and https://b.example/ or three (c.pdf)" in markdown
    assert "[alone](<https://d.example/>)" in markdown and "[split](<https://e.example/>)" in markdown


def test_dates_of_an_open_document_sheet_name_their_months_in_indonesian(tmp_path):
    styles = "".join(
        f'<number:date-style style:name="N{language}" number:language="{language}"><number:day/><number:text> </number:text>'
        '<number:month number:style="long" number:textual="true"/><number:text> </number:text><number:year number:style="long"/></number:date-style>'
        f'<style:style style:name="{language}" style:family="table-cell" style:data-style-name="N{language}"/>' for language in ("id", "en"))
    cells = "".join(f'<table:table-cell table:style-name="{language}" office:value-type="date" office:date-value="2024-02-01"/>' for language in ("id", "en"))
    assert "1 Februari 2024 | 1 February 2024" in convert(open_sheet(tmp_path / "a.ods", cells, styles)).markdown


def test_an_empty_page_header_of_an_old_workbook_is_no_damage(tmp_path):
    result = convert(old_workbook(tmp_path / "a.xls", 8, b"\0\0", b"\0\0"))  # some programs leave the byte with the flags out
    assert lines(result) == ["## Data", "", "5"] and not result.warnings


@pytest.mark.parametrize("version", [8, 5])
def test_page_header_and_footer_of_an_old_workbook(tmp_path, version):
    width = 2 if version == 8 else 1
    result = convert(old_workbook(tmp_path / "a.xls", version, *(old_text(value, width, version) for value in ("&LR&&D report&R&D", "&CPage &P"))))
    assert "- Header: R&D report" in result.markdown and "Footer" not in result.markdown
    assert not result.warnings


def test_a_csv_file_with_backslashes_before_its_quotes(tmp_path):
    path = tmp_path / "a.csv"
    path.write_text('"id","text","city"\n"1","she said \\"hello, you\\" twice","Oslo"\n"2","b","Rome"\n', encoding="utf-8")
    result = convert(path)
    assert lines(result)[2:] == ['| 1 | she said "hello, you" twice | Oslo |', "| 2 | b | Rome |"] and not result.warnings
    path.write_text('"id","folder"\n"1","C:\\temp\\"\n"2","D:\\new"\n', encoding="utf-8")  # here a backslash is only a backslash
    assert "| 2 | D:\\new |" in lines(convert(path))


def test_the_other_backslashes_of_a_csv_file_stay(tmp_path):
    path = tmp_path / "a.csv"
    path.write_text('"id","text","folder","city"\n"1","she said \\"hello, you\\" twice","C:\\temp\\new",\\N\n', encoding="utf-8")
    result = convert(path)
    assert lines(result)[2:] == ['| 1 | she said "hello, you" twice | C:\\temp\\new | \\N |'] and not result.warnings


def test_a_misplaced_quote_in_a_csv_file_with_backslashes_joins_no_rows(tmp_path):
    path = tmp_path / "a.csv"
    path.write_text('"id","folder","x"\n"1","C:\\temp\\","one"\n"2","5" pipe","two"\n"3","c","three"\n', encoding="utf-8")
    result = convert(path)
    assert [line.split(" | ")[-1] for line in lines(result)[2:]] == ["one |", "two |", "three |"]
    assert any("quotes in the CSV are misplaced" in warning for warning in result.warnings)
    path.write_text('"id","text"\n"1","word \\"a, b\\" end"\n"2","open\n"3","c"\n"4","d"\n', encoding="utf-8")
    result = convert(path)
    assert {'"2","open', '"3","c"'} <= set(lines(result)) and any("malformed" in warning for warning in result.warnings)


@pytest.mark.parametrize("zeros", [420, 390])
def test_a_number_written_with_hundreds_of_zeros_is_read_at_once(zeros):
    start = time.perf_counter()
    assert number_text("0" * zeros + "e1", "General") == "0"
    assert number_text("0" * zeros + "25", "0.00") == "25.00"
    assert time.perf_counter() - start < 2


def test_a_struck_line_of_spaces_takes_no_time(tmp_path):
    def fill(sheet, book):
        sheet.write("A1", "x\n" + " " * 30_000 + "\ny", book.add_format({"font_strikeout": True}))

    path = workbook(tmp_path / "a.xlsx", fill)
    start = time.perf_counter()
    assert "<s>y</s>" in convert(path).markdown
    assert time.perf_counter() - start < 2.5


def test_struck_and_raised_marks_close_in_the_right_order(tmp_path):
    def fill(sheet, book):
        sheet.write_rich_string("A1", "a", book.add_format({"font_strikeout": True, "font_script": 1}), "one\ntwo")

    assert [line for line in lines(convert(workbook(tmp_path / "a.xlsx", fill))) if line][1:] == [
        "a<s><sup>one</sup></s>", "<s><sup>two</sup></s>"]


@pytest.mark.parametrize("header, shown", [("&LDE 2025", True), ("&RSide AF", True), ("&CPágina &P de &N", False)])
def test_a_page_header_with_a_country_code_is_no_page_number(tmp_path, header, shown):
    def fill(sheet, _):
        sheet.write("A1", 1)
        sheet.set_header(header)

    assert ("Header: " in convert(workbook(tmp_path / "a.xlsx", fill)).markdown) == shown


# Struck, raised and lowered text in the older formats; "old 5" and "m2" have such a part, "gone" and 7 a struck cell.
OLD_LOOKS = ["| <s>gone</s> | <s>old</s> 5 | m<sup>2</sup> | <s>7</s> |"]


def record(kind, body=b""):
    return pack("<HH", kind, len(body)) + body


def long_record(kind, body=b""):
    return bytes([kind & 0x7F | 0x80, kind >> 7, len(body) & 0x7F | 0x80, len(body) >> 7]) + body


def wide(value):
    return pack("<I", len(value)) + value.encode("utf-16-le")


def test_struck_and_raised_text_of_an_xls(tmp_path):
    def font(flags=0, script=0):
        return record(0x31, pack("<HHHHH", 200, flags, 0, 400, script) + bytes(4) + b"\1\0A")

    def runs(value, *starts):
        return pack("<HBH", len(value), 8, len(starts)) + value.encode() + b"".join(pack("<HH", *start) for start in starts)

    def start(kind):
        return record(0x809, pack("<HHHHII", 0x600, kind, 0, 0, 0, 0))

    texts = pack("<HB", 4, 0) + b"gone", runs("old 5", (0, 5), (3, 0)), runs("m2", (1, 6))
    head = start(5) + font() * 4 + font(flags=8) + font(script=1)  # fonts 0 to 3, 5 and 6: there is no font 4
    head += record(0xE0, bytes(20)) + record(0xE0, pack("<H", 5) + bytes(18))
    tail = record(0xFC, pack("<II", 3, 3) + b"".join(texts)) + record(0x0A)
    name = pack("<BB", 0, 0) + old_text("Data", 1, 8)
    sheet = start(0x10) + b"".join(record(0xFD, pack("<HHHI", 0, column, column == 0, column)) for column in range(3))
    sheet += record(0x203, pack("<HHHd", 0, 3, 1, 7)) + record(0x0A)
    head += record(0x85, pack("<I", len(head) + len(name) + 8 + len(tail)) + name)
    path = tmp_path / "a.xls"
    path.write_bytes(compound_file({"Workbook": head + tail + sheet}))
    assert [line for line in lines(convert(path)) if "gone" in line] == OLD_LOOKS


def test_struck_text_and_page_headers_of_an_xlsb(tmp_path):
    def font(flags=0, script=0):
        return long_record(43, pack("<4H", 200, flags, 400, script) + bytes(12) + wide("A"))

    def texts(*entries):
        return b"".join(long_record(19, bytes([bool(runs)]) + wide(value) + (pack("<I", len(runs)) if runs else b"")
                                    + b"".join(pack("<HH", *run) for run in runs)) for value, runs in entries)

    sheet = long_record(0, pack("<IIH", 0, 0, 0) + bytes(7)) + b"".join(
        long_record(7, pack("<III", column, column == 0, column)) for column in range(3))
    sheet += long_record(5, pack("<IId", 3, 1, 7))
    nothing = pack("<I", 0xFFFFFFFF)
    sheet += long_record(479, pack("<H", 2) + wide("&LSecret") + wide("&CPage &P") + wide("Even") + nothing + wide("First") + nothing)
    parts = {"sheet1.bin": sheet, "sharedStrings.bin": texts(("gone", ()), ("old 5", ((0, 1), (3, 0))), ("m2", ((1, 2),))),
             "styles.bin": font() + font(flags=8) + font(script=1) + long_record(617) + long_record(47, bytes(16))
             + long_record(47, pack("<3H", 0, 0, 1) + bytes(10)) + long_record(618)}
    path = tmp_path / "a.xlsb"
    with ZipFile(path, "w") as archive:
        archive.writestr("xl/workbook.bin", long_record(156, pack("<II", 0, 1) + wide("rId0") + wide("Data")))
        archive.writestr("xl/_rels/workbook.bin.rels", "<Relationships>" + "".join(
            f'<Relationship Id="rId{index}" Type="{OFFICE}/x" Target="{part}"/>' for index, part in enumerate(parts)) + "</Relationships>")
        for name, data in parts.items():
            archive.writestr("xl/" + name, data)
    result = convert(path)
    assert [line for line in lines(result) if "gone" in line] == OLD_LOOKS
    assert "- Header: Secret First" in result.markdown and "Even" not in result.markdown and "Footer" not in result.markdown


def test_struck_text_and_page_headers_of_an_xml_spreadsheet(tmp_path):
    path = tmp_path / "a.xml.xls"
    path.write_text(
        '<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet" '
        'xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns:h="http://www.w3.org/TR/REC-html40"><Styles>'
        '<Style ss:ID="s"><Font ss:StrikeThrough="1"/></Style><Style ss:ID="t" ss:Parent="s"/></Styles><Worksheet ss:Name="Data"><Table><Row>'
        '<Cell ss:StyleID="t"><Data ss:Type="String">gone</Data></Cell>'
        '<Cell ss:StyleID="s"><Data ss:Type="String"><h:B><h:S>old</h:S></h:B><h:Font> 5</h:Font></Data></Cell>'
        '<Cell><Data ss:Type="String">m<h:Sup>2</h:Sup></Data></Cell><Cell ss:StyleID="s"><Data ss:Type="Number">7</Data></Cell>'
        '</Row></Table><x:WorksheetOptions><x:PageSetup><x:Header x:Data="&amp;LSecret"/><x:Footer x:Data="Page &amp;P"/></x:PageSetup>'
        "</x:WorksheetOptions></Worksheet></Workbook>", encoding="utf-8")
    result = convert(path)
    assert [line for line in lines(result) if "gone" in line] == OLD_LOOKS
    assert "- Header: Secret" in result.markdown and "Footer" not in result.markdown


def test_struck_and_raised_text_of_an_ods(tmp_path):
    def style(name, family, properties):
        return f'<style:style style:name="{name}" style:family="{family}"><style:text-properties {properties}/></style:style>'

    line = 'style:text-line-through-style="{}"'
    styles = (style("s", "table-cell", line.format("solid")) + style("S", "text", line.format("solid")) + style("N", "text", line.format("none"))
              + style("U", "text", 'style:text-position="super 58%"'))
    cells = ('<table:table-cell table:style-name="s" office:value-type="string"><text:p>gone</text:p></table:table-cell>'
             '<table:table-cell table:style-name="s" office:value-type="string"><text:p>old<text:span text:style-name="N"> 5</text:span></text:p></table:table-cell>'
             '<table:table-cell office:value-type="string"><text:p>m<text:span text:style-name="U">2</text:span></text:p></table:table-cell>'
             '<table:table-cell table:style-name="s" office:value-type="float" office:value="7"><text:p>7</text:p></table:table-cell>')
    shown = lines(convert(open_sheet(tmp_path / "a.ods", cells, styles)))
    assert [line for line in shown if "gone" in line] == OLD_LOOKS
    cells = '<table:table-cell office:value-type="string"><text:p>a <text:span text:style-name="S">one</text:span></text:p><text:p>two</text:p></table:table-cell>'
    assert "a <s>one</s>" in convert(open_sheet(tmp_path / "b.ods", cells, styles)).markdown
