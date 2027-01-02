"""Worksheets: what a cell shows, how a sheet splits into tables, and what stands around the cells."""
from io import BytesIO
import re
from zipfile import ZIP_DEFLATED, ZipFile

from PIL import Image
import pytest
import xlsxwriter

from document_converter.converters.cell_format import format_number, format_text
from document_converter.core.models import UnsupportedSource
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter

RUPIAH = '"Rp"\\ #,##0.00;[Red]\\-"Rp"\\ #,##0.00'
ACCOUNTING = '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)'
MILLIONS = '[>999999]0.0,,"M";[>999]0.0,"K";0'


def convert(path, **options):
    return ConverterRouter(options=ConversionOptions(**{"metadata_mode": "omit", **options})).convert(path)


def write(tmp_path, fill, **options):
    """A workbook whose first sheet ``fill(sheet, book)`` writes, as Markdown and warnings."""
    path = tmp_path / "book.xlsx"
    with xlsxwriter.Workbook(str(path)) as book:
        fill(book.add_worksheet("S"), book)
    result = convert(path, **options)
    return result.markdown, result.warnings


def rewrite(path, change):
    """Change the parts of a package: change({name: bytes})."""
    with ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    change(parts)
    with ZipFile(path, "w", ZIP_DEFLATED) as archive:
        for name, data in parts.items():
            archive.writestr(name, data)


@pytest.mark.parametrize("raw, code, shown", [
    ("2500.5", RUPIAH, "Rp 2,500.50"), ("-4500", RUPIAH, "-Rp 4,500.00"),
    ("-1234.5", ACCOUNTING, "$ (1,234.50)"), ("0", ACCOUNTING, "$ -"),
    ("12.345", "#,##0.00", "12.345"), ("2500.5", "#,##0", "2,500.5"), ("0.65285899", "0.0%", "65.285899%"),
    ("12500000", '#,##0.0,,"M"', "12.5M"), ("1234567", "#,##0,", "1,234.567"), ("5", "0,000", "0,005"),
    ("1.75", "# ?/?", "1 3/4"), ("0.333333333333333", "# ?/?", "1/3"), ("0.3", "# ?/?", "0.3"), ("2.5", "# ?/8", "2 4/8"),
    ("1.2345E-5", "0.00E+00", "1.2345E-05"), ("123456789", "000-00-0000", "123-45-6789"), ("123", "00000", "00123"),
    ("5551234567", "[<=9999999]###\\-####;\\(###\\)\\ ###\\-####", "(555) 123-4567"), ("-7", "[>100]0;0", "-7"),
    ("0.30000000000000004", "General", "0.3"), ("12345678901234567890", "General", "12345678901234567890"),
    ("9.0000000000000097E-3", "0.00", "0.009"), ("181.525157001", "General", "181.525157"), ("1234567890123.45", "General", "1234567890123.45"),
    ("0", '#,##0;\\-#,##0;""', ""), ("5", ";;;", ""), ("3", '" Good"', "Good (3)"), ("42", '"No. "0', "No. 42"),
    ("1200", "#,##0.00 [$€-407]", "1,200.00 €"), ("12", '0.0" %"', "12.0 %"), ("3", "@", "3"),
    ("46023", "yyyy-mm-dd", "2026-01-01"), ("46023.75", "d/m/yyyy", "1/1/2026 18:00"), ("46023", "mm-dd-yy", "2026-01-01"),
    ("46023", "mmmm\\ yyyy", "January 2026"), ("46030", "mmmm\\ yyyy", "January 2026 (2026-01-08)"),
    ("46030", "[$-421]dddd, dd mmmm yyyy", "Kamis, 08 Januari 2026"), ("46030", "[$-409]d\\-mmm\\-yy;@", "8-Jan-26"),
    ("1.5", "[h]:mm:ss", "36:00:00"), ("0.5625", "h:mm AM/PM", "1:30 PM"), ("0.51", "mm:ss.0", "14:24.0"), ("0.56253", "h:mm", "13:30 (13:30:03)"),
    ("-1234.5", "#,##0.00;[Red]#,##0.00", "-1,234.50"), ("-5", "[Red][<0]0;[Blue]0", "-5"), ("-5", "0;[Red](0)", "(5)"),  # no colour here
    ("60", "d mmm yyyy", "29 Feb 1900"), ("-3", "yyyy-mm-dd", "-3"), ("1E+300", "yyyy", "1E+300"), ("abc", "0%", "abc"),
])
def test_a_typed_number_shows_its_format_and_all_its_decimals(raw, code, shown):
    assert format_number(raw, code) == shown


@pytest.mark.parametrize("raw, code, shown", [
    ("43783.766267309", "#,##0", "43,784"), ("0.166666666666667", "General", "0.166666667"),
    ("46023.7534722222", "d/m/yyyy", "1/1/2026 18:05"), ("1234567.891", "#,##0", "1,234,567.891"),
])
def test_a_result_that_was_pasted_as_a_value_shows_what_excel_displays(raw, code, shown):
    assert format_number(raw, code) == shown


@pytest.mark.parametrize("raw, code, shown", [
    ("0.652858994119352", "0.0%", "65.3%"), ("2500.5", "#,##0", "2,501"), ("0.3", "# ?/?", "2/7"), ("9.999", "0.00E+00", "1.00E+01"),
    ("0.333333333333333", "General", "0.333333333"), ("12345678901234", "General", "12345678901234"), ("46023.75", "d/m/yyyy", "1/1/2026"),
    ("1500", MILLIONS, "1.5K"), ("0.00001234567", "General", "1.23457E-05"),
])
def test_a_result_shows_what_excel_displays(raw, code, shown):
    assert format_number(raw, code, typed=False) == shown


def test_dates_count_from_1904_when_the_workbook_says_so():
    assert format_number("44561", "yyyy-mm-dd", date1904=True) == "2026-01-01"


def test_texts_follow_the_text_part_of_a_format():
    assert format_text("7a", '0;0;0;"No. "@') == "No. 7a"
    assert format_text("x", ";;;") == "" and format_text("x", "0.00") == "x"


def test_title_tables_and_notes_of_a_sheet_are_told_apart(tmp_path):
    def fill(sheet, book):
        sheet.merge_range("A1:C1", "Sales report")
        for row, line in enumerate((["Region", "Units", "Total"], ["North", 2, 6], ["South", 3, 9]), 1):
            sheet.write_row(row, 0, line)
        sheet.write_row("A6", ["Total", None, 15])  # an empty row above it does not end the table
        sheet.write("A8", "Source: 1. office * of statistics")
        for row, line in enumerate((["Region", "Price"], ["North", 5], ["East", 7]), 1):
            sheet.write_row(row, 4, line)
        sheet.write_row("H20", ["x", "y"])
        sheet.write_row("H21", [10, 20])

    markdown, _ = write(tmp_path, fill)
    assert markdown == (
        "## S\n\nSales report\n\n| Region | Units | Total |\n| --- | --- | --- |\n| North | 2 | 6 |\n| South | 3 | 9 |\n| Total |  | 15 |\n\n"
        "Table starts at cell E2.\n\n| Region | Price |\n| --- | --- |\n| North | 5 |\n| East | 7 |\n\n"
        "Source: 1. office \\* of statistics\n\n| x | y |\n| --- | --- |\n| 10 | 20 |\n")


def test_an_empty_column_inside_one_table_does_not_split_it(tmp_path):
    def fill(sheet, book):
        for row, line in enumerate((["Year", "New", None, "People"], [1962, 5, None, 8], [1963, 6, None, 9])):
            sheet.write_row(row, 0, line)
    assert "| Year | New | People |\n| --- | --- | --- |\n| 1962 | 5 | 8 |" in write(tmp_path, fill)[0]


def test_a_remark_beside_the_last_rows_does_not_cut_a_table(tmp_path):
    def fill(sheet, book):
        sheet.write_row("A1", ["Name", "Drill", "Run", "Test", "Quiz"])
        sheet.write_row("A2", ["Ani", 80, 40, 58, 83])
        sheet.write_row("A4", ["Budi", 70, 30, 48, 73, "late"])
    markdown, _ = write(tmp_path, fill)
    assert "| Ani | 80 | 40 | 58 | 83 |  |\n| Budi | 70 | 30 | 48 | 73 | late |" in markdown


def test_column_names_over_several_rows_become_one_header(tmp_path):
    def fill(sheet, book):
        for row, line in enumerate(([None, "Cost", "Rate"], [None, "per unit", "per year"], ["City", "(USD)", "(%)"], ["Bandung", 5, 2])):
            sheet.write_row(row, 0, line)
    assert "| City | Cost<br>per unit<br>(USD) | Rate<br>per year<br>(%) |\n| --- | --- | --- |\n| Bandung | 5 | 2 |" in write(tmp_path, fill)[0]


def test_a_title_in_two_rows_above_years_is_no_header(tmp_path):
    def fill(sheet, book):
        for row, line in enumerate((["Table 7. Average scores of"], ["students, by country: 1995"], ["Country", 1995], ["Singapore", 609])):
            sheet.write_row(row, 0, line)
    assert "students, by country: 1995\n\n| Country | 1995 |\n| --- | --- |\n| Singapore | 609 |" in write(tmp_path, fill)[0]


def test_merged_headers_become_html_in_short_tables_only(tmp_path):
    def fill(rows):
        def cells(sheet, book):
            sheet.merge_range("A1:A2", "Name <b>")
            sheet.merge_range("B1:C1", "Units")
            sheet.write_row("B2", ["2025", "2026"])
            for row in range(rows):
                sheet.write_row(row + 2, 0, [f"n{row}", row, row])
        return cells
    assert ('<table><tr><th rowspan="2">Name &lt;b&gt;</th><th colspan="2">Units</th></tr>\n<tr><th>2025</th><th>2026</th></tr>\n'
            "<tr><td>n0</td><td>0</td><td>0</td></tr>") in write(tmp_path, fill(3))[0]
    assert "| Name \\<b> | Units | Units |\n| --- | --- | --- |\n|  | 2025 | 2026 |\n| n0 | 0 | 0 |" in write(tmp_path, fill(300))[0]


def test_the_number_of_a_footnote_takes_the_raised_font_of_its_cell(tmp_path):
    def fill(sheet, book):
        sheet.write_rich_string("A1", "1", book.add_format({"italic": True}), "Data are rounded", book.add_format({"font_script": 1}))
    assert "<sup>1</sup>Data are rounded" in write(tmp_path, fill)[0]


def test_formulas_are_listed_once_for_all_their_copies(tmp_path):
    def fill(sheet, book):
        book.define_name("Rate", "=S!$F$1")
        sheet.write_row("A1", ["a", "b", "c"])
        for row in range(2, 6):
            sheet.write(f"A{row}", row)
            sheet.write_formula(f"B{row}", f"=A{row}*Rate", None, row * 2)
            sheet.write_formula(f"C{row}", f'=IF($A$2>1,"A1",B{row})', None, "A1")
        sheet.write_formula("A6", "=SUM(A2:A5)", None, None)

    markdown, warnings = write(tmp_path, fill)
    assert "| 5 | 10 | A1 |\n" in markdown
    assert "Formulas:\n- B2:B5: `=A2*Rate`\n- C2:C5: `=IF($A$2>1,\"A1\",B2)`\n" in markdown
    assert markdown.endswith("Names in formulas:\n- Rate: `=S!$F$1`\n")


def test_a_formula_without_a_result_stands_in_its_cell(tmp_path):
    from openpyxl import Workbook
    book = Workbook()
    book.active.append([2, "=A1*3"])
    book.save(tmp_path / "x.xlsx")
    result = convert(tmp_path / "x.xlsx")
    assert "| 2 | =A1\\*3 |" in result.markdown and "Formulas" not in result.markdown
    assert any("no stored result" in warning for warning in result.warnings)


def test_links_stand_in_their_cells_and_never_run(tmp_path):
    def fill(sheet, book):
        sheet.write_url("A1", "https://example.org/a|b", string="Site [1]")
        sheet.write_url("A2", "internal:'Other'!A1", string="Jump")
        sheet.write_formula("A3", '=HYPERLINK("https://example.org/f","Click")', None, "Click")
        sheet.write_formula("A4", '=HYPERLINK("javascript:alert(1)","Run")', None, "Run")
        sheet.write_string("A5", "[x](javascript:alert(1)) <script>")

    markdown, _ = write(tmp_path, fill)
    assert "| [Site \\[1\\]](<https://example.org/a%7Cb>) |" in markdown and "| [Click](<https://example.org/f>) |" in markdown
    assert "| Run |" in markdown and "| [x\\](javascript:alert(1)) \\<script> |" in markdown
    assert "Links:\n- A2: 'Other'!A1\n" in markdown


def test_what_stands_around_the_cells_is_kept(tmp_path):
    def fill(sheet, book):
        sheet.write_row("A1", ["Item", "State"])
        sheet.write_row("A2", ["Tea", "Open"])
        sheet.write_rich_string("A3", "m", book.add_format({"font_script": 1}), "2", " of land")
        sheet.write_comment("A2", "Ask <Budi>", {"author": "Rina"})
        sheet.data_validation("B2:B9", {"validate": "list", "source": ["Open", "Closed"]})
        sheet.insert_textbox("D2", "Read this * first")
        sheet.add_sparkline("C2", {"range": "S!A1:B1"})
        sheet.set_header("&L&\"Arial,Bold\"&14Company report&RPage &P of &N")
        sheet.set_footer("&CPage &P")

    markdown, _ = write(tmp_path, fill)
    for expected in ("| m<sup>2</sup> of land |", "- A2 (Rina): Ask \\<Budi>", "Choices:\n- B2:B9: Open, Closed", "- D2: Read this \\* first",
                     "Sparklines:\n- C2: `S!A1:B1`", "Header and footer:\n- Header: Company report Page of\n"):
        assert expected in markdown
    assert "Footer" not in markdown


def test_a_chart_keeps_its_numbers_when_their_sheet_is_hidden(tmp_path):
    def fill(sheet, book):
        sheet.write("A1", "Report")
        data = book.add_worksheet("Data")
        data.write_column("A1", ["North", "South"])
        data.write_column("B1", [5, 7])
        data.hide()
        chart = book.add_chart({"type": "pie"})
        chart.add_series({"name": "Units", "categories": "=Data!$A$1:$A$2", "values": "=Data!$B$1:$B$2"})
        sheet.insert_chart("C3", chart)

    markdown, warnings = write(tmp_path, fill)
    assert "Chart anchored at C3: Units (data: `Data!$A$1:$A$2`, `Data!$B$1:$B$2`)\n\n| Category | Units |\n| --- | --- |\n| North | 5 |" in markdown
    assert "Hidden worksheet skipped: Data" in warnings


def test_hidden_and_masked_cells_are_counted(tmp_path):
    def fill(sheet, book):
        for row in range(5):
            sheet.write_row(row, 0, [f"r{row}", row, "secret"])
        sheet.write("B5", 77, book.add_format({"num_format": ";;;"}))
        sheet.set_column("C:C", None, None, {"hidden": True})
        sheet.autofilter("A1:B5")
        sheet.filter_column("A", "x == r1")
        sheet.set_row(2, None, None, {"hidden": True})
        sheet.set_row(900, None, None, {"hidden": True})  # empty: not worth a word

    markdown, warnings = write(tmp_path, fill)
    assert "r2" not in markdown and "secret" not in markdown and "77" not in markdown
    assert "Hidden rows or columns skipped in worksheet: S (1 row, 1 column; a filter is on)" in warnings
    assert any(warning.startswith("1 cell(s) show nothing") for warning in warnings)


def test_a_merged_title_that_starts_in_a_hidden_column_or_row_is_kept(tmp_path):
    def fill(sheet, book):
        sheet.merge_range("A1:D1", "SALES REPORT\nJanuary", book.add_format())
        sheet.write_row("A2", ["Key", "Name", "Sold", "Price"])
        sheet.write_row("A3", ["k1", "Pen", 5, 15000])
        sheet.merge_range("B5:B7", "Remark", book.add_format())
        sheet.write_column("C6", ["first", "second"])
        sheet.set_column("A:A", None, None, {"hidden": True})
        sheet.set_row(4, None, None, {"hidden": True})

    markdown, warnings = write(tmp_path, fill)
    assert markdown.startswith("## S\n\nSALES REPORT\n\nJanuary\n\n") and "| Pen | 5 | 15000 |" in markdown
    assert "Remark" in markdown and "k1" not in markdown and "Key" not in markdown
    assert warnings == ("Hidden rows or columns skipped in worksheet: S (1 row, 1 column)",)


def test_discussions_replace_the_note_excel_writes_for_old_versions(tmp_path):
    path = tmp_path / "book.xlsx"
    with xlsxwriter.Workbook(str(path)) as book:
        sheet = book.add_worksheet()
        sheet.write("A1", "x")
        sheet.write_comment("A1", "[Threaded comment] Your version of Excel allows you to read this")

    def change(parts):
        name = "xl/worksheets/_rels/sheet1.xml.rels"
        kind = "http://schemas.microsoft.com/office/2017/10/relationships/"
        parts[name] = parts[name].replace(b"</Relationships>", f'<Relationship Id="t" Type="{kind}threadedComment" Target="../t.xml"/></Relationships>'.encode())
        name = "xl/_rels/workbook.xml.rels"
        parts[name] = parts[name].replace(b"</Relationships>", f'<Relationship Id="p" Type="{kind}person" Target="p.xml"/></Relationships>'.encode())
        space = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"
        parts["xl/p.xml"] = f'<personList xmlns="{space}"><person displayName="Rina" id="1"/><person displayName="Budi" id="2"/></personList>'.encode()
        parts["xl/t.xml"] = (f'<ThreadedComments xmlns="{space}"><threadedComment ref="A1" personId="1"><text>Right?</text></threadedComment>'
                             f'<threadedComment ref="A1" personId="2"><text>Yes</text></threadedComment></ThreadedComments>').encode()
    rewrite(path, change)
    assert "Comments:\n- A1 (Rina): Right?\n- A1 (Budi): Yes\n" in convert(path).markdown


def test_pictures_from_elsewhere_are_links_or_named(tmp_path):
    path, picture = tmp_path / "book.xlsx", BytesIO()
    Image.new("RGB", (2, 2)).save(picture, "PNG")
    with xlsxwriter.Workbook(str(path)) as book:
        for name in ("Web", "Disk", "Gone"):
            book.add_worksheet(name).insert_image("B2", "a.png", {"image_data": BytesIO(picture.getvalue()), "description": "C:\\Users\\rina\\Logo.png"})

    def change(parts):
        for number, target in ((1, "https://t.example/p.png"), (2, "file:///C:/Users/rina/Logo.png")):
            name = f"xl/drawings/_rels/drawing{number}.xml.rels"
            parts[name] = re.sub(rb'Target="[^"]*"', f'Target="{target}" TargetMode="External"'.encode(), parts[name])
        parts["xl/drawings/drawing1.xml"] = parts["xl/drawings/drawing1.xml"].replace(b"r:embed=", b"r:link=")
        name = "xl/drawings/_rels/drawing3.xml.rels"
        parts[name] = parts[name].replace(b"image1.png", b"none.png")
    rewrite(path, change)
    result = convert(path)
    assert "Image anchored at B2: [Picture: Logo.png](<https://t.example/p.png>)" in result.markdown
    assert result.markdown.count("Image anchored at B2: [Picture not included: Logo.png]") == 2
    assert "rina" not in result.markdown and any("were not loaded" in warning for warning in result.warnings)


def test_a_damaged_sheet_costs_its_damaged_part(tmp_path):
    path = tmp_path / "book.xlsx"
    with xlsxwriter.Workbook(str(path)) as book:
        for name in ("One", "Two"):
            book.add_worksheet(name).write_column("A1", list(range(100, 2000)))

    def change(parts):
        parts["xl/worksheets/sheet1.xml"] = parts["xl/worksheets/sheet1.xml"][:20_000]
        parts["xl/styles.xml"] = b"<broken"
    rewrite(path, change)
    result = convert(path)
    assert "| 101 |" in result.markdown and "| 1999 |" in result.markdown.split("## Two")[1]
    assert any(warning.startswith("Parts of this workbook are damaged") and warning.endswith("One") for warning in result.warnings)


def test_a_damaged_list_of_relations_does_not_cost_the_sheet(tmp_path):
    write(tmp_path, lambda sheet, book: (sheet.write("A1", "kept"), sheet.write_url("A2", "https://example.org/")))
    rewrite(tmp_path / "book.xlsx", lambda parts: parts.update({"xl/worksheets/_rels/sheet1.xml.rels": b"<Relationships><"}))
    result = convert(tmp_path / "book.xlsx")
    assert "kept" in result.markdown
    assert any(warning.startswith("A part of this workbook is damaged") for warning in result.warnings)
    rewrite(tmp_path / "book.xlsx", lambda parts: parts.update({"xl/_rels/workbook.xml.rels": b"<Relationships><"}))
    assert "## S\n\nkept" in convert(tmp_path / "book.xlsx").markdown


def test_an_entity_bomb_and_endless_text_are_refused(tmp_path):
    path = tmp_path / "book.xlsx"
    with xlsxwriter.Workbook(str(path)) as book:
        book.add_worksheet().write_column("A1", ["x" * 30_000] * 50)
    with pytest.raises(UnsupportedSource, match="more text"):
        convert(path, max_output_bytes=1_000_000)
    rewrite(path, lambda parts: parts.update({"xl/sharedStrings.xml": b'<!DOCTYPE x [<!ENTITY a "aaaa">]>' + parts["xl/sharedStrings.xml"].partition(b"?>")[2]}))
    with pytest.raises(UnsupportedSource, match="damaged"):  # nothing is left to show
        convert(path)


def test_a_workbook_without_any_readable_sheet_is_refused(tmp_path):
    write(tmp_path, lambda sheet, book: sheet.write("A1", "lost"))
    rewrite(tmp_path / "book.xlsx", lambda parts: parts.update({"xl/worksheets/sheet1.xml": b"<worksheet><sheetD"}))
    with pytest.raises(UnsupportedSource, match="damaged"):
        convert(tmp_path / "book.xlsx")


def test_a_large_sheet_is_read_and_reports_that_it_goes_on(tmp_path, monkeypatch):
    from document_converter.core import progress
    steps = []
    monkeypatch.setattr(progress, "report", lambda done, total: steps.append((done, total)))
    book = xlsxwriter.Workbook(tmp_path / "x.xlsx", {"constant_memory": True})
    sheet = book.add_worksheet()
    for row in range(260):
        sheet.write_row(row, 0, range(1000))
    book.close()
    assert convert(tmp_path / "x.xlsx").markdown.count("\n| ") == 261
    assert steps[0] == (0, 1) and steps[-1] == (1, 1)
