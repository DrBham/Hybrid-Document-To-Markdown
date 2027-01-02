"""PDF files that office programs saved with their structure: headings, lists, tables and paragraphs come from there."""
import pytest

from document_converter.converters.picture_converter import join_pdf_objects
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter

BODY = [f"This is line {number} of a plain paragraph that says what the report is about." for number in range(6)]


class TaggedPdf:
    """Writes a PDF from parts: (kind, [texts or parts inside], attributes). A text is (x, y, words[, size[, page[, matrix]]])."""

    def __init__(self, page_count=1):
        self.objects = [b"<</Type/Catalog/Pages 2 0 R/MarkInfo<</Marked true>>/StructTreeRoot 3 0 R>>", b"", b"",
                        b"<</Type/Font/Subtype/Type1/BaseFont/Helvetica/Encoding/WinAnsiEncoding>>"]
        self.commands = [[] for _ in range(page_count)]
        self.owners = [[] for _ in range(page_count)]  # for every mark of a page the part that holds its text

    def add(self, kind, content, attributes="", parent=3):
        self.objects.append(b"")
        number, kids = len(self.objects), []
        for item in content:
            if isinstance(item[0], str):
                kids.append("%d 0 R" % self.add(*item, parent=number))
                continue
            x, y, words, size, page, matrix = item + (11, 0, "1 0 0 1")[len(item) - 3:]
            mark = len(self.owners[page])
            self.owners[page].append(number)
            self.commands[page].append(f"/{kind} <</MCID {mark}>> BDC BT /F1 {size} Tf {matrix} {x} {y} Tm ({words}) Tj ET EMC")
            kids.append(str(mark))
        self.objects[number - 1] = (f"<</Type/StructElem/S/{kind}/P {parent} 0 R{attributes}/K[{' '.join(kids)}]>>").encode("cp1252")
        return number

    def save(self, path, parts):
        kids = [self.add(*part) for part in parts]
        pages, tree = [], []
        for index, (commands, owners) in enumerate(zip(self.commands, self.owners)):
            stream = "\n".join(commands).encode("cp1252")
            self.objects += [b"<</Length %d>>stream\n%s\nendstream" % (len(stream), stream), (
                "<</Type/Page/Parent 2 0 R/MediaBox[0 0 600 800]/Resources<</Font<</F1 4 0 R>>>>"
                f"/StructParents {index}/Contents {len(self.objects) + 1} 0 R>>").encode()]
            pages.append("%d 0 R" % len(self.objects))
            tree.append(f"{index} [{' '.join(f'{number} 0 R' for number in owners)}]")
        self.objects[1] = f"<</Type/Pages/Count {len(pages)}/Kids[{' '.join(pages)}]>>".encode()
        self.objects[2] = (f"<</Type/StructTreeRoot/RoleMap<</Kepala /H2>>/K[{' '.join(f'{kid} 0 R' for kid in kids)}]"
                           f"/ParentTree<</Nums[{' '.join(tree)}]>>>>").encode()
        path.write_bytes(join_pdf_objects(self.objects))
        return path


def convert(tmp_path, parts, page_count=1):
    path = TaggedPdf(page_count).save(tmp_path / "report.pdf", parts)
    return ConverterRouter(options=ConversionOptions(metadata_mode="omit", pdf_mode="text")).convert(path).markdown


def paragraph(top, lines=BODY, page=0):
    return "P", [(50, top - 14 * index, line, 11, page) for index, line in enumerate(lines)]


def cell(x, y, words, kind="TD", attributes=""):
    return kind, [(x, y, words)] if words else [], attributes


def test_headings_come_from_the_structure_and_not_from_the_size(tmp_path):
    markdown = convert(tmp_path, [
        ("Title", [(50, 760, "Annual report", 11)]), ("H1", [(50, 735, "Aims", 11)]), paragraph(715),
        ("P", [(50, 600, "Only a large line", 20)]), ("Kepala", [(50, 570, "Scope", 11)]), paragraph(550)])
    headings = [line for line in markdown.split("\n") if line.startswith("#")]
    assert headings == ["# Annual report", "# Aims", "## Scope"] and "Only a large line" in markdown


def test_a_paragraph_goes_on_over_a_page_break(tmp_path):
    first, rest = BODY[:3], BODY[3:]
    texts = [*paragraph(90, first)[1], *paragraph(740, rest, 1)[1]]
    markdown = convert(tmp_path, [paragraph(700), ("P", texts), ("P", [(50, 600, "The end.", 11, 1)])], page_count=2)
    assert " ".join(BODY) in " ".join(part for part in markdown.replace("\n", " ").split(" ") if part)


def test_a_table_without_rules_keeps_its_cells(tmp_path):
    rows = [("TR", [cell(50, 700, "Region", "TH"), cell(200, 700, "Sales in 2026", "TH", "/A<</O/Table/ColSpan 2>>")]),
            ("TR", [cell(50, 680, ""), cell(200, 680, "Plan"), cell(320, 680, "Result")]),
            ("TR", [cell(50, 660, "North"), cell(200, 660, "10"), cell(320, 660, "12")]),
            ("TR", [cell(50, 640, "South"), cell(200, 640, ""), cell(320, 640, "9")])]
    markdown = convert(tmp_path, [paragraph(790), ("Table", rows)])
    assert '<th colspan="2" rowspan="1">Sales in 2026</th>' in markdown
    assert "<tr><td>North</td><td>10</td><td>12</td></tr>\n<tr><td>South</td><td></td><td>9</td></tr>" in markdown


def test_a_table_that_only_places_a_heading_is_no_table(tmp_path):
    markdown = convert(tmp_path, [
        ("Table", [("TR", [cell(50, 760, "1.2."), cell(110, 760, "Inflation falls slowly")])]), paragraph(735),
        ("Table", [("TBody", [("TR", [cell(50, 600, "Year"), cell(200, 600, "Rate")]), ("TR", [cell(50, 585, ""), cell(200, 585, "")])])])])
    assert "| 1.2." not in markdown and "1.2. Inflation falls slowly" in markdown
    assert "| Year | Rate |" in markdown  # its other row is empty


def test_columns_of_text_in_a_table_are_no_table(tmp_path):
    columns = [("TD", [(x, 760 - 12 * line, f"Plain words of the {name} column, in line {line:02}.") for line in range(30)])
               for x, name in ((40, "left"), (320, "right"))]
    markdown = convert(tmp_path, [("Table", [("TR", columns), ("TR", [cell(40, 380, ""), cell(320, 380, "")])])])
    assert "|" not in markdown and markdown.index("left column, in line 29") < markdown.index("right column, in line 00")


def test_turned_words_of_a_table_header_read_forwards(tmp_path):
    rows = [("TR", [cell(50, 700, "Name", "TH"), ("TH", [(210, 700, "Approved", 11, 0, "0 1 -1 0")]),
                    ("TH", [(260, 700, "Rejected", 11, 0, "0 1 -1 0")])]),
            ("TR", [cell(50, 680, "Ani"), cell(205, 680, "x"), cell(255, 680, "-")]),
            ("TR", [cell(50, 660, "Budi"), cell(205, 660, "-"), cell(255, 660, "x")])]
    markdown = convert(tmp_path, [paragraph(640), ("Table", rows)])
    assert "| Name | Approved | Rejected |" in markdown and "| Budi | - | x |" in markdown


def test_wrong_tags_of_a_table_are_not_used(tmp_path):
    rows = [("TR", [cell(200, 700, "Second"), cell(50, 700, "First")]), ("TR", [cell(50, 680, "a"), cell(200, 680, "b")])]
    assert "| Second | First |" not in convert(tmp_path, [paragraph(790), ("Table", rows)])


@pytest.mark.parametrize("damage", [(b"/P 3 0 R", b"/P 5 0 R"), (b"/ParentTree", b"/ParentTrex"), (b"/S/P", b"/S 77 ")])
def test_a_damaged_structure_costs_only_itself(tmp_path, damage):
    path = TaggedPdf().save(tmp_path / "report.pdf", [paragraph(700)])
    path.write_bytes(path.read_bytes().replace(*damage))
    markdown = ConverterRouter(options=ConversionOptions(metadata_mode="omit", pdf_mode="text")).convert(path).markdown
    assert "This is line 0 of a plain paragraph" in markdown
