"""Files inside Word, PowerPoint and Excel files."""
import struct
from io import BytesIO
from zipfile import ZipFile

import pytest
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import parse_xml
from openpyxl import Workbook
from pptx import Presentation

from compound_file import compound_file
from document_converter.converters.embedded import MAX_OBJECTS, NOT_CONVERTED, Objects, _below, linked_name, object_file, part_markdown
from document_converter.core.models import UnsupportedSource
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter

NAMESPACES = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" '
              'xmlns:o="urn:schemas-microsoft-com:office:office" '
              'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')


def workbook(*titles, active=0):
    book, output = Workbook(), BytesIO()
    book.remove(book.active)
    for title in titles:
        sheet = book.create_sheet(title)
        sheet.append(["Item", "Price"])
        sheet.append([f"Pen {title}", 2500])
    book.active = active
    book.save(output)
    return output.getvalue()


def dropped(name, content):
    """The stream of a file that was dropped into a document."""
    path = b"C:\\x\\" + name + b"\0"
    return compound_file({"\x01Ole10Native": b"\0\0\0\0\2\0" + name + b"\0" + path + b"\0\0\3\0" + struct.pack("<I", len(path)) + path
                          + struct.pack("<I", len(content)) + content})


def insert(document, paragraph, data, program="Excel.Sheet.12", aspect="Content", number=1):
    part = Part(PackURI(f"/word/embeddings/part{number}.bin"), "application/octet-stream", data, document.part.package)
    key = document.part.relate_to(part, RELATIONSHIP_TYPE.OLE_OBJECT)
    paragraph._p.append(parse_xml(f'<w:r {NAMESPACES}><w:object><v:shape id="s1"/><o:OLEObject Type="Embed" ProgID="{program}" '
                                  f'DrawAspect="{aspect}" r:id="{key}"/></w:object></w:r>'))


def convert(document, path):
    document.save(path)
    return ConverterRouter(options=ConversionOptions(metadata_mode="omit")).convert(path)


def test_sheet_in_word_stands_in_its_place(tmp_path):
    document = Document()
    document.add_heading("Budget", 2)
    insert(document, document.add_paragraph("Before"), workbook("Old", "Shown", active=1))
    document.add_paragraph("After")
    result = convert(document, tmp_path / "a.docx")
    assert result.markdown == ("## Budget\n\nBefore\n\n*Embedded Excel sheet:*\n\n### Shown\n\n| Item | Price |\n| --- | --- |\n"
                               "| Pen Shown | 2500 |\n\nAfter")
    assert result.warnings == ("Excel sheet 1: only the sheet shown in the document was converted; other sheets: Old.",)


def test_attachments_and_objects_in_cells_are_listed_at_the_end(tmp_path):
    document = Document()
    insert(document, document.add_paragraph(), dropped(b"notes_1.txt", b"<script>x</script> ![a](file:///C:/x) [b](https://b.example)"), "Package", "Icon")
    insert(document, document.add_table(1, 2).cell(0, 1).paragraphs[0], workbook("Data"), number=2)
    insert(document, document.add_paragraph(), dropped(b"tool.exe", b"MZ"), "Package", "Icon", number=3)
    result = convert(document, tmp_path / "a.docx")
    body, files = result.markdown.split("## Embedded files")
    assert "[Embedded file: notes\\_1.txt]" in body and "[Embedded file: Excel sheet 2] |" in body and "tool.exe" in body
    assert "### notes_1.txt" in files and "\\<script>x" in files and r"\(file:///C:/x)" in files and "[b](https" in files and "### Excel sheet 2\n\n#### Data" in files
    assert result.warnings[-1] == "tool.exe: files of this type are not converted."


def test_linked_and_broken_objects_are_named(tmp_path):
    document = Document()
    paragraph = document.add_paragraph()
    key = document.part.relate_to("file:///C:\\Data\\My%20Budget.xlsx!Sheet1!R1C1", RELATIONSHIP_TYPE.OLE_OBJECT, is_external=True)
    paragraph._p.append(parse_xml(f'<w:r {NAMESPACES}><w:object><o:OLEObject Type="Link" ProgID="Excel.Sheet.12" r:id="{key}"/>'
                                  '</w:object></w:r>'))
    insert(document, document.add_paragraph("Broken"), workbook("Data")[:900])
    result = convert(document, tmp_path / "a.docx")
    assert result.markdown == "[Linked file: My Budget.xlsx]\n\nBroken[Embedded object: Excel.Sheet.12]"
    assert result.warnings == ("Embedded objects such as Excel sheets were not converted.",)


@pytest.mark.parametrize("icon", [False, True])
def test_sheet_on_a_slide(tmp_path, icon):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[5])
    slide.shapes.title.text = "Costs"
    frame = slide.shapes.add_ole_object(BytesIO(workbook("Data")), "Excel.Sheet.12", 0, 2000000, 3000000, 2000000)
    if not icon:
        del frame._element.xpath(".//p:oleObj")[0].attrib["showAsIcon"]
    result = convert(deck, tmp_path / "a.pptx")
    table = "| Item | Price |\n| --- | --- |\n| Pen Data | 2500 |"
    start = "<!-- Slide number: 1 -->\n# Costs\n\n"
    assert result.markdown == start + (f"[Embedded file: Excel sheet 1]\n\n---\n\n## Embedded files\n\n### Excel sheet 1\n\n#### Data\n\n{table}"
                                       if icon else f"*Embedded Excel sheet:*\n\n## Data\n\n{table}")
    assert result.warnings == ()


def test_files_inside_files_end(tmp_path):
    def box(text, inner=b"", copies=0):
        document, output = Document(), BytesIO()
        document.add_paragraph(text)
        for number in range(copies):
            insert(document, document.add_paragraph(), inner, "Word.Document.12", number=number + 1)
        document.save(output)
        return output.getvalue()

    data = box("zero")
    for number in range(1, 6):
        data = box(f"level {number}", data, 1)
    (tmp_path / "deep.docx").write_bytes(data)
    result = ConverterRouter().convert(tmp_path / "deep.docx")
    assert "level 2" in result.markdown and "level 1" not in result.markdown and "3 deep" in result.warnings[0]
    assert result.markdown.endswith("[Embedded object: Word.Document.12]")
    objects = Objects(ConversionOptions())
    Objects.total = MAX_OBJECTS
    assert objects.add(workbook("Data")) is None and objects.warnings == [NOT_CONVERTED]
    assert "level 3" in part_markdown(data, "mail.docx", ConversionOptions())[0]


def test_picture_files_and_parts_of_the_text(tmp_path):
    document = Document()
    document.add_heading("Main", 1)
    data = b"<html><body><h1>Chapter</h1><p>From a page<script>alert(1)</script></p></body></html>"
    part = Part(PackURI("/word/afchunk.html"), "text/html", data, document.part.package)
    key = document.part.relate_to(part, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk")
    document.element.body.insert(1, parse_xml(f'<w:altChunk {NAMESPACES} r:id="{key}"/>'))
    insert(document, document.add_paragraph(), dropped(b"photo.gif", b"GIF89a"), "Package", "Icon")
    result = convert(document, tmp_path / "a.docx")
    assert result.markdown == ("# Main\n\n# Chapter\n\nFrom a page\n\n[Embedded file: photo.gif]\n\n---\n\n## Embedded files\n\n"
                               "### photo.gif\n\n![photo.gif](data:image/gif;base64,R0lGODlh)\n")


def test_graph_gives_its_numbers(tmp_path):
    records = [(0x809, b"\x80\6\5\0" + b"\0" * 12), (4, struct.pack("<HHBHB", 0, 1, 0, 0, 2) + b"\0Q1"),
               (4, struct.pack("<HHBHB", 1, 0, 0, 0, 4) + b"\0East"), (3, struct.pack("<HHBHd", 1, 1, 0, 0, 20.5))]
    book = b"".join(struct.pack("<HH", kind, len(body)) + body for kind, body in records)
    document = Document()
    insert(document, document.add_paragraph(), compound_file({"Workbook": book}), "MSGraph.Chart.8")
    result = convert(document, tmp_path / "a.docx")
    assert result.markdown == "*Embedded chart:*\n\n### Chart\n\n|  | Q1 |\n| --- | --- |\n| East | 20.5 |"


def test_objects_on_a_worksheet(tmp_path):
    plain, path = BytesIO(workbook("Main")), tmp_path / "a.xlsx"
    with ZipFile(plain) as archive, ZipFile(path, "w") as target:
        for name in archive.namelist():
            data = archive.read(name)
            if name == "xl/worksheets/sheet1.xml":
                objects = "".join(f'<oleObject progId="Word.Document.12" {aspect} shapeId="{number}" r:id="{key}"><objectPr><anchor><from>'
                                  '<xdr:col>1</xdr:col><xdr:row>4</xdr:row></from></anchor></objectPr></oleObject>'
                                  for number, (key, aspect) in enumerate((("o1", ""), ("o1", 'dvAspect="DVASPECT_ICON"'), ("o2", ""))))
                data = data.replace(b"</worksheet>", (
                    '<oleObjects xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                    f'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">{objects}</oleObjects></worksheet>').encode())
            target.writestr(name, data)
        document, inside = Document(), BytesIO()
        document.add_heading("Terms", 1)
        document.save(inside)
        target.writestr("xl/embeddings/one.docx", inside.getvalue())
        kind = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        target.writestr("xl/worksheets/_rels/sheet1.xml.rels", (
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="o1" Type="{kind}/package" Target="../embeddings/one.docx"/>'
            f'<Relationship Id="o2" Type="{kind}/oleObject" Target="file:///C:/x/Plan.docx" TargetMode="External"/></Relationships>'))
    result = ConverterRouter(options=ConversionOptions(metadata_mode="omit")).convert(path)
    assert result.markdown.split("2500 |\n\n")[1] == (
        "*Embedded Word document anchored at B5:*\n\n### Terms\n\n[Embedded file: Word document 2] anchored at B5\n\n"
        "[Linked file: Plan.docx] anchored at B5\n\n## Embedded files\n\n### Word document 2\n\n#### Terms")


def test_objects_in_opendocument(tmp_path):
    uri = "urn:oasis:names:tc:opendocument:xmlns:"
    names = " ".join(f'xmlns:{prefix}="{uri}{name}:1.0"' for prefix, name in
                     (("office", "office"), ("text", "text"), ("table", "table"), ("draw", "drawing")))

    def content(kind, body):
        return (f'<office:document-content {names} xmlns:xlink="http://www.w3.org/1999/xlink"><office:body><office:{kind}>{body}'
                f'</office:{kind}></office:body></office:document-content>')

    def frame(tag, address):
        return f'<draw:frame><draw:{tag} xlink:href="{address}"/></draw:frame>'

    path = tmp_path / "a.odt"
    with ZipFile(path, "w") as package:
        package.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        package.writestr("content.xml", content("text", (
            f'<text:h text:outline-level="2">Costs</text:h><text:p>{frame("object-ole", "./Object 1")}</text:p>'
            f'<text:p>{frame("object", "./Object 2")}</text:p><text:p>{frame("object", "../x/My%20Plan.ods")}</text:p>'
            f'<text:list><text:list-item><text:p>Item {frame("object-ole", "Object 1")}</text:p></text:list-item></text:list>')))
        package.writestr("Object 1", workbook("Data"))
        package.writestr("Object 2/content.xml", content("spreadsheet", (
            '<table:table table:name="Small"><table:table-row><table:table-cell><text:p>one</text:p></table:table-cell>'
            '<table:table-cell><text:p>two</text:p></table:table-cell></table:table-row></table:table>')))
    result = ConverterRouter(options=ConversionOptions(metadata_mode="omit")).convert(path)
    table = "| Item | Price |\n| --- | --- |\n| Pen Data | 2500 |"
    assert result.markdown == (
        f"## Costs\n\n*Embedded Excel sheet:*\n\n### Data\n\n{table}\n\n*Embedded spreadsheet:*\n\n### Small\n\n| one | two |\n| --- | --- |\n\n"
        f"[Linked file: My Plan.ods]\n\n- Item\n\n*Embedded Excel sheet:*\n\n### Data\n\n{table}")


def test_damaged_xml_is_reported(tmp_path):
    source, path = BytesIO(), tmp_path / "a.docx"
    Document().save(source)
    with ZipFile(source) as archive, ZipFile(path, "w") as target:
        for name in archive.namelist():
            target.writestr(name, archive.read(name)[:300] if name == "word/document.xml" else archive.read(name))
    with pytest.raises(UnsupportedSource):
        ConverterRouter().convert(path)


def test_object_file_finds_what_is_wrapped():
    book = workbook("Data")
    assert object_file(book) == ("object.xlsx", book)
    assert object_file(compound_file({"Package": book})) == ("object.xlsx", book)
    assert object_file(compound_file({"CONTENTS": b"%PDF-1.4"})) == ("object.pdf", b"%PDF-1.4")
    assert object_file(dropped(b"a.pdf", b"%PDF")) == ("a.pdf", b"%PDF")
    assert object_file(compound_file({"WordDocument": b"x" * 600}))[0] == "object.doc"
    for data in (b"", b"text", book[:500], compound_file({"Workbook": b"\x09\x08\x10\0\0\6\5\0"})[:700]):
        assert object_file(data) is None


def test_names_and_headings():
    assert linked_name("file:///\\\\server\\a!b\\Data.xlsx!Sheet1!R1") == "Data.xlsx"
    assert _below("# A\n\n```\n# code\n```\n\n###### B", 2) == "### A\n\n```\n# code\n```\n\n###### B"
