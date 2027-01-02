"""Makes the documents of the benchmark and checks what the converter makes of them.

What a result must hold is written down here and in tests/fixtures/q5/golden.json by hand; it is never taken from a
conversion.
"""
import base64
import hashlib
import json
from pathlib import Path
import re

FORMATS = ("txt", "csv", "json", "xml", "html", "htm", "docx", "pptx", "xlsx", "pdf")
EXPECTED_CONTENT_FILE = Path(__file__).resolve().parents[1] / "tests/fixtures/q5/golden.json"


def make_pdf(path, pages):
    """Write a small PDF; ``pages`` holds the drawing commands of each page."""
    objects = [b"<< /Type /Catalog /Pages 2 0 R >>", b"",
               b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"]
    kids = []
    for commands in pages:
        page_id = len(objects) + 1
        kids.append(f"{page_id} 0 R")
        objects.append(("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 800] /Resources << /Font << /F1 3 0 R >> >> "
                        f"/Contents {page_id+1} 0 R >>").encode())
        stream = commands.encode("ascii")
        objects.append(b"<< /Length " + str(len(stream)).encode() + b" >>\nstream\n" + stream + b"\nendstream")
    objects[1] = f"<< /Type /Pages /Kids [{' '.join(kids)}] /Count {len(kids)} >>".encode()
    content, offsets = bytearray(b"%PDF-1.4\n"), []
    for index, obj in enumerate(objects, 1):
        offsets.append(len(content))
        content.extend(f"{index} 0 obj\n".encode() + obj + b"\nendobj\n")
    xref = len(content)
    content.extend(f"xref\n0 {len(objects)+1}\n0000000000 65535 f \n".encode())
    for offset in offsets:
        content.extend(f"{offset:010d} 00000 n \n".encode())
    content.extend(f"trailer << /Size {len(objects)+1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF".encode())
    path.write_bytes(content)


def build(root, case):
    """Make the document of a case in the folder ``root``; returns (file, options, what its Markdown must hold)."""
    from document_converter.core.options import ConversionOptions
    is_stress_case = case.startswith("stress-")
    extension = case.removeprefix("stress-")
    source = root / ("fixture." + extension)
    options = ConversionOptions(pdf_mode="text", pdf_columns=1 if is_stress_case else 2)
    expected = json.loads(EXPECTED_CONTENT_FILE.read_text(encoding="utf-8")).get(extension, {})
    picture = None
    if extension in {"html", "htm", "docx", "pptx", "xlsx"} and not is_stress_case:
        from PIL import Image
        picture = root / "diagram.png"
        Image.new("RGB", (16, 12), (38, 47, 56)).save(picture)
    if extension in {"txt", "csv", "json", "xml", "html", "htm"}:
        expected = _write_text_file(source, extension, is_stress_case, expected)
    elif extension == "docx":
        _write_word_file(source, picture)
    elif extension == "pptx":
        _write_powerpoint_file(source, picture)
    elif extension == "xlsx":
        expected = _write_excel_file(source, picture, is_stress_case) or expected
    elif extension == "pdf":
        expected = _write_pdf_file(source, is_stress_case) or expected
    if picture is not None:
        expected["image_sha256"] = hashlib.sha256(picture.read_bytes()).hexdigest()
    return source, options, expected


def _write_text_file(source, extension, is_stress_case, expected):
    content = expected["source"]
    if is_stress_case:
        content = ("ID 日本語 café 00123  \n" * 100_000 + "END\n" if extension == "txt" else
                   "id;value;note\n" + "00123;1.2300;data\n" * 20_000)
    source.write_bytes(content.encode("utf-8"))
    if extension == "txt":
        expected["exact"] = content
    if extension in {"json", "xml"}:
        expected["exact"] = expected["markdown"]
    if is_stress_case and extension == "csv":
        return {"row": "| 00123 | 1.2300 | data |", "row_count": 20_000, "raw": content}
    return expected


def _write_word_file(source, picture):
    from docx import Document
    document = Document()
    document.add_heading("Network café", 1)
    document.add_paragraph("Start 日本語")
    document.add_paragraph("Router", style="List Bullet")
    table = document.add_table(rows=2, cols=2)
    table.cell(0, 0).merge(table.cell(0, 1)).text = "Inventory"
    table.cell(1, 0).text = "00123"
    table.cell(1, 1).text = "1.2300"
    document.add_picture(str(picture))
    document.add_paragraph("Figure 1: topology")
    document.add_paragraph("End")
    document.save(source)


def _write_powerpoint_file(source, picture):
    from pptx import Presentation
    from pptx.util import Inches
    presentation = Presentation()
    title_only = presentation.slide_layouts[5]
    first = presentation.slides.add_slide(title_only)
    first.shapes.title.text = "Network café"
    table = first.shapes.add_table(2, 2, Inches(1), Inches(1), Inches(4), Inches(1)).table
    for cell, value in zip([cell for row in table.rows for cell in row.cells], ["ID", "Value", "00123", "1.2300"]):
        cell.text = value
    first.shapes.add_picture(str(picture), Inches(1), Inches(3))
    first.notes_slide.notes_text_frame.text = "Speaker 日本語"
    presentation.slides.add_slide(title_only).shapes.title.text = "Second slide"
    presentation.save(source)


def _write_excel_file(source, picture, is_stress_case):
    from openpyxl import Workbook
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Inventory"
    sheet.append(["ID", "Value", "Formula"])
    row_count = 5000 if is_stress_case else 1
    for _ in range(row_count):
        sheet.append(["00123", "1.2300", "=1+2"])
    if not is_stress_case:
        from openpyxl.drawing.image import Image
        sheet.merge_cells("A4:B4")
        sheet["A4"] = "Merged 日本語"
        sheet.add_image(Image(str(picture)), "D5")
        workbook.create_sheet("Second").append(["End"])
    workbook.save(source)
    workbook.close()
    return {"row": "| 00123 | 1.2300 | =1+2 |", "row_count": row_count} if is_stress_case else None


def _write_pdf_file(source, is_stress_case):
    if is_stress_case:
        titles = [f"PAGE {number:03d}" for number in range(1, 31)]
        make_pdf(source, [f"BT /F1 12 Tf 30 750 Td ({title}) Tj ET" for title in titles])
        return {"ordered": titles, "pages": len(titles)}
    texts = [(30, 750, "LEFT FIRST"), (330, 750, "RIGHT FIRST"), (30, 720, "LEFT SECOND"), (330, 720, "RIGHT SECOND")]
    make_pdf(source, ["\n".join(f"BT /F1 12 Tf {x} {y} Td ({text}) Tj ET" for x, y, text in texts)])
    return None


def check(result, expected, root):
    """{name of the check: whether the result passed it}; ``root`` is an empty folder to save the pictures in."""
    markdown = result.markdown
    checks = {}
    if "exact" in expected:
        checks["exact_decoded_text"] = markdown == expected["exact"]
    for index, fragment in enumerate(expected.get("contains", [])):
        checks[f"source_fragment_{index}"] = fragment in markdown
    for index, fragment in enumerate(expected.get("absent", [])):
        checks[f"forbidden_fragment_{index}"] = fragment not in markdown
    ordered = expected.get("ordered", [])
    if ordered:
        positions = [markdown.find(value) for value in ordered]
        checks["source_order"] = all(position >= 0 for position in positions) and positions == sorted(set(positions))
    if "row" in expected:
        checks["table_rows"] = markdown.splitlines().count(expected["row"]) == expected["row_count"]
    if "raw" in expected:
        checks["raw_csv"] = expected["raw"] in markdown
    if "pages" in expected:
        checks["page_count"] = len(re.findall(r"^## Page \d+", markdown, re.M)) == expected["pages"]
    if "image_sha256" in expected:
        checks.update(_check_pictures(markdown, expected["image_sha256"], root / "saved.md"))
    checks["no_internal_placeholders"] = not re.search(
        r"(?:HYBRIDIMAGE|HYBRIDPAGE|PRESERVEDTABLE)[A-F0-9]{32}", markdown)
    return checks


def _check_pictures(markdown, expected_hash, saved):
    from document_converter.services.picture_export import export_with_pictures, pictures_folder_for
    payloads = re.findall(r"data:image/[\w.+-]+;base64,([A-Za-z0-9+/=]+)", markdown)
    hashes = {hashlib.sha256(base64.b64decode(payload, validate=True)).hexdigest() for payload in payloads}
    export_with_pictures(markdown, saved)
    folder = pictures_folder_for(saved)
    links = set(re.findall(rf"{folder.name}/(image\d+\.[a-z]+)", saved.read_text("utf-8")))
    files = {file.name: file.read_bytes() for file in folder.glob("*")}
    return {
        "original_image_bytes": hashes == {expected_hash},
        "links_lead_to_the_picture_files": bool(links) and links == set(files),
        "bytes_of_the_picture_files": {hashlib.sha256(data).hexdigest() for data in files.values()} == hashes,
    }
