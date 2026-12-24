"""One small file for every format of the app, and what its Markdown must hold: for the tests and the built release."""
import base64
from email.message import EmailMessage
import json
from zipfile import ZipFile

WORDS = "Rencana kerja 2025"
LOCKED, PASSWORD = "locked.pdf", "s3cret"
OFFICE, MICROSOFT = "application/vnd.openxmlformats-officedocument.", "application/vnd.ms-"
VARIANTS = {
    ".docx": (OFFICE + "wordprocessingml.document.main+xml", {
        ".docm": MICROSOFT + "word.document.macroEnabled.main+xml", ".dotx": OFFICE + "wordprocessingml.template.main+xml",
        ".dotm": MICROSOFT + "word.template.macroEnabledTemplate.main+xml"}),
    ".xlsx": (OFFICE + "spreadsheetml.sheet.main+xml", {
        ".xlsm": MICROSOFT + "excel.sheet.macroEnabled.main+xml", ".xltx": OFFICE + "spreadsheetml.template.main+xml",
        ".xltm": MICROSOFT + "excel.template.macroEnabled.main+xml"}),
    ".pptx": (OFFICE + "presentationml.presentation.main+xml", {
        ".pptm": MICROSOFT + "powerpoint.presentation.macroEnabled.main+xml", ".ppsx": OFFICE + "presentationml.slideshow.main+xml",
        ".ppsm": MICROSOFT + "powerpoint.slideshow.macroEnabled.main+xml", ".potx": OFFICE + "presentationml.template.main+xml",
        ".potm": MICROSOFT + "powerpoint.template.macroEnabled.main+xml"}),
}


def build(folder):
    """Write the samples; {path: text its Markdown must hold}."""
    from docx import Document
    from openpyxl import Workbook
    from PIL import Image, ImageDraw, ImageFont
    from pptx import Presentation

    from compound_file import compound_file
    from test_embedded import insert, workbook as embedded_workbook
    from test_gui import _locked_pdf
    from test_legacy_excel import label, save, test_xlsb_workbook, workbook
    from test_legacy_powerpoint import deck, page, shape, text
    from test_legacy_word import word
    from test_mail import fixed, substance
    from test_new_formats import rewrite, write_odf

    samples = {}

    def add(name, data=None, holds=WORDS):
        samples[folder / name] = holds
        if data is not None:
            (folder / name).write_bytes(data.encode("utf-8") if isinstance(data, str) else data)
        return folder / name

    html = f"<html><head><title>t</title></head><body><h1>{WORDS}</h1><p>Isi</p></body></html>"
    add("a.txt", WORDS)
    add("a.csv", f"id,nama\n1,{WORDS}\n")
    add("a.tsv", f"id\tnama\n1\t{WORDS}\n")
    add("a.json", json.dumps({"judul": WORDS}))
    add("a.xml", f"<a><b>{WORDS}</b></a>")
    for extension in ("html", "htm", "xhtml"):
        add("a." + extension, html)
    add("a.rtf", rf"{{\rtf1\ansi {{\b {WORDS}}}\par}}")
    add("a.fb2", '<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0"><body><section>'
                 f"<p>{WORDS}</p></section></body></FictionBook>")
    add("a.ipynb", json.dumps({"cells": [{"cell_type": "markdown", "metadata": {}, "source": ["# " + WORDS]}],
                               "metadata": {}, "nbformat": 4, "nbformat_minor": 5}))
    mail = EmailMessage()
    mail["Subject"], mail["From"] = WORDS, "rina@example.org"
    mail.set_content("Isi")
    mail.add_alternative(html, subtype="html")
    add("a.eml", mail.as_bytes())
    for extension in ("mht", "mhtml"):
        add("a." + extension, "MIME-Version: 1.0\r\nContent-Type: text/html; charset=utf-8\r\n"
                              "Content-Transfer-Encoding: base64\r\n\r\n" + base64.encodebytes(html.encode()).decode())
    add("a.msg", compound_file({"__properties_version1.0": fixed(),
                                **substance(p001A001F="IPM.Note", p0037001F=WORDS, p1000001F="Isi")}))

    for extension in ("doc", "dot"):
        add("a." + extension, word([WORDS + "\r"]))
    for extension in ("ppt", "pps", "pot"):
        deck(folder, page(shape(text(WORDS))), name="a." + extension)
        add("a." + extension)
    for extension in ("xls", "xlt"):
        save(add("a." + extension), workbook([("Data", 0, label(0, 0, 0))], [WORDS]))
    test_xlsb_workbook(folder)
    add("book.xlsb", holds="Tänk")

    write_odf(add("a.odt"), f"<office:text><text:p>{WORDS}</text:p></office:text>")
    write_odf(add("a.ods"), '<office:spreadsheet><table:table table:name="Data"><table:table-row><table:table-cell '
              f'office:value-type="string"><text:p>{WORDS}</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet>')
    write_odf(add("a.odp"), '<office:presentation><draw:page draw:name="p"><draw:frame><draw:text-box>'
              f"<text:p>{WORDS}</text:p></draw:text-box></draw:frame></draw:page></office:presentation>")
    with ZipFile(add("a.epub"), "w") as book:
        book.writestr("mimetype", "application/epub+zip")
        book.writestr("META-INF/container.xml", '<container xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles>'
                      '<rootfile full-path="b.opf" media-type="application/oebps-package+xml"/></rootfiles></container>')
        book.writestr("b.opf", '<package xmlns="http://www.idpf.org/2007/opf"><manifest><item id="c" href="c.xhtml" '
                      'media-type="application/xhtml+xml"/></manifest><spine><itemref idref="c"/></spine></package>')
        book.writestr("c.xhtml", html.replace("<html>", '<html xmlns="http://www.w3.org/1999/xhtml">'))

    scan = Image.new("RGB", (900, 300), "white")
    ImageDraw.Draw(scan).text((60, 100), WORDS, fill="black", font=ImageFont.load_default(40))
    for extension in ("png", "jpg", "jpeg", "tif", "tiff", "bmp", "webp", "gif"):
        scan.save(add("scan." + extension))
    scan.save(add("scan.pdf"), resolution=100)
    _locked_pdf(add(LOCKED, holds="The secret plan"), PASSWORD)

    document = Document()
    document.add_heading(WORDS, 1)
    document.add_picture(str(folder / "scan.png"))
    document.save(add("a.docx"))
    document = Document()
    insert(document, document.add_paragraph("Before"), embedded_workbook("Shown"))
    document.save(add("embedded.docx", holds="| Pen Shown | 2500 |"))
    book = Workbook()
    book.active.append([WORDS, 7])
    book.save(add("a.xlsx"))
    slides = Presentation()
    slides.slides.add_slide(slides.slide_layouts[5]).shapes.title.text = WORDS
    slides.save(add("a.pptx"))
    for plain, (kind, others) in VARIANTS.items():
        for extension, other in others.items():
            rewrite(folder / ("a" + plain), add("a" + extension), lambda name, data: data.replace(kind.encode(), other.encode()))
    return samples
