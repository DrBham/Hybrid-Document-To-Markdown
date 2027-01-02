"""Word and PowerPoint: signs, numbers, links and fixed text that are easily lost, and files with one damaged part."""
from io import BytesIO
import re
import struct
import zipfile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import parse_xml
from PIL import Image
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE
from pptx.util import Inches
import pytest

from document_converter.converters.docx_structure import symbol_text
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter
from test_legacy_powerpoint import BODY, deck, look, number, page, record, shape, text
from test_legacy_word import IN_TABLE, cells, word

W = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" '
     'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')
P = ('xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
     'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')


def convert(path, content=None):
    if content is not None:
        path.write_bytes(content if isinstance(content, bytes) else content.encode())
    return ConverterRouter(options=ConversionOptions(metadata_mode="omit")).convert(path)


def saved(document, path):
    document.save(path)
    return convert(path)


def rewrite(path, change):
    """Save a package again after ``change`` was made to {name: bytes}."""
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    change(parts)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in parts.items():
            archive.writestr(name, data)
    return path


def picture(color="red"):
    data = BytesIO()
    Image.new("RGB", (60, 40), color).save(data, "PNG")
    return data


# Word -------------------------------------------------------------------------------------


def field(code):
    """A field without a stored result."""
    run = f"<w:r {W}>%s</w:r>"
    return [parse_xml(run % part) for part in ('<w:fldChar w:fldCharType="begin"/>', f"<w:instrText>{code}</w:instrText>",
                                               '<w:fldChar w:fldCharType="end"/>')]


def word_art(words):
    return parse_xml(f'<w:r {W}><w:pict><v:shape id="art" type="#_x0000_t136"><v:textpath string="{words}"/></v:shape></w:pict></w:r>')


def test_signs_typed_in_a_symbol_font_become_readable(tmp_path):
    document = Document()
    paragraph = document.add_paragraph()
    for words, font in (("Dose 5 ", None), ("\uf06d", "Symbol"), ("g, error ", None), ("\uf0b1", "Symbol"), ("2, ", None),
                        ("\uf0fc", "Wingdings"), (" passed", None)):
        paragraph.add_run(words).font.name = font
    assert saved(document, tmp_path / "signs.docx").markdown.strip() == "Dose 5 μg, error ±2, ✓ passed"


def test_word_art_of_older_files_is_read_in_the_text_and_as_a_watermark(tmp_path):
    document = Document()
    document.add_paragraph()._p.append(word_art("ANNUAL REPORT"))
    document.add_paragraph("Body")
    document.sections[0].header.paragraphs[0]._p.append(word_art("DRAFT"))
    markdown = saved(document, tmp_path / "art.docx").markdown
    assert markdown.startswith("ANNUAL REPORT\n\nBody") and "- DRAFT" in markdown


@pytest.mark.parametrize("code, shown", [
    (r"EQ \f(1,2)", r"Add [Field: EQ \f(1,2)] here"), ("LISTNUM", "Add [Field: LISTNUM] here"), ("AUTONUMLGL", "Add [Field: AUTONUMLGL] here"),
    (r'SYMBOL 211 \f "Symbol"', "Add © here"), ("SYMBOL 8364", "Add € here"), ("MACROBUTTON NoMacro type a name", "Add type a name here"),
])
def test_a_field_that_word_draws_by_itself_leaves_a_mark(tmp_path, code, shown):
    document = Document()
    paragraph = document.add_paragraph("Add ")
    for run in field(code):
        paragraph._p.append(run)
    paragraph.add_run(" here")
    assert saved(document, tmp_path / "field.docx").markdown.strip() == shown


@pytest.mark.parametrize("code, shown", [
    (r'SYMBOL 169 \f "Arial" \s 10', "Add © here"), (r'SYMBOL 163 \f "Times New Roman"', "Add £ here"), (r'SYMBOL 149 \f "Arial"', "Add • here"),
    (r"SYMBOL 61692 \f Wingdings", "Add ✓ here"), (r"SYMBOL 55296 \u", "Add here"), (r"SYMBOL 65535 \u", "Add here"), ("SYMBOL ²", "Add here"),
])
def test_a_symbol_field_gives_the_sign_of_its_own_font_and_an_odd_number_costs_only_the_sign(tmp_path, code, shown):
    document = Document()
    paragraph = document.add_paragraph("Add ")
    for run in field(code):
        paragraph._p.append(run)
    paragraph.add_run(" here")
    assert " ".join(saved(document, tmp_path / "symbol.docx").markdown.split()) == shown


def test_private_characters_follow_the_font_of_a_style_and_icons_stay_as_they_are(tmp_path):
    document = Document()
    document.styles.add_style("Tick", WD_STYLE_TYPE.CHARACTER).font.name = "Wingdings"
    document.add_paragraph().add_run("\uf0fc passed", style="Tick")
    document.add_paragraph().add_run("\uf0e0 mail \uf0a2 bell").font.name = "FontAwesome"
    assert saved(document, tmp_path / "fonts.docx").markdown.strip() == "✓ passed\n\n\uf0e0 mail \uf0a2 bell"


def test_word_art_stands_apart_from_the_text_beside_it(tmp_path):
    document = Document()
    title, header = document.add_paragraph("The first sentence."), document.sections[0].header.paragraphs[0]
    header.text = "Head office"
    for paragraph, words in ((title, "ANNUAL REPORT"), (header, "DRAFT")):
        paragraph.runs[0]._r.addprevious(word_art(words))
    markdown = saved(document, tmp_path / "beside.docx").markdown
    assert markdown.startswith("ANNUAL REPORT The first sentence.") and "- DRAFT Head office" in markdown


def test_hidden_word_art_and_hidden_fields_are_left_out(tmp_path):
    document = Document()
    paragraph = document.add_paragraph("Body")
    for run in (word_art("SECRET TITLE"), *field("LISTNUM")):
        run.insert(0, parse_xml(f"<w:rPr {W}><w:vanish/></w:rPr>"))
        paragraph._p.append(run)
    result = saved(document, tmp_path / "hidden.docx")
    assert result.markdown.strip() == "Body" and any("Hidden" in warning for warning in result.warnings)


def test_a_drawn_field_of_rtf_leaves_a_mark_and_a_field_with_a_result_does_not(tmp_path):
    result = convert(tmp_path / "field.rtf", r"{\rtf1 {\field{\*\fldinst AUTONUMLGL}} The tenant pays {\field{\*\fldinst EQ 1}{\fldrslt 7}} euros.\par}")
    assert result.markdown.strip() == "[Field: AUTONUMLGL] The tenant pays 7 euros."


def test_cells_beyond_the_number_that_a_row_declares_are_kept(tmp_path):
    row, declared = [(0, IN_TABLE)], (0, cells((0, 1000, 2000), (0, 0)))
    content = word(["A\7B\7\7", "one\7two\7three\7four\7\7", "end\r"], paragraphs=[*row * 2, declared, *row * 4, declared])
    result = convert(tmp_path / "rows.doc", content)
    assert re.findall("one|two|three|four|end", result.markdown) == ["one", "two", "three", "four", "end"]
    assert any("damaged" in warning for warning in result.warnings)
    sound = convert(tmp_path / "sound.doc", word(["A\7B\7\7", "one\7two\7\7", "end\r"], paragraphs=[*row * 2, declared, *row * 2, declared]))
    assert "| one | two |" in sound.markdown and not any("damaged" in warning for warning in sound.warnings)


@pytest.mark.parametrize("kind", ["footnote", "endnote"])
def test_a_picture_in_a_note_is_written_as_html_like_the_note(tmp_path, kind):
    document = Document()
    document.add_paragraph("Claim").add_run()._r.append(parse_xml(f'<w:{kind}Reference {W} w:id="3"/>'))
    drawing = document.add_paragraph().add_run().add_picture(picture())._inline.getparent()
    drawing.getparent().getparent().getparent().remove(drawing.getparent().getparent())

    def add_note(parts):
        from lxml import etree
        relations = "word/_rels/document.xml.rels"
        image = re.search(rb'<Relationship [^>]*relationships/image"[^>]*>', parts[relations])[0]
        parts[f"word/{kind}s.xml"] = (f'<w:{kind}s {W}><w:{kind} w:id="3"><w:p><w:r><w:t>See the map </w:t></w:r><w:r>'.encode()
                                      + etree.tostring(drawing) + f"</w:r></w:p></w:{kind}></w:{kind}s>".encode())
        parts[f"word/_rels/{kind}s.xml.rels"] = (b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                                                 + image + b"</Relationships>")
        parts[relations] = parts[relations].replace(b"</Relationships>", (
            f'<Relationship Id="rIdNotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}s" '
            f'Target="{kind}s.xml"/></Relationships>').encode())
        parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(b"</Types>", (
            f'<Override PartName="/word/{kind}s.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}s+xml"/>'
            "</Types>").encode())

    document.save(tmp_path / "note.docx")
    note = re.search(f'<li id="{kind}-3">.*?</li>', convert(rewrite(tmp_path / "note.docx", add_note)).markdown, re.S)[0]
    assert "See the map" in note and re.search('<img [^>]*src="data:image/png', note) and "![" not in note


# PowerPoint -------------------------------------------------------------------------------


def new_slide(presentation, *lines, layout=6):
    """A slide with one text box; its paragraphs are ``lines``."""
    slide = presentation.slides.add_slide(presentation.slide_layouts[layout])
    box = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(4), Inches(2))
    box.text_frame.text = "\n".join(lines)
    return slide, box


def add_click(slide, shape, address):
    relation = slide.part.relate_to(address, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    shape._element._nvXxPr.cNvPr.append(parse_xml(f'<a:hlinkClick {P} r:id="{relation}"/>'))


def test_numbers_of_a_text_box_start_again_when_their_kind_or_start_changes(tmp_path):
    presentation = Presentation()
    kinds = [("arabicPeriod", 1)] * 2 + [("arabicPeriod", 7)] * 2 + [("romanUcPeriod", 1)] * 2 + [("alphaUcPeriod", 1)] * 2 + [("circleNumDbPlain", 1)] * 2
    _, box = new_slide(presentation, *(f"item {index}" for index in range(len(kinds))))
    for paragraph, (kind, start) in zip(box.text_frame.paragraphs, kinds):
        paragraph._p.get_or_add_pPr().append(parse_xml(f'<a:buAutoNum {P} type="{kind}" startAt="{start}"/>'))
    markdown = saved(presentation, tmp_path / "numbers.pptx").markdown
    assert re.findall(r"^(?:- )?(\S+) item", markdown, re.M) == ["1.", "2.", "7.", "8.", "I.", "II.", "A.", "B.", "①", "②"]


def test_a_list_goes_on_after_the_points_below_it_until_its_kind_changes(tmp_path):
    presentation = Presentation()
    kinds = (0, "alphaLcParenR"), (1, "romanLcPeriod"), (1, "romanLcPeriod"), (0, "alphaLcParenR"), (0, "alphaUcPeriod")
    _, box = new_slide(presentation, "one", "below", "below", "two", "other")
    for paragraph, (level, kind) in zip(box.text_frame.paragraphs, kinds):
        paragraph.level = level
        paragraph._p.get_or_add_pPr().append(parse_xml(f'<a:buAutoNum {P} type="{kind}"/>'))
    markdown = saved(presentation, tmp_path / "levels.pptx").markdown
    assert re.findall(r"- (\S+) (?:one|below|two|other)", markdown) == ["a)", "i.", "ii.", "b)", "A."]


def test_numbers_of_an_old_presentation_start_again_when_their_kind_changes(tmp_path):
    kinds = [(1, 1), (1, 1), (7, 1), (7, 1), (3, 1), (3, 1), (3, 5)]  # A. A. I. I. 1. 1. 5.
    lines = [f"item {index}" for index in range(len(kinds))]
    words = text("\r".join(lines), 4, look([(len(line) + 1, 0, 1) for line in lines],
                                           [(len(line) + 1, index << 10, 0) for index, line in enumerate(lines)]))
    numbering = b"".join(number(3 << 24) + struct.pack("<HHH", 1, kind, start) + number(0, 0) for kind, start in kinds)
    tag = record(0x1388, record(0x138A, record(0xFBA, "___PPT9".encode("utf-16-le")), record(0x138B, record(0xFAC, numbering))))
    markdown = convert(deck(tmp_path, page(shape(words, (0, 200, 500, 400), BODY, data=tag)))).markdown
    assert re.findall(r"^(?:- )?(\S+) item", markdown, re.M) == ["A.", "B.", "I.", "II.", "1.", "2.", "5."]


def test_circled_numbers_of_an_old_presentation_are_written_as_such(tmp_path):
    lines = ["item one", "item two"]
    words = text("\r".join(lines), 4, look([(9, 0, 1)] * 2, [(9, index << 10, 0) for index in range(2)]))
    numbering = b"".join(number(3 << 24) + struct.pack("<HHH", 1, 0x12, 1) + number(0, 0) for _ in lines)
    tag = record(0x1388, record(0x138A, record(0xFBA, "___PPT9".encode("utf-16-le")), record(0x138B, record(0xFAC, numbering))))
    markdown = convert(deck(tmp_path, page(shape(words, (0, 200, 500, 400), BODY, data=tag)))).markdown
    assert re.findall(r"^- (\S+) item", markdown, re.M) == ["①", "②"]


def test_links_on_a_title_and_on_a_button_without_text_are_kept(tmp_path):
    presentation = Presentation()
    slide = new_slide(presentation, "Plain text", layout=5)[0]
    slide.shapes.title.text = "Linked title"
    add_click(slide, slide.shapes.title, "https://example.org/title")
    add_click(slide, slide.shapes.add_shape(1, 0, Inches(6), Inches(1), Inches(1)), "https://example.org/button")
    markdown = saved(presentation, tmp_path / "buttons.pptx").markdown
    assert re.search(r"^# \[Linked title\]\(<?https://example\.org/title>?\)$", markdown, re.M)
    assert "<https://example.org/button>" in markdown and "\nPlain text\n" in markdown


def test_links_on_a_whole_shape_and_on_a_picture_are_kept(tmp_path):
    presentation = Presentation()
    slide, box = new_slide(presentation, "Register here")
    add_click(slide, box, "https://example.org/register")
    image = slide.shapes.add_picture(picture(), 0, 0)
    add_click(slide, image, "https://example.org/map")
    unsafe = slide.shapes.add_textbox(0, Inches(6), Inches(2), Inches(1))
    unsafe.text_frame.text = "Run this"
    add_click(slide, unsafe, "javascript:alert(1)")
    plain = slide.shapes.add_textbox(0, Inches(7), Inches(2), Inches(1))
    plain.text_frame.text = "Without a link"
    markdown = saved(presentation, tmp_path / "links.pptx").markdown
    assert re.search(r"^\[Register here\]\(<?https://example\.org/register>?\)$", markdown, re.M)
    assert re.search(r"^\[!\[[^\]]*\]\[[^\]]*\]\]\(<?https://example\.org/map>?\)$", markdown, re.M)
    assert "\nRun this\n" in markdown and "\nWithout a link\n" in markdown and "javascript" not in markdown


def test_fixed_text_of_the_template_is_listed_once_and_only_where_a_slide_shows_it(tmp_path):
    presentation = Presentation()
    shown, hidden = presentation.slide_layouts[6], presentation.slide_layouts[5]
    for holder, words in ((shown, "CONFIDENTIAL"), (shown.slide_master, "Main street 1"), (hidden, "Never shown")):
        holder.shapes._spTree.append(parse_xml(
            f'<p:sp {P}><p:nvSpPr><p:cNvPr id="90" name="Fixed"/><p:cNvSpPr txBox="1"/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr/>'
            f"<p:txBody><a:bodyPr/><a:p><a:r><a:t>{words}</a:t></a:r></a:p></p:txBody></p:sp>"))
    new_slide(presentation, "Alone", layout=5)[0]._element.set("showMasterSp", "0")
    for index in range(2):
        new_slide(presentation, f"Point {index}")
    result = saved(presentation, tmp_path / "template.pptx")
    assert result.markdown.endswith("## Headers and footers\n\n- CONFIDENTIAL\n- Main street 1")
    assert "Never shown" not in result.markdown and "Click to edit" not in result.markdown and result.warnings


def test_the_slide_number_and_hidden_shapes_of_the_template_are_no_fixed_text(tmp_path):
    presentation = Presentation()
    number_field = '<a:fld id="{B0B0B0B0-0000-0000-0000-000000000001}" type="slidenum"><a:rPr/><a:t>‹#›</a:t></a:fld>'
    for hidden, words in ((0, number_field), (1, "<a:r><a:t>Help for authors</a:t></a:r>")):
        presentation.slide_layouts[6].shapes._spTree.append(parse_xml(
            f'<p:sp {P}><p:nvSpPr><p:cNvPr id="9{hidden}" name="Fixed" hidden="{hidden}"/><p:cNvSpPr txBox="1"/><p:nvPr userDrawn="1"/></p:nvSpPr>'
            f"<p:spPr/><p:txBody><a:bodyPr/><a:p>{words}</a:p></p:txBody></p:sp>"))
    new_slide(presentation, "Point")
    result = saved(presentation, tmp_path / "number.pptx")
    assert result.markdown.strip().endswith("Point") and "Headers and footers" not in result.markdown and not result.warnings


# Damage -----------------------------------------------------------------------------------


@pytest.fixture(scope="module")
def slides():
    presentation = Presentation()
    for index in range(4):
        slide = presentation.slides.add_slide(presentation.slide_layouts[1])
        slide.shapes.title.text, slide.placeholders[1].text = f"Topic {index}", f"Point {index}"
        slide.notes_slide.notes_text_frame.text = f"Remark {index}"
    data = BytesIO()
    presentation.save(data)
    return data.getvalue()


def lost(data):
    return b""


def second_colon(data):
    return data.replace(b"<a:bodyPr", b"<a::bodyPr", 1).replace(b"<p:clrMapOvr", b"<p::clrMapOvr", 1)


@pytest.mark.parametrize("part, change, kept", [
    ("ppt/slides/slide2.xml", lost, "023"),
    ("ppt/slides/slide2.xml", second_colon, "0123"),
    ("ppt/slides/_rels/slide2.xml.rels", lost, "0123"),
    ("ppt/slideLayouts/slideLayout2.xml", lost, "0123"),
    ("ppt/slideLayouts/slideLayout9.xml", lambda data: data[:68], "0123"),
    ("ppt/slideLayouts/_rels/slideLayout2.xml.rels", lambda data: data[:80], "0123"),
    ("ppt/slideMasters/slideMaster1.xml", lost, "0123"),
])
def test_one_damaged_part_does_not_cost_the_presentation(tmp_path, slides, part, change, kept):
    path = tmp_path / "damaged.pptx"
    path.write_bytes(slides)
    result = convert(rewrite(path, lambda parts: parts.update({part: change(parts[part])})))
    assert re.findall(r"Topic (\d)", result.markdown) == list(kept) and re.findall(r"Point (\d)", result.markdown) == list(kept)
    assert any("damaged" in warning for warning in result.warnings)


SLIDE, RELATIONS = "ppt/slides/slide2.xml", "ppt/slides/_rels/slide2.xml.rels"


@pytest.mark.parametrize("part, old, new, kept", [
    (SLIDE, b"<p:cSld>", b"<k:cSld>", "023"),
    (SLIDE, b"presentationml/2006/main", b"presentationml/2006/maio", "0123"),
    (RELATIONS, b"package/2006/relationships", b"package/2006/relationshipr", "0123"),
    (RELATIONS, b" Target=", b" Tarfet=", "0123"),
])
def test_one_changed_letter_does_not_cost_the_presentation(tmp_path, slides, part, old, new, kept):
    path = tmp_path / "letter.pptx"
    path.write_bytes(slides)
    result = convert(rewrite(path, lambda parts: parts.update({part: parts[part].replace(old, new, 1)})))
    assert re.findall(r"Topic (\d)", result.markdown) == list(kept) and any("damaged" in warning for warning in result.warnings)


@pytest.mark.parametrize("part, kept", [(SLIDE, "023"), (RELATIONS, "0123")])
def test_a_part_cut_in_the_middle_does_not_cost_the_presentation(tmp_path, slides, part, kept):
    path = tmp_path / "cut.pptx"
    path.write_bytes(slides)
    result = convert(rewrite(path, lambda parts: parts.update({part: parts[part][:len(parts[part]) // 2]})))
    assert set(kept) <= set(re.findall(r"Topic (\d)", result.markdown)) and any("damaged" in warning for warning in result.warnings)


def test_a_slide_without_its_layout_keeps_its_speaker_notes(tmp_path, slides):
    path = tmp_path / "layout.pptx"
    path.write_bytes(slides)
    markdown = convert(rewrite(path, lambda parts: parts.update({
        RELATIONS: parts[RELATIONS].replace(b"relationships/slideLayout", b"relationships/slideLayoub", 1)}))).markdown
    assert re.findall(r"Remark (\d)", markdown) == list("0123") and re.findall(r"Point (\d)", markdown) == list("0123")


@pytest.mark.parametrize("part, old, new", [
    ("word/styles.xml", b"<w:rsid ", b"<W:rsid "), ("word/_rels/document.xml.rels", b" Target=", b" Tarfet=")])
def test_one_changed_letter_does_not_cost_a_word_document(tmp_path, part, old, new):
    document = Document()
    for index in range(4):
        document.add_paragraph(f"Point {index}")
    document.save(tmp_path / "letter.docx")
    result = convert(rewrite(tmp_path / "letter.docx", lambda parts: parts.update({part: parts[part].replace(old, new, 1)})))
    assert re.findall(r"Point (\d)", result.markdown) == list("0123") and any("damaged" in warning for warning in result.warnings)


def test_a_damaged_slide_of_a_strict_presentation_costs_only_itself(tmp_path, slides):
    def strict(parts):
        for name in parts:
            parts[name] = re.sub(rb"http://schemas\.openxmlformats\.org/(presentationml|drawingml|officeDocument)/2006/",
                                 rb"http://purl.oclc.org/ooxml/\1/", parts[name])
        parts[SLIDE] = b""

    path = tmp_path / "strict.pptx"
    path.write_bytes(slides)
    assert re.findall(r"Topic (\d)", convert(rewrite(path, strict)).markdown) == ["0", "2", "3"]


def test_a_round_bullet_is_one_in_every_font_and_icons_of_other_fonts_stay():
    assert symbol_text("\uf0b7 one", "Calibri") == symbol_text("\uf0b7 one", "SymbolMT") == "\u2022 one"
    assert symbol_text("\uf0fc", "Wingdings-Regular") == "\u2713"
    assert symbol_text("\uf0e0", "FontAwesome") == "\uf0e0"
