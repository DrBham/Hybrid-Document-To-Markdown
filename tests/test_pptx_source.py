from io import BytesIO

from pptx import Presentation
from pptx.util import Inches

from document_converter.converters.pptx_source import prepare_pptx


def test_superscript_text_is_escaped_inside_its_tag():
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    run = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1)).text_frame.paragraphs[0].add_run()
    run.text = "a<b"
    run.font._rPr.set("baseline", "30000")
    source = BytesIO()
    deck.save(source)

    package, _warnings = prepare_pptx(source.getvalue(), include_hidden=False)

    text = Presentation(BytesIO(package)).slides[0].shapes[0].text_frame.text
    assert text == "<sup>a&lt;b</sup>"
