"""Adjust a presentation in memory before Markdown conversion."""
import html
from io import BytesIO

from pptx import Presentation

HIDDEN_WARNING = "Hidden slides were skipped: {}"


def _text_frames(shapes):
    for shape in shapes:
        if shape.shape_type == 6:  # group
            yield from _text_frames(shape.shapes)
        elif shape.has_text_frame:
            yield shape.text_frame
        elif getattr(shape, "has_table", False) and shape.has_table:
            for cell in shape.table.iter_cells():
                yield cell.text_frame


def _mark_baseline(frame):
    for paragraph in frame.paragraphs:
        for run in paragraph.runs:
            properties = run._r.rPr
            offset = int(properties.get("baseline", "0").rstrip("%") or 0) if properties is not None else 0
            if offset and run.text.strip():
                tag = "sup" if offset > 0 else "sub"
                run.text = f"<{tag}>{html.escape(run.text, quote=False)}</{tag}>"


def prepare_pptx(data: bytes, include_hidden: bool):
    """Empty hidden slides (keeping slide numbers) and mark sup/subscripts."""
    deck = Presentation(BytesIO(data))
    hidden = []
    for number, slide in enumerate(deck.slides, 1):
        if not include_hidden and slide._element.get("show") in {"0", "false"}:
            hidden.append(number)
            for shape in list(slide.shapes):
                shape._element.getparent().remove(shape._element)
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
                slide.notes_slide.notes_text_frame.text = ""
            continue
        for frame in _text_frames(slide.shapes):
            _mark_baseline(frame)
    output = BytesIO()
    deck.save(output)
    warnings = (HIDDEN_WARNING.format(", ".join(map(str, hidden))),) if hidden else ()
    return output.getvalue(), warnings
