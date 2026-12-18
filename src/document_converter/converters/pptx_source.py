"""Adjust a presentation in memory before Markdown conversion."""
import html
from io import BytesIO

from lxml import etree
from pptx import Presentation

from ..core.serialization import TAG_LIKE, markdown_link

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
                run.text = f"<{tag}>{html.escape(run.text.replace("\\<", "<"), quote=False)}</{tag}>"


def _mark_links(frame):
    """Write run hyperlinks as Markdown links; the slide writer keeps only their text."""
    for paragraph in frame.paragraphs:
        for run in paragraph.runs:
            try:
                address = run.hyperlink.address
            except KeyError:  # the link names a relationship the slide does not have
                continue
            # Labels were tag-escaped already; markdown_link escapes them once more.
            link = markdown_link(run.text.replace("\\<", "<"), address) if address and run.text.strip() else None
            if link:
                run.text = link


def _escape_tag_text(deck):
    """Slide text like "<img onerror=...>" must stay literal; the writer emits it as raw Markdown."""
    for part in deck.part.package.iter_parts():
        if str(part.partname).startswith(("/ppt/slides/", "/ppt/notesSlides/", "/ppt/charts/")):
            root = getattr(part, "_element", None)  # chart style parts load as raw blobs
            for element in root.iter() if root is not None else ():
                text = etree._Element.text.__get__(element)  # oxml classes shadow .text
                if isinstance(element.tag, str) and text and TAG_LIKE.search(text):
                    etree._Element.text.__set__(element, TAG_LIKE.sub(r"\\<", text))


def prepare_pptx(data: bytes, include_hidden: bool):
    """Empty hidden slides (keeping slide numbers), escape tag-like text and mark sup/subscripts."""
    deck = Presentation(BytesIO(data))
    _escape_tag_text(deck)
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
            _mark_links(frame)
            _mark_baseline(frame)
    output = BytesIO()
    deck.save(output)
    warnings = (HIDDEN_WARNING.format(", ".join(map(str, hidden))),) if hidden else ()
    return output.getvalue(), warnings
