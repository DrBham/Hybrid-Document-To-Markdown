"""PDF reading order: automatic column detection and paragraph rebuilding."""
import re

from document_converter.converters.pdf_converter import _Heading, _heading_levels, _heading_markdown
from document_converter.converters.pdf_text import annotations_to_markdown
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter
from tools.benchmark_files import make_pdf


def text(x, y, value, size=12):
    return f"BT /F1 {size} Tf {x} {y} Td ({value}) Tj ET"


def two_column_page():
    commands = [
        text(40, 760, "Report title across the whole page width", 18),
        text(40, 730, "This summary line runs across the full page width before the columns start"),
        text(40, 716, "and its second line also crosses the middle of the page as one paragraph."),
    ]
    for row in range(8):
        y = 680 - row * 14
        commands.append(text(40, y, f"left line {row} keeps the first column"))
        commands.append(text(320, y, f"right line {row} keeps the second column"))
    commands.append(text(295, 30, "1"))
    return "\n".join(commands)


def convert(path, **options):
    return ConverterRouter(options=ConversionOptions(pdf_mode="text", **options)).convert(path)


def test_two_columns_read_left_then_right_below_a_full_width_header(tmp_path):
    source = tmp_path / "columns.pdf"
    make_pdf(source, [two_column_page()])
    result = convert(source)
    markdown = result.markdown

    order = ["# Report title", "This summary line", "left line 0", "left line 7", "right line 0", "right line 7"]
    positions = [markdown.index(value) for value in order]
    assert positions == sorted(positions)
    # Wrapped lines become one paragraph instead of one paragraph per line.
    assert "left line 0 keeps the first column left line 1" in markdown
    assert "width before the columns start and its second line" in markdown
    assert "\n1\n" not in markdown + "\n"  # footer page number dropped
    assert any("several columns" in warning for warning in result.warnings)


def test_forced_single_column_keeps_rows_together(tmp_path):
    source = tmp_path / "columns.pdf"
    make_pdf(source, [two_column_page()])
    markdown = convert(source, pdf_columns=1).markdown
    assert markdown.index("left line 0") < markdown.index("right line 0") < markdown.index("left line 1")


def test_single_column_text_with_a_chance_gap_is_not_split(tmp_path):
    commands = []
    for row in range(10):
        y = 700 - row * 14
        if row in (3, 4, 5):
            commands.append(text(40, y, f"row {row} begins here"))
            commands.append(text(320, y, f"row {row} ends here"))
        else:
            commands.append(text(40, y, f"row {row} is one ordinary line of prose that crosses the middle"))
    source = tmp_path / "single.pdf"
    make_pdf(source, ["\n".join(commands)])
    result = convert(source)
    markdown = result.markdown
    positions = [markdown.index(value) for value in
                 ["row 3 begins", "row 3 ends", "row 4 begins", "row 4 ends", "row 5 begins", "row 5 ends"]]
    assert positions == sorted(positions)
    assert not any("several columns" in warning for warning in result.warnings)


def test_page_markers_stay_out_of_the_readable_heading_outline(tmp_path):
    source = tmp_path / "columns.pdf"
    make_pdf(source, [two_column_page()])
    assert "## Page 1" in convert(source).markdown
    readable = convert(source, metadata_mode="omit").markdown
    assert "## Page 1" not in readable and "<!-- Page 1 -->" in readable


def test_heading_levels_follow_numbering_then_size():
    headings = [_Heading("Judul utama", 18), _Heading("Abstract", 12), _Heading("2. METODE", 12),
                _Heading("2.1 Alat dan bahan", 10), _Heading("Catatan", 10)]
    levels = _heading_levels(headings, 10)
    assert [_heading_markdown(heading, levels) for heading in headings] == [
        "# Judul utama", "## Abstract", "## 2. METODE", "### 2.1 Alat dan bahan", "### Catatan"]


def markdown_of(tmp_path, *pages, patches=(), **options):
    """Convert pages given as lists of commands; ``patches`` edit the finished PDF bytes."""
    source = tmp_path / "page.pdf"
    make_pdf(source, ["\n".join(commands) for commands in pages])
    for old, new in patches:
        content = source.read_bytes()
        assert old in content
        source.write_bytes(content.replace(old, new))
    return convert(source, metadata_mode="omit", **options)


def lines(x, y, *values, size=12, step=14):
    return [text(x, y - row * step, value, size) for row, value in enumerate(values)]


def test_line_end_hyphens_join_words_but_keep_compounds(tmp_path):
    markdown = markdown_of(tmp_path, lines(
        40, 700,
        "Every network needs a careful configuration before the site opens, and the confi-",
        "guration must be written down. A well-known rule says that a system is only well-",
        "known when somebody other than its author can repeat the steps from the notes.",
    )).markdown
    assert "and the configuration must" in markdown
    assert "only well-known when" in markdown


def test_shadows_and_text_drawn_twice_for_a_bold_look_are_read_once(tmp_path):
    shadowed = [text(72.9 + 2.6, 700 - 2.6, "Annual Report", 66), text(72.9, 700, "Annual Report", 66)]
    bold = [text(72, 600, "Balloon will sell 11 books"), text(72.4, 600, "Balloon will sell 11 books")]
    markdown = markdown_of(tmp_path, [*shadowed, *bold, text(72, 560, "Aaaa.... llll 1111 iiii")]).markdown
    assert "Annual Report" in markdown and "Balloon will sell 11 books" in markdown
    assert markdown.count("Annual") == markdown.count("Balloon") == 1
    assert "Aaaa.... llll 1111 iiii" in markdown


def test_raised_and_lowered_characters_become_sup_and_sub(tmp_path):
    markdown = markdown_of(tmp_path, [
        text(40, 700, "The mass is 10"), text(118.1, 705, "20", 7), text(130, 700, "kg and water is H"),
        text(222.8, 698, "2", 7), text(227, 700, "O in every sample."),
    ]).markdown
    assert "10<sup>20</sup> kg" in markdown
    assert "H<sub>2</sub>O" in markdown


def test_label_lines_keep_their_line_breaks_and_prose_is_joined(tmp_path):
    markdown = markdown_of(tmp_path, [
        *lines(40, 740, "PT Cahaya Abadi", "Jl. Sudirman Kav. 12", "Jakarta 10220"),
        *lines(40, 660, "This paragraph is long enough to reach the right edge of the text block and then",
               "it goes on with [12] on the next line without any break in the sentence at all, so",
               "[13] must not start a list here."),
    ]).markdown
    assert "PT Cahaya Abadi  \nJl. Sudirman Kav. 12  \nJakarta 10220" in markdown
    assert "and then it goes on with [12] on the next line" in markdown
    assert "at all, so [13] must not" in markdown


def test_ragged_prose_is_joined(tmp_path):
    markdown = markdown_of(tmp_path, lines(
        40, 700, "This letter was typed with its own line ends, which are",
        "ragged, but its sentences go on",
        "over them in lower case all the way to the end of the text.")).markdown
    assert "ends, which are ragged, but its sentences go on over them" in markdown


def test_grid_whose_side_cuts_words_is_read_as_text(tmp_path):
    grid = [f"100 {y} m 500 {y} l S" for y in (720, 690, 660)] + [f"{x} 660 m {x} 720 l S" for x in (100, 300, 500)]
    result = markdown_of(tmp_path, grid + [
        text(60, 700, "Identification"), text(320, 700, "Last name"),
        text(60, 670, "Municipality"), text(320, 670, "State"),
    ])
    assert all(word in result.markdown for word in ("Identification", "Last name", "Municipality", "State"))
    assert any("read as plain text" in warning for warning in result.warnings)


def test_bullets_and_nested_lists(tmp_path):
    bullet = "\\225"  # WinAnsi bullet
    markdown = markdown_of(tmp_path, [
        *lines(40, 740, "Steps to follow in the lab before the test starts:"),
        *lines(40, 710, f"{bullet} Prepare the router", f"{bullet} Test the link"),
        *lines(60, 682, f"{bullet} ping"),
        *lines(40, 668, f"{bullet} Write the report"),
    ], patches=[(b"/BaseFont /Helvetica", b"/BaseFont /Helvetica /Encoding /WinAnsiEncoding")]).markdown
    assert "- Prepare the router\n- Test the link\n    - ping\n- Write the report" in markdown


def test_large_running_text_is_not_a_heading(tmp_path):
    body = "This line of ordinary body text fills the page so that its size is the usual one."
    quote = ["This opening paragraph is set in larger type", "but it is still a paragraph, because it runs over",
             "many lines and it ends with a full stop, which", "is something that a heading would never do here."]
    markdown = markdown_of(tmp_path, [
        text(40, 760, "Annual Report", 20), *lines(40, 720, *quote, size=15, step=18), *lines(40, 600, *[body] * 12),
    ]).markdown
    assert "# Annual Report" in markdown
    assert "\nThis opening paragraph" in markdown


def test_table_without_rules_becomes_a_markdown_table(tmp_path):
    rows = [("Model", "Error", "Time"), ("Small", "12.4", "3.1"), ("Medium", "10.9", "4.7"), ("Large", "9.8", "9.2")]
    commands = [text(40, 740, "The table lists the error of each model on the test set, lower is better.")]
    for row, values in enumerate(rows):
        commands += [text(x, 700 - 14 * row, value) for x, value in zip((60, 200, 300), values)]
    markdown = markdown_of(tmp_path, commands).markdown
    assert "| Model | Error | Time |\n| --- | --- | --- |\n| Small | 12.4 | 3.1 |" in markdown
    assert "| Large | 9.8 | 9.2 |" in markdown


def test_rows_between_horizontal_rules_form_a_table_with_wrapped_cells(tmp_path):
    commands = [f"40 {y} m 560 {y} l S" for y in (720, 700, 664, 644)]
    for y, values in ((706, ("Item", "Qty", "Amount")), (678, ("", "2", "6.900.000")), (650, ("Cable", "3", "3.750.000"))):
        commands += [text(x, y, value) for x, value in zip((45, 400, 480), values) if value]
    commands += lines(45, 686, "Network switch with 24 ports, a rack kit and", "two power supplies")
    markdown = markdown_of(tmp_path, commands).markdown
    assert "| Item | Qty | Amount |" in markdown
    assert "| Network switch with 24 ports, a rack kit and<br>two power supplies | 2 | 6.900.000 |" in markdown


def test_box_around_text_and_white_boxes_are_not_tables(tmp_path):
    box = "40 600 500 100 re S"
    white = "1 1 1 rg 40 400 250 60 re f 290 400 250 60 re f 40 340 250 60 re f 290 340 250 60 re f 0 0 0 rg"
    markdown = markdown_of(tmp_path, [
        box, *lines(50, 660, "A boxed note is still only text.", "It is read as a paragraph."),
        white, text(50, 430, "A sentence that runs across the hidden boxes behind this text without a stop."),
    ]).markdown
    assert "<table" not in markdown and "| --- |" not in markdown
    assert "A boxed note is still only text." in markdown
    assert "A sentence that runs across the hidden boxes behind this text without a stop." in markdown


def test_stacked_numbers_in_a_cell_are_not_glued(tmp_path):
    grid = [f"40 {y} m 440 {y} l S" for y in (700, 670, 640)] + [f"{x} 640 m {x} 700 l S" for x in (40, 240, 440)]
    markdown = markdown_of(tmp_path, grid + [
        text(50, 680, "Name"), text(250, 680, "Score"), text(50, 650, "A"), *lines(250, 659, "73.2", "76.4", step=13),
    ]).markdown
    assert "| A | 73.2<br>76.4 |" in markdown


def test_repeated_headers_and_page_numbers_are_dropped_with_a_warning(tmp_path):
    result = markdown_of(tmp_path, *[
        [text(40, 780, "Annual Operations Report", 9), text(40, 600, f"Body text number {word} stays here."),
         text(280, 20, f"Page {page} of 4", 9)]
        for page, word in enumerate(("one", "two", "three", "four"), 1)
    ])
    assert result.markdown.count("Annual Operations Report") == 1
    assert "of 4" not in result.markdown
    assert all(f"number {word} stays" in result.markdown for word in ("one", "two", "three", "four"))
    assert any("Left out 7 page number(s)" in warning for warning in result.warnings)


def _book(head, foot, size=9, first_line=600, count=5):
    """Pages with a running head and a foot, which are functions of the page number; each has text of its own."""
    words = ("one", "two", "three", "four", "five", "six", "seven", "eight")
    return [[text(40, 770, head(page), size), *lines(40, first_line, f"Text {words[page - 1]} tells a story", f"and goes on for {words[page - 1]}"), text(40, 300, "It ends."),
             text(40, 30, foot(page), 9)] for page in range(1, count + 1)]


def test_a_page_number_inside_a_running_line_is_found(tmp_path):
    roman = ("iv", "v", "vi", "vii", "viii")
    markdown = markdown_of(tmp_path, *_book(
        lambda page: f"Evaluation Report {roman[page - 1]}", lambda page: f"Page {page + 2} GAO-04-559 State Funding")).markdown
    assert markdown.count("Evaluation Report") == markdown.count("GAO-04-559") == 1
    assert all(f"Text {word} tells a story" in markdown for word in ("one", "two", "three", "four", "five"))


def test_a_running_head_above_text_that_starts_in_the_margin_is_found(tmp_path):
    markdown = markdown_of(tmp_path, *_book(
        lambda page: "Journal of Forests", lambda page: f"CRS-{page + 1}", size=15, first_line=740)).markdown
    assert markdown.count("Journal of Forests") == 1 and "CRS-" not in markdown
    assert markdown.count("tells a story") == markdown.count("and goes on for") == 5


def test_a_running_head_with_words_of_its_own_stays_once(tmp_path):
    pages = _book(lambda page: "Wireless Platform", lambda page: "")
    for number, commands in enumerate(pages, 1):
        commands.append(text(500, 770, str(number + 20), 9))
    assert markdown_of(tmp_path, *pages).markdown.count("Wireless Platform") == 1
    pages[0].append(text(40, 200, "The wireless platform is new."))
    assert "Wireless Platform" not in markdown_of(tmp_path, *pages).markdown


def test_the_same_line_at_the_end_or_start_of_full_pages_stays(tmp_path):
    words = ("one", "two", "three", "four", "five", "six")
    answers = [lines(40, 760, *(f"Line {row} of page {word}" for row in range(49)), "A. Eka", "B. Gita",
                     "C. None of these" if number % 2 else f"C. Name {word}") for number, word in enumerate(words)]
    assert markdown_of(tmp_path, *answers).markdown.count("C. None of these") == 3
    slips = [lines(40, 770, "Department: Finance" if number % 2 else "Department: Sales", f"Name: {word}", f"Pay: {word}")
             for number, word in enumerate(words)]
    markdown = markdown_of(tmp_path, *slips).markdown
    assert markdown.count("Department: Finance") == markdown.count("Department: Sales") == 3


def test_titles_and_table_numbers_that_look_like_running_lines_stay(tmp_path):
    titles = ("Plan", "Results", "Results", "Results", "Costs", "Staff", "Next steps", "Thanks")
    slides = markdown_of(tmp_path, *_book(lambda page: titles[page - 1], lambda page: str(page), size=24, count=8)).markdown
    assert slides.count("Results") == 3
    for size, head in ((28, "Question {}"), (14, "Question {}"), (36, "0{}")):
        numbered = markdown_of(tmp_path, *_book(head.format, lambda page: "", size=size)).markdown
        assert all(head.format(number) in numbered for number in range(1, 6))
    tables = markdown_of(tmp_path, *_book(lambda page: f"TABLE {page + 1}", lambda page: str(page))).markdown
    assert all(f"TABLE {number}" in tables for number in range(2, 7))


def test_code_keeps_its_indentation(tmp_path):
    markdown = markdown_of(tmp_path, [
        *lines(40, 700, "def area\\(r\\):"), *lines(68.8, 686, "return r * r"), *lines(40, 672, "print\\(area\\(2\\)\\)"),
    ], patches=[(b"/BaseFont /Helvetica", b"/BaseFont /Courier  ")]).markdown
    assert "```\ndef area(r):\n    return r * r\nprint(area(2))\n```" in markdown


def test_annotation_that_points_back_to_itself_keeps_the_layout(tmp_path):
    annotation = (b"/Annots [<< /Type /Annot /Subtype /Link /Rect [40 690 200 710] /A << /S /URI "
                  b"/URI (https://example.com/a) >> /Loop 3 0 R >>] /Resources")
    source = [text(40, 740, "Report title", 20), text(40, 700, "Read the guide first.")]
    # Tagged PDFs hold such loops in the structure tree; here object 3 refers to itself.
    result = markdown_of(tmp_path, source, patches=[
        (b"/Resources", annotation), (b"/BaseFont /Helvetica", b"/BaseFont /Helvetica /Loop 3 0 R")])
    assert "# Report title" in result.markdown
    assert "https://example.com/a" in result.markdown
    assert not any("layout analysis failed" in warning for warning in result.warnings)


def test_slanted_labels_stay_whole(tmp_path):
    def slanted(x, y, value):
        return f"BT /F1 10 Tf 0.707 0.707 -0.707 0.707 {x} {y} Tm ({value}) Tj ET"
    markdown = markdown_of(tmp_path, [
        *lines(40, 740, "The chart shows the downloads of each month."),
        *[slanted(60 + 25 * n, 500, value) for n, value in enumerate(("Jan 2024", "Feb 2024", "Mar 2024"))],
    ]).markdown
    assert all(value in markdown for value in ("Jan 2024", "Feb 2024", "Mar 2024"))


def test_page_that_pdfium_cannot_load_does_not_fail_the_file(tmp_path, monkeypatch):
    import pypdfium2 as pdfium
    load = pdfium.PdfDocument.get_page

    def broken(self, index):
        if index == 1:
            raise pdfium.PdfiumError("Failed to load page.")
        return load(self, index)

    monkeypatch.setattr(pdfium.PdfDocument, "get_page", broken)
    monkeypatch.setattr(pdfium.PdfDocument, "__getitem__", broken)
    source = tmp_path / "pages.pdf"
    make_pdf(source, [text(40, 700, "First page text."), text(40, 700, "Second page text."), text(40, 700, "Third.")])
    for mode in ("images", "pages"):
        result = ConverterRouter(options=ConversionOptions(pdf_mode=mode)).convert(source)
        assert "First page text." in result.markdown and "Third." in result.markdown
        assert any("PDF page 2 could not be loaded" in warning for warning in result.warnings)


def test_page_text_cannot_become_a_link_or_a_hidden_definition():
    from document_converter.converters.pdf_text import escape_page_text
    assert escape_page_text("[x](javascript:alert(1)) <b> see [3], a[i]") == r"[x\](javascript:alert(1)) \<b> see [3], a[i]"
    assert escape_page_text("[1]: Smith, 2019") == r"[1\]: Smith, 2019"


def test_a_grid_of_sideways_text_is_not_a_table():
    from types import SimpleNamespace
    from document_converter.converters.pdf_tables import _table_keeps_text
    chars = [dict(text="a", x0=i, x1=i + 1, top=1, bottom=2, upright=i < 4) for i in range(10)]
    table = SimpleNamespace(bbox=(0, 0, 10, 10))
    assert not _table_keeps_text(table, [["a" * 10]], SimpleNamespace(chars=chars))
    assert _table_keeps_text(table, [["a" * 10]], SimpleNamespace(chars=[{**c, "upright": True} for c in chars]))


def test_hyphen_vocabulary_ignores_random_page_tokens():
    from document_converter.converters.pdf_text import _LINE_END_HYPHEN, resolve_private_marks
    # The hexadecimal token holds the word "deed", which would make "in-deed" look like a compound.
    assert resolve_private_marks(f"in-{_LINE_END_HYPHEN}deed, in time\n\nHYBRIDPAGE00DEED00") == "indeed, in time\n\nHYBRIDPAGE00DEED00"


WORDS = ("Lorem ipsum dolor", "sit amet elit sed", "do eiusmod temp", "ut labore et mag", "aliqua enim ad", "veniam quis nos")


def test_three_narrow_columns_are_read_one_after_the_other(tmp_path):
    # Narrow gutters, not in the middle of the page.
    commands = [text(40, 740, "A heading across all three columns of the page", 16)]
    for row in range(24):
        for column in range(3):
            commands.append(text(40 + column * 124, 700 - row * 12, f"{WORDS[(row + column) % 6]} {'ABC'[column]}{row:02}", 10))
    source = tmp_path / "three.pdf"
    make_pdf(source, ["\n".join(commands)])
    markdown = convert(source).markdown
    marks = re.findall(r"\b[ABC]\d\d\b", markdown)
    assert marks == [f"{column}{row:02}" for column in "ABC" for row in range(24)]
    assert "|" not in markdown


def test_numbered_references_beside_text_keep_their_numbers(tmp_path):
    commands = []
    for row in range(30):
        commands.append(text(40, 740 - row * 12, f"body line {row:02} of the first column runs on", 10))
        number = f"[{row // 2 + 1}]" if row % 2 == 0 else ""
        commands.append(text(300, 740 - row * 12, number, 10))
        commands.append(text(322, 740 - row * 12, f"reference line {row:02} of a long list", 10))
    source = tmp_path / "references.pdf"
    make_pdf(source, ["\n".join(commands)])
    markdown = convert(source).markdown
    assert markdown.index("body line 29") < markdown.index("[1")
    assert re.search(r"\[3\\?\] reference line 04", markdown)


def test_tightly_set_words_without_spaces_are_kept_apart(tmp_path):
    source = tmp_path / "tight.pdf"
    words = "Seek out a mattress that makes you feel".split()
    # Every word is placed on its own, one point after the one before.
    widths = {c: w for c, w in zip("Sekoutamrshfyl", (667, 556, 500, 556, 556, 278, 556, 833, 333, 500, 556, 278, 500, 222))}
    x, commands = 40.0, []
    for word in words:
        commands.append(text(round(x, 2), 700, word, 10))
        x += sum(widths[c] for c in word) / 100 + 1.2
    make_pdf(source, ["\n".join(commands)])
    assert " ".join(words) in convert(source).markdown


def test_page_set_sideways_is_read_like_an_upright_one(tmp_path):
    def sideways(x, y, value, size=12):
        return f"BT /F1 {size} Tf 0 1 -1 0 {x} {y} Tm ({value}) Tj ET"

    commands = [sideways(60, 60, "Sideways title", 20)]
    for row in range(5):
        for column, value in enumerate(("Item", "Amount", "Total") if row == 0 else (f"part{row}", f"{row}1", f"{row}2")):
            commands.append(sideways(120 + row * 18, 60 + column * 150, value))
    source = tmp_path / "sideways.pdf"
    make_pdf(source, ["\n".join(commands)])
    result = convert(source)
    assert "Sideways title" in result.markdown
    assert "| part3 | 31 | 32 |" in result.markdown
    assert any("Rotated text" in warning for warning in result.warnings)


def test_watermark_is_kept_once_and_apart_from_the_text(tmp_path):
    mark = "BT /F1 60 Tf 0.7 0.7 -0.7 0.7 150 250 Tm (DRAFT) Tj ET"
    pages = ["\n".join([mark, *(text(40, 700 - row * 14, f"page {page} line {row} of the body text") for row in range(30))])
             for page in range(4)]
    source = tmp_path / "watermark.pdf"
    make_pdf(source, pages)
    result = convert(source)
    assert result.markdown.count("DRAFT") == 1
    assert all(f"page {page} line {row} of the body text" in result.markdown for page in range(4) for row in range(30))
    assert any("repeated header/footer line" in warning for warning in result.warnings)


def test_line_numbers_of_a_patent_stay_out_of_the_columns(tmp_path):
    commands = []
    for row in range(1, 41):
        commands.append(text(40, 760 - row * 14, f"left {row:02} words of the first column", 10))
        commands.append(text(320, 760 - row * 14, f"right {row:02} words of the second column", 10))
        if row % 5 == 0:
            commands.append(text(300, 760 - row * 14, str(row), 8))
    source = tmp_path / "patent.pdf"
    make_pdf(source, ["\n".join(commands)])
    markdown = convert(source).markdown
    assert "column right 05 words of the second column right 06" in markdown
    assert markdown.rstrip().endswith("5 10 15 20 25 30 35 40")


def test_link_over_sideways_text_is_labelled_in_reading_order():
    class Page:
        width, height = 600, 800
        chars = [{"text": c, "upright": False, "matrix": (0, 1, -1, 0, 30, 100 + 6 * n), "size": 10, "adv": 6,
                  "fontname": "Helvetica", "x0": 20, "x1": 30, "top": 694 - 6 * n, "bottom": 700 - 6 * n,
                  "doctop": 694 - 6 * n} for n, c in enumerate("arXiv")]

    annot = {"data": {"Subtype": "Link"}, "uri": "https://arxiv.org/", "x0": 15, "x1": 35, "top": 600, "bottom": 710}
    assert "[arXiv](<https://arxiv.org/>)" in annotations_to_markdown([annot], Page)


# Tables with horizontal rules only.

def rule(y, x0=40, x1=540):
    return f"{x0} {y} m {x1} {y} l S"


def cells(y, *entries):
    return [text(x, y, value, 10) for x, value in entries]


def test_rules_above_and_below_frame_a_table_with_headings_over_several_columns(tmp_path):
    markdown = markdown_of(tmp_path, [
        text(40, 740, "Table 1. Yields by region", 10), rule(730),
        *cells(718, (230, "First harvest"), (430, "Second harvest")), rule(712, 200, 340), rule(712, 400, 540),
        *cells(700, (50, "Region"), (210, "Rice"), (300, "Corn"), (410, "Rice"), (500, "Corn")), rule(694),
        *cells(680, (50, "West Java and"), (210, "12.5"), (300, "3.1"), (410, "11.0"), (500, "2.9")),
        *cells(669, (50, "the islands")),
        *cells(650, (50, "Bali"), (210, "8.4"), (410, "7.7"), (500, "1.0")),
        *cells(630, (50, "Papua"), (210, "2.2"), (300, "0.9"), (410, "2.0"), (500, "0.8")), rule(622),
        text(40, 600, "Source: field survey", 10),
    ]).markdown
    assert '<th colspan="2" rowspan="1">First harvest</th><th colspan="2" rowspan="1">Second harvest</th>' in markdown
    assert "<tr><th>Region</th><th>Rice</th><th>Corn</th><th>Rice</th><th>Corn</th></tr>" in markdown
    assert "<tr><td>West Java and the islands</td><td>12.5</td><td>3.1</td><td>11.0</td><td>2.9</td></tr>" in markdown
    assert "<tr><td>Bali</td><td>8.4</td><td></td><td>7.7</td><td>1.0</td></tr>" in markdown
    assert markdown.index("Table 1.") < markdown.index("<table>") < markdown.index("Source:")


def test_shaded_rows_and_the_rows_between_them_are_one_table(tmp_path):
    rows = [("Name", "Part", "Price"), ("Alpha", "A-1", "10"), ("Beta", "B-2", "20"), ("Gamma", "C-3", "30"), ("Delta", "D-4", "40")]
    commands = [f"0.8 g 40 {700 - 20 * n} 400 20 re f 0 g" for n in (1, 3)]
    for n, row in enumerate(rows):
        commands += cells(706 - 20 * n, *zip((50, 200, 350), row))
    markdown = markdown_of(tmp_path, commands).markdown
    assert ("| Name | Part | Price |\n| --- | --- | --- |\n| Alpha | A-1 | 10 |\n| Beta | B-2 | 20 |\n"
            "| Gamma | C-3 | 30 |\n| Delta | D-4 | 40 |") in markdown


def test_a_grid_that_draws_only_its_columns_gets_a_row_for_every_line(tmp_path):
    grid = [rule(y, 40, 440) for y in (700, 680, 610)] + [f"{x} 610 m {x} 700 l S" for x in (40, 200, 320, 440)]
    markdown = markdown_of(tmp_path, grid + cells(686, (50, "Item"), (210, "Count"), (330, "Share")) + [
        command for n, row in enumerate((("One", "10", "1.5"), ("Two", "20", "2.5"), ("Three", "30", "3.5"), ("Four", "40", "4.5")))
        for command in cells(668 - 15 * n, *zip((50, 210, 330), row))]).markdown
    assert "| One | 10 | 1.5 |\n| Two | 20 | 2.5 |\n| Three | 30 | 3.5 |\n| Four | 40 | 4.5 |" in markdown


def test_a_column_with_a_single_cross_is_kept(tmp_path):
    names = ["Red", "Green", "Blue", "White", "Black", "Brown", "Grey", "Pink", "Violet", "Orange", "Yellow", "Cyan"]
    commands = [rule(730), *cells(718, (50, "Colour"), (200, "North"), (300, "East"), (400, "South"), (500, "West")), rule(712)]
    for n, name in enumerate(names):
        commands += cells(698 - 14 * n, (50, name), (500, "x") if n == 7 else (200 + 100 * (n % 3), "x"))
    markdown = markdown_of(tmp_path, [*commands, rule(530)]).markdown
    assert "| Colour | North | East | South | West |" in markdown and "| Pink |  |  |  | x |" in markdown


def test_no_text_is_lost_when_the_rules_of_a_table_leave_the_page(tmp_path):
    commands = [rule(850), rule(600)]
    for n in range(12):
        commands += cells(780 - 14 * n, (50, f"row{n}"), (250, str(n * 7)), (450, str(n * 9)))
    markdown = markdown_of(tmp_path, commands).markdown
    assert all(f"row{n}" in markdown for n in range(12)) and "| row3 | 21 | 27 |" in markdown


def test_rules_around_prose_boxes_and_lists_are_no_table(tmp_path):
    prose = [rule(730), *lines(50, 715, *[f"This sentence number {n} runs over the whole width between the two rules here" for n in range(6)],
                               step=14), rule(620)]
    numbered = [rule(500), *(command for n in range(5) for command in cells(
        485 - 14 * n, (50, f"{n + 1}."), (90, f"step {n} of the work"))), rule(420)]
    markdown = markdown_of(tmp_path, prose + numbered).markdown
    assert "<table" not in markdown and "| ---" not in markdown


def test_sideways_labels_beside_the_rows_of_a_table_stay(tmp_path):
    commands = [rule(730), *cells(718, (80, "Filter"), (250, "Low"), (400, "High")), rule(712)]
    for n in range(6):
        commands += cells(698 - 14 * n, (80, f"kind{n}"), (250, str(n)), (400, str(n + 90)))
    commands += ["BT /F1 10 Tf 0 1 -1 0 60 640 Tm (Technical) Tj ET", rule(615)]
    markdown = markdown_of(tmp_path, commands).markdown
    assert "| kind3 | 3 | 93 |" in markdown and "Technical" in markdown


def test_short_names_and_values_far_apart_are_read_in_pairs(tmp_path):
    people = [("Name", "Office"), ("Budi Santoso", "Bandung"), ("Siti Aminah", "Surabaya"), ("John Smith", "Medan branch"),
              ("Ani Wijaya", "Bandung"), ("Eko Prasetyo", "Semarang"), ("Rina Lestari", "Medan branch"), ("Agus Salim", "Bogor")]
    markdown = markdown_of(tmp_path, [command for n, row in enumerate(people)
                                      for command in cells(700 - 14 * n, *zip((50, 330), row))]).markdown
    assert "| Name | Office |" in markdown and "| Rina Lestari | Medan branch |" in markdown


def test_lines_of_a_grid_cell_are_joined_only_where_the_next_word_did_not_fit(tmp_path):
    grid = [rule(y, 40, 260) for y in (700, 660, 600)] + [f"{x} 600 m {x} 700 l S" for x in (40, 150, 260)]
    markdown = markdown_of(tmp_path, grid + [
        *cells(686, (45, "Address of the main")), *cells(674, (45, "office")), *cells(686, (155, "Phone")),
        *cells(646, (45, "Street 1")), *cells(634, (45, "Bandung")), *cells(646, (155, "0221")), *cells(634, (155, "0222")),
    ]).markdown
    assert "| Address of the main office | Phone |" in markdown
    assert "| Street 1<br>Bandung | 0221<br>0222 |" in markdown


def test_a_table_inside_a_column_is_not_cut_into_columns(tmp_path):
    source = tmp_path / "narrow.pdf"
    prose = ["Lorem ipsum dolor sit amet consectetur elit", "sed do eiusmod tempor incididunt ut labore et"]
    commands = [text(x, 740 - 12 * row, prose[row % 2], 10) for x in (40, 320) for row in range(20)]
    commands += [text(320, 500 - 12 * row, prose[row % 2], 10) for row in range(12)]
    for row in range(8):
        values = ("DTP", str(row + 11), "0.12", f"0.{row + 21}", "0.34", f"0.{row + 51}")
        commands += [text(x, 480 - 12 * row, value, 10) for x, value in zip((40, 80, 120, 170, 210, 250), values)]
    make_pdf(source, ["\n".join(commands)])
    assert "| DTP | 14 | 0.12 | 0.24 | 0.34 | 0.54 |" in convert(source).markdown


def test_a_space_drawn_over_the_next_letter_does_not_cut_a_word():
    from document_converter.converters.pdf_text import repair_word_spaces

    def order(space, after):
        placed = [dict(text=t, x0=x0, x1=x1, size=10, bottom=10) for t, x0, x1 in (("o", 0, 5), (" ", space, space + 3), ("n", after, after + 5))]
        return "".join(c["text"] for c in sorted(repair_word_spaces(placed), key=lambda c: c["x0"]))

    assert order(4.9, 4.7) == "on "  # kerned: the letters touch
    assert order(6.5, 6) == "o n"  # a scan's text layer: the words stand apart


def test_the_border_of_a_page_does_not_frame_a_table(tmp_path):
    border = ["24 24 547 744 re S"]
    intro = lines(72, 700, "Please circle a number at a point which best describes the way in", "which you see yourself in comparison to others.", size=10)
    scale = [command for n, (low, high) in enumerate((("Inferior", "Superior"), ("Left out", "Accepted"), ("Weaker", "Stronger"),
                                                       ("Different", "Same"), ("Untalented", "More talented")))
             for command in cells(560 - 30 * n, (80, low), *((150 + 25 * k, str(k + 1)) for k in range(10)), (420, high))]
    markdown = markdown_of(tmp_path, border + intro + scale).markdown
    assert "best describes the way in which you see yourself in comparison to others.\n" in markdown
    assert "| Left out | 1 | 2 |" in markdown


def test_headings_with_numbers_beside_another_column_are_no_table(tmp_path):
    prose = "words of a paragraph that fills the whole column of the page"
    commands = lines(40, 740, *[prose] * 12, size=9, step=12.5) + lines(320, 740, *[prose] * 14, size=9, step=10)
    left, right = 740 - 12.5 * 12, 740 - 10 * 14
    commands += [text(40, left - 10, "end of the last paragraph.", 9), text(332, left - 10, "pp. 141-177.", 9)]
    commands += [text(320, left - 20, "Broughton, M., 2009. Music and movement: an", 9), text(332, left - 30, "investigation of gesture in music and", 9),
                 text(40, left - 30, "4.3.", 9), text(80, left - 30, "Experiment 2", 9), text(332, left - 40, "communicating expression to an audience.", 9),
                 text(40, left - 50, "4.3.1.", 9), text(80, left - 50, "Participants", 9), text(332, left - 50, "Music 37, 137-153.", 9)]
    commands += lines(40, left - 62.5, *[prose] * 12, size=9, step=12.5) + lines(320, left - 60, *[prose] * 14, size=9, step=10)
    markdown = markdown_of(tmp_path, commands).markdown
    assert "| ---" not in markdown and markdown.index("Participants") < markdown.index("Broughton")


def test_the_last_word_of_a_long_label_stays_in_its_column(tmp_path):
    reasons = ["It was late", "Nobody told me", "I thought that I was too old for any of it", "My money was gone", "The office had closed",
               "I thought that I could not get any of it so soon before without getting", "Somebody else needed it more", "Weather",
               "I forgot about it", "There were no seats", "A friend was ill", "Other"]
    commands = [rule(730), "0.5 Tw", *cells(718, (50, "Reason"), (422, "Total"), (500, "Share")), rule(712)]  # wide spaces
    for n, label in enumerate(reasons):
        commands += cells(698 - 14 * n, (50, label), (422, str(n + 10)), (500, str(n + 40)))
    markdown = markdown_of(tmp_path, commands + [rule(530)]).markdown
    assert "so soon before without getting | 15 | 45 |" in markdown


def test_a_title_beside_small_print_is_no_pair(tmp_path):
    commands = [text(40, 700, "Motion software", 24), text(380, 697, "Features", 9), text(40, 660, "Simple programs", 24), text(380, 657, "Languages", 9)]
    assert "| ---" not in markdown_of(tmp_path, commands + lines(40, 600, "Some words about it all.", size=10)).markdown


def test_white_boxes_behind_the_lines_of_pasted_text_are_no_rows(tmp_path):
    boxes = ["1 1 1 rg", *(f"40 {696 - 16 * n} 270 16 re f" for n in range(3)), "0 0 0 rg 5.5 Tw"]  # justified: wide spaces
    markdown = markdown_of(tmp_path, boxes + lines(42, 700, "European studies of caffeine in the", "anaerobic power of the young men",
                                                   "increases with the daily dose and", size=10, step=16)).markdown
    assert "| ---" not in markdown and "European studies of caffeine in the" in markdown


def row_of(x, top, value, size=9):
    return [dict(text=m.group(), x0=x + 5 * m.start(), x1=x + 5 * m.end(), top=top, bottom=top + size) for m in re.finditer(r"\S+", value)]


def some_prose(n):
    words = "a text of many words that fills the whole column".split()
    return " ".join(words[n % 9:] + words[:n % 9])


def test_a_title_over_two_lines_beside_another_column_does_not_join_the_columns():
    from document_converter.converters.pdf_regions import split_into_columns

    left = row_of(40, 39, "The Planning Process", 18) + row_of(40, 71, some_prose(0)) + row_of(40, 84, some_prose(1))
    left += row_of(40, 97, "a line that reaches out of its column and over the white")  # to x = 320
    left += [w for n in range(20) for w in row_of(40, 110 + 13 * n, some_prose(n))]
    right = [w for n in range(25) for w in row_of(330, 46 + 13 * n, some_prose(n + 3))]
    first = split_into_columns(left + right, 0, 612, 30, 400)[0]
    assert first[1] < 331 and first[3] < 110


def test_lines_with_values_of_their_own_are_rows_of_a_table(tmp_path):
    commands, y = [rule(730), *cells(718, (50, "Variable"), (200, "Vigor"), (300, "Mean"), (400, "Size")), rule(712)], 712
    for n, name in enumerate(("Pruning weight", "Number of shoots", "Leaf water", "Chlorophyll")):
        y -= 8
        for k, vigor in enumerate("LMH"):
            y -= 12
            commands += cells(y, *([(50, name)] if not k else []), (200, vigor), (300, f"{n}.{k}5 (0.{k}1)"), (400, str(10 * n + k + 3)))
    markdown = markdown_of(tmp_path, commands + [rule(y - 8)]).markdown
    assert "| Leaf water | L | 2.05 (0.01) | 23 |" in markdown and "|  | M | 2.15 (0.11) | 24 |" in markdown


def test_only_columns_that_run_on_reject_a_table_found_by_alignment():
    from document_converter.converters.pdf_regions import crosses_text_columns

    names = ("KRIS BARTLETT", "DON WOLFE", "LINDA DINAN", "BILL DOUBLEDAY", "DEBRA FORSLUND")
    right = [w for n in range(30) for w in row_of(330, 100 + 10 * n, some_prose(n))]
    prose_left = [w for n in range(23) for w in row_of(40, 103 + 13 * n, some_prose(n + 4))]
    names_left = [w for n in range(23) for w in row_of(40, 103 + 13 * n, names[n % 5]) + row_of(160, 103 + 13 * n, some_prose(n)[:22])]
    box = (39, 220, 571, 275)
    assert crosses_text_columns(right + prose_left, box) and not crosses_text_columns(right + names_left, box)
    alone = [w for w in right + prose_left if box[1] < w["top"] < box[3]]
    assert crosses_text_columns(right + prose_left, box, needs_prose=False) and not crosses_text_columns(alone, box, needs_prose=False)


def test_a_table_at_the_very_top_of_its_part_of_the_page_is_not_lost(tmp_path, monkeypatch):
    from document_converter.converters import pdf_converter

    signed = cells(500, (90, "Director of the Wildlife"), (330, "Duane Smith")) + cells(486, (90, "Barrow in Alaska"), (330, "Polar Conference"))
    cut = 293  # inside the first line of the names
    monkeypatch.setattr(pdf_converter, "split_into_columns", lambda words, left, right, top, bottom: [(left, right, top, cut), (left, right, cut, bottom)])
    markdown = markdown_of(tmp_path, lines(90, 700, "Some words about it all.", size=10) + signed).markdown
    assert "| Director of the Wildlife | Duane Smith |" in markdown and "Barrow in Alaska" in markdown


def test_a_page_of_formulas_keeps_its_indices(tmp_path):
    letters = "abcdefghijklmnop"
    words = [f"BT /F1 12 Tf 72 {700 - 24 * n} Td (q{a}) Tj /F1 7 Tf -3 Ts ({b}) Tj /F1 12 Tf 0 Ts ({a}v) Tj ET" for n, (a, b) in enumerate(zip(letters, letters[1:]))]
    make_pdf(tmp_path / "a.pdf", ["\n".join(words)])
    markdown = ConverterRouter(options=ConversionOptions(pdf_mode="images", metadata_mode="omit")).convert(tmp_path / "a.pdf").markdown
    assert markdown.count("<sub>") == len(words)
