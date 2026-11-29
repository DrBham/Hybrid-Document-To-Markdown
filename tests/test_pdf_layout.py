"""PDF reading order: automatic column detection and paragraph rebuilding."""
from document_converter.converters.layout_pdf import _heading_markdown
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter
from tools.q5_corpus import make_pdf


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
    assert any("multiple text columns" in warning for warning in result.warnings)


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
    assert not any("multiple text columns" in warning for warning in result.warnings)


def test_page_markers_stay_out_of_the_readable_heading_outline(tmp_path):
    source = tmp_path / "columns.pdf"
    make_pdf(source, [two_column_page()])
    assert "## Page 1" in convert(source).markdown
    readable = convert(source, metadata_mode="omit").markdown
    assert "## Page 1" not in readable and "<!-- Page 1 -->" in readable


def test_numbered_heading_depth():
    assert _heading_markdown("2. METODE", 10, 10) == "## 2. METODE"
    assert _heading_markdown("2.1 Alat dan bahan", 10, 10) == "### 2.1 Alat dan bahan"
    assert _heading_markdown("Judul utama", 14, 10) == "# Judul utama"
