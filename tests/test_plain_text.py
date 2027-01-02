"""Plain text keeps its words and gets the structure a Markdown viewer would otherwise lose."""
import pytest

from document_converter.converters.plain_text import find_table_delimiter, to_readable_markdown
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter


def convert(tmp_path, text):
    source = tmp_path / "note.txt"
    source.write_bytes(text.encode("utf-8"))
    return ConverterRouter(options=ConversionOptions(text_mode="readable", metadata_mode="omit")).convert(source).markdown


def test_lines_the_author_broke_stay_apart_and_wrapped_lines_join():
    wrapped = "The committee met on Monday and agreed that the new road should be\nbuilt before the rains start, because the old one floods every year\nand traders lose a week of work."
    text = f"Budi Santoso\n12 Main Street\nMedan 20111\n\n{wrapped}\n"
    assert to_readable_markdown(text) == f"Budi Santoso  \n12 Main Street  \nMedan 20111\n\n{wrapped}\n"


def test_an_indented_paragraph_is_not_code():
    text = "        ANNUAL REPORT\n\n     On Monday the committee met in the town hall and it decided to\nbuild the road.\n"
    assert to_readable_markdown(text) == "ANNUAL REPORT\n\nOn Monday the committee met in the town hall and it decided to\nbuild the road.\n"


@pytest.mark.parametrize("layout", [
    "Name        Age   City\nBudi         30   Medan\nSiti          5   Jakarta",
    "+------+-----+\n| box  | art |\n+------+-----+",
    "Citation:\n  Title: Roads\n  Place:\n    City: Medan\n    Country: ID\n  Year: 1999\nStatus: done",
])
def test_columns_boxes_and_outlines_keep_their_layout(layout):
    assert to_readable_markdown(f"Before.\n\n{layout}\n\nAfter.\n") == f"Before.\n\n```\n{layout}\n```\n\nAfter.\n"


def test_justified_prose_is_not_a_table():
    text = "The  quick brown   fox jumps  over the lazy dog and   runs away from\nthe old   farm where it  lived for years   before the river rose and\ntook  the bridge that  had stood there   since the war was over.\n"
    assert "```" not in to_readable_markdown(text)


def test_contents_lines_with_leaders_stay_apart():
    text = "Introduction . . . . . . . . . . . . . . . . . . . . . . . . . . . 1\nMethods used in the field . . . . . . . . . . . . . . . . . . . . . 12\n"
    assert to_readable_markdown(text).count("  \n") == 1


def test_bullets_and_numbered_items_become_lists():
    assert to_readable_markdown("Bring:\n\u2022 a pen\n\u00b7paper\n") == "Bring:\n- a pen\n- paper\n"
    assert to_readable_markdown("Steps:\n2. mix\n3. bake\n") == "Steps:\n\n2. mix\n3. bake\n"


def test_markdown_and_code_are_recognized():
    markdown = "# One\n\n    code\n\n## Two\ntext\nnext\n"
    assert to_readable_markdown(markdown) == markdown
    code = "#!/usr/bin/perl\n# comment\nmy $a = 1;\n# more\nif ($a) {\n    print $a;\n}\n"
    assert to_readable_markdown(code) == f"```\n{code}```\n"


def test_tabs_between_words_make_a_table(tmp_path):
    rows = "Name\tCity\nBudi\t\"Medan, ID\"\nSiti\tJakarta\n"
    table = "| Name | City |\n| --- | --- |\n| Budi | Medan, ID |\n| Siti | Jakarta |\n"
    assert to_readable_markdown(f"List\n\n{rows}") == f"List\n\n{table}"
    assert convert(tmp_path, rows) == table


def test_only_text_that_is_all_table_counts_as_one():
    assert find_table_delimiter("a;b;c\n1;2;3\n4;5;6\n7;8;9\n") == ";"
    assert find_table_delimiter("Dear Budi, thank you, and bye.\nWe met, talked, and left.\nSo, well.\nYes.\n") is None


def test_the_default_keeps_text_exactly(tmp_path):
    source = tmp_path / "note.txt"
    source.write_bytes(b"a   b\n    c\n")
    assert ConverterRouter().convert(source).markdown == "a   b\n    c\n"
