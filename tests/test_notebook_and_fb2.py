"""Jupyter notebooks and FictionBook files."""
import base64
import io
import json

import pytest
from PIL import Image

from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter


def convert(tmp_path, name, text):
    (tmp_path / name).write_text(text, encoding="utf-8")
    return ConverterRouter(options=ConversionOptions(metadata_mode="omit")).convert(tmp_path / name)


def notebook(tmp_path, *cells):
    return convert(tmp_path, "a.ipynb", json.dumps({"nbformat": 4, "nbformat_minor": 5, "metadata": {}, "cells": cells}))


def markdown_cell(text, **more):
    return {"cell_type": "markdown", "metadata": {}, "source": text, **more}


def output(**data):
    return {"cell_type": "code", "metadata": {}, "execution_count": 1, "source": "x", "outputs": [
        {"output_type": "display_data", "metadata": {}, "data": data}]}


def png():
    data = io.BytesIO()
    Image.new("RGB", (2, 2), "red").save(data, "PNG")
    return base64.b64encode(data.getvalue()).decode()


def book(tmp_path, body, more=""):
    return convert(tmp_path, "a.fb2", '<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" '
                   'xmlns:l="http://www.w3.org/1999/xlink"><description><title-info><book-title>Buku</book-title>'
                   f"</title-info></description>{body}{more}</FictionBook>").markdown


def test_html_in_a_cell_shows_its_attachment(tmp_path):
    cell = markdown_cell('Lihat <img src="attachment:foto%20a.png" alt="Foto">\n\n<div><img src="attachment:foto%20a.png"></div>',
                         attachments={"foto a.png": {"image/png": png()}})
    assert notebook(tmp_path, cell).markdown.count("](data:image/png;base64,") == 2


def test_an_attachment_shown_many_times_is_written_once(tmp_path):
    cell = markdown_cell("\n\n".join(f"![P{number}](attachment:a.png)" for number in range(40)), attachments={"a.png": {"image/png": png()}})
    markdown = notebook(tmp_path, cell).markdown
    assert markdown.count(png()) == 1
    assert all(f"![P{number}]" in markdown for number in range(40))


def test_code_behind_a_removed_tag_does_not_join_the_list_before(tmp_path):
    result = notebook(tmp_path, markdown_cell("- satu"), markdown_cell("<!-- x -->\n    dua")).markdown
    assert result == "- satu\n\n```\ndua\n```"


def test_outputs_nobody_can_read_are_named(tmp_path):
    result = notebook(tmp_path, output(**{"application/pdf": "JVBERi0=", "text/plain": "<IPython.core.display.HTML object>"}))
    assert "[PDF output not included]" in result.markdown and "IPython" not in result.markdown
    assert any("PDF output" in warning for warning in result.warnings)


def test_subtitles_and_empty_notes_of_a_book(tmp_path):
    result = book(tmp_path, '<body><section><title><p>Satu</p></title><p>Teks<a l:href="#n1" type="note">1</a></p>'
                  '<subtitle>Sela</subtitle><p>Akhir</p></section></body><body name="notes"><title><p>Catatan</p></title>'
                  '<section id="n1"><p>Isi catatan</p></section></body>')
    assert "## Satu" in result and "### Sela" in result and "#### Sela" not in result
    assert "Catatan" not in result and "Isi catatan" in result


@pytest.mark.parametrize("page, expected", [
    ("<p><code>a</code><code>b</code> c</p>", "`ab` c"),
    ("<p><code>x</code><kbd>`&lt;img src=x onerror=alert(1)&gt;</kbd></p>", "`` x`<img src=x onerror=alert(1)> ``"),
    ("<p><code>a</code> <code>b</code></p>", "`a` `b`"),
    ("<p><code>a</code><br><code>b</code></p>", "`a`  \n`b`"),
])
def test_code_right_behind_code(tmp_path, page, expected):
    assert convert(tmp_path, "a.html", page).markdown == expected
