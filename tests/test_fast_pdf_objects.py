"""The faster PDF reader must return exactly what pdfplumber and pdfminer return."""
from hashlib import md5
from importlib.util import find_spec, module_from_spec
import os
from pathlib import Path
import random
import subprocess
import sys
import tempfile

from pdfminer.arcfour import Arcfour
from pdfminer.cmapdb import CMapDB
from pdfminer.psparser import PSBaseParser
import pdfplumber
from pdfplumber.page import Page
from pdfplumber.utils.text import chars_to_textmap, extract_words
import pytest

from document_converter.converters import fast_pdf_objects, pdf_tables, pdf_words
from document_converter.converters.pdf_text import WORD_GAP_OPTIONS

# A second copy of the module: the converter puts its own functions into the first.
_spec = find_spec("pdfplumber.table")
ORIGINAL_TABLE = module_from_spec(_spec)
_spec.loader.exec_module(ORIGINAL_TABLE)

ARRAYS = b"[(Plain) -250 (text) 3.5 (with \\(escapes\\), \\101\\102, a (nested (pair)) and \\\nmore)] TJ\n"
CONTENTS = {
    "text": [b"BT /F1 12 Tf 50 700 Td (Hello) Tj 0 -14 Td " + ARRAYS + b"<48 65 6C6C 6F2> Tj T* (x) ' 1 2 (y) \" ET"],
    "states": [b"q 1 0 0 rg BT /F1 9 Tf 2 Tc 3 Tw 80 Tz 14 TL 4 Ts 50 700 Td (Wide words here) Tj ET Q\n"
               b"0.5 g /CS0 cs 0.1 0.2 0.3 sc BT /F#31 10 Tf 1 0 0 1 60 500 Tm (after) Tj ET"],
    "rotated": [b"BT /F1 11 Tf 0 1 -1 0 560 300 Tm (margin) Tj 0.7 0.7 -0.7 0.7 100 100 Tm (slanted) Tj "
                b"-1 0 0 -1 300 300 Tm (upside) Tj 1 0 0.2 1 50 50 Tm (italic) Tj ET"],
    "shapes": [b"0.5 w 10 10 100 50 re S 10 10 m 200 10 l S 20 20 m 40 60 60 60 80 20 c B* 1 1 1 rg 0 0 5 5 re f\n"
               b"50 50 m 50 150 l 150 150 l h S [3 2] 0 d 5 5 m 5 500 l S"],
    "marked": [b"/P << /MCID 3 >> BDC BT /F1 12 Tf 50 700 Td (marked) Tj ET 5 5 20 20 re f EMC /Artifact BMC EMC"],
    "inline image": [b"BT /F1 12 Tf 50 700 Td (before) Tj ET q 20 0 0 20 50 600 cm BI /W 2 /H 2 /BPC 8 /CS /G ID "
                     b"\x00EI\xff\x10 EI Q BT /F1 12 Tf 50 500 Td (after) Tj ET"],
    "odd tokens": [b"% a comment (with a bracket\nBT /F1 12 Tf + 50 700 Td . (ok) Tj >> ] 4.5.6 - (still) Tj "
                   b"{ 1 2 } unknown (last) Tj ET"],
    "split streams": [b"BT /F1 12 Tf 50 700 Td (across the", b"stream) Tj 0 -14 Td [(a) 2", b"0 (b)] TJ ET"],
    "never closed": [b"BT /F1 12 Tf 50 700 Td (seen) Tj (never closed Tj ET"],
    "empty": [b""],
}


def pdf(path, contents):
    kids = " ".join(f"{4 + n} 0 R" for n in range(len(contents)))
    objects = [b"<< /Type /Catalog /Pages 2 0 R >>", b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
               f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents [{kids}] /Resources << "
               "/ColorSpace << /CS0 /DeviceRGB >> /Font << /F1 << /Type /Font /Subtype /Type1 "
               "/BaseFont /Helvetica >> >> >> >>".encode()]
    objects += [b"<< /Length %d >>\nstream\n%s\nendstream" % (len(data), data) for data in contents]
    data, offsets = bytearray(b"%PDF-1.4\n"), []
    for number, body in enumerate(objects, 1):
        offsets.append(len(data))
        data += b"%d 0 obj\n%s\nendobj\n" % (number, body)
    xref = len(data)
    data += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objects) + 1) + b"".join(b"%010d 00000 n \n" % o for o in offsets)
    data += b"trailer << /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF" % (len(objects) + 1, xref)
    path.write_bytes(data)
    return path


@pytest.mark.parametrize("contents", CONTENTS.values(), ids=CONTENTS)
def test_page_objects_are_those_of_pdfplumber(tmp_path, monkeypatch, contents):
    source = pdf(tmp_path / "x.pdf", contents)
    with monkeypatch.context() as patch, pdfplumber.open(source) as document:
        patch.setattr(PSBaseParser, "nexttoken", fast_pdf_objects._original_next_token)
        expected = Page.objects.fget(document.pages[0])
    with pdfplumber.open(source) as document:
        page = document.pages[0]
        objects = fast_pdf_objects.read_page_objects(page)
        assert {kind: len(items) for kind, items in objects.items()} == {k: len(v) for k, v in expected.items()}
        for kind, items in expected.items():
            for ours, theirs in zip(objects[kind], items):
                for key in ("stream", "name"):  # new objects, and the number of one
                    ours.pop(key, None), theirs.pop(key, None)
                assert ours == theirs
    if contents not in (CONTENTS["empty"], CONTENTS["shapes"]):
        assert objects["char"]


def characters(seed):
    """Lines of words with every kind of trouble: ligatures, marks, blanks, sideways and overlapping characters."""
    draw = random.Random(seed)
    chars = []
    for line in range(draw.randint(1, 12)):
        x, top, size = draw.uniform(0, 80), line * draw.choice([2, 3, 9, 14]), draw.choice([6, 10, 14.5])
        upright = draw.random() > 0.15
        for _ in range(draw.randint(1, 40)):
            text = draw.choice(["a", "b", "c", "ﬁ", "ﬄ", " ", "", "\ufdd12\ufdd2", "\t", "."])
            width = draw.choice([3.0, 5.5])
            across = top + draw.choice([0, 0, 0, 0.4, 2.9, 3.1])
            box = {"x0": x, "x1": x + width, "top": across, "bottom": across + size}
            if not upright:
                box = {"x0": across, "x1": across + size, "top": x, "bottom": x + width}
            chars.append({**box, "doctop": box["top"] + 792, "text": text, "size": size, "upright": upright})
            x += width + draw.choice([0, 0, 0, 0.3, 1.4, 1.6, 8, -4])
    if draw.random() < 0.3:
        draw.shuffle(chars)
    return chars


@pytest.mark.parametrize("seed", range(40))
def test_words_and_lines_are_those_of_pdfplumber(seed):
    chars = characters(seed)
    assert pdf_words.text_words(chars) == extract_words(chars, **WORD_GAP_OPTIONS)
    textmap = chars_to_textmap(chars, layout_bbox=(0, 0, 612, 792), **WORD_GAP_OPTIONS)
    assert pdf_words.text_lines(chars) == textmap.extract_text_lines(strip=False)
    assert pdf_words.text_lines([]) == []


def test_a_character_that_holds_a_line_break_splits_the_line_as_in_pdfplumber():
    chars = characters(1)[:6]
    chars[2]["text"] = "x\ny"
    textmap = chars_to_textmap(chars, layout_bbox=(0, 0, 612, 792), **WORD_GAP_OPTIONS)
    assert pdf_words.text_lines(chars) == textmap.extract_text_lines(strip=False)


@pytest.mark.parametrize("seed", range(40))
def test_table_cells_are_those_of_pdfplumber(seed):
    draw = random.Random(seed)
    xs = sorted(draw.sample(range(0, 600, 7), draw.randint(2, 9)))
    ys = sorted(draw.sample(range(0, 700, 7), draw.randint(2, 9)))
    edges = [{"orientation": "v", "x0": x, "x1": x, "top": a + draw.choice([0, 0.9, 1.1]), "bottom": b}
             for x in xs for a, b in zip(ys, ys[1:]) if draw.random() < 0.85]
    edges += [{"orientation": "h", "x0": a, "x1": b + draw.choice([0, -0.9, -1.1]), "top": y, "bottom": y}
              for y in ys for a, b in zip(xs, xs[1:]) if draw.random() < 0.85]
    edges += [{"orientation": "h", "x0": xs[0], "x1": xs[-1], "top": ys[-1], "bottom": ys[-1]}]
    expected = ORIGINAL_TABLE.edges_to_intersections(edges)
    crossings = pdf_words._find_crossings(edges)
    assert crossings == expected
    cells = pdf_words._find_cells(crossings)
    assert cells == ORIGINAL_TABLE.intersections_to_cells(expected)
    if not cells:
        return

    class Sheet:
        chars = characters(seed)

    table = ORIGINAL_TABLE.Table(Sheet, cells)
    assert pdf_words.cell_texts(Sheet.chars, table.rows) == table.extract(**WORD_GAP_OPTIONS)
    cells += [(a, b, c - 2, d) for a, b, c, d in cells if draw.random() < 0.05]
    assert pdf_tables._has_nested_cells(cells) == any(
        a != b and b[0] - 1 < a[0] and a[2] < b[2] + 1 and b[1] - 1 < a[1] and a[3] < b[3] + 1 for a in cells for b in cells)


def locked(path):
    """The same page, encrypted with RC4 for everyone to open: an empty user password."""
    padding = bytes.fromhex("28BF4E5E4E758A4164004E56FFFA01082E2E00B6D0683E802F0CA9FE6453697A")
    owner, number = Arcfour(md5(padding).digest()[:5]).process(padding), bytes(16)
    key = md5(padding + owner + (0xFFFFFFFC).to_bytes(4, "little") + number).digest()[:5]
    text = b"BT /F1 12 Tf 50 700 Td (Locked but readable) Tj ET"
    secret = Arcfour(md5(key + (4).to_bytes(3, "little") + bytes(2)).digest()[:10]).process(text)
    pdf(path, [secret])
    entry = b"/Encrypt << /Filter /Standard /V 1 /R 2 /P -4 /O <%s> /U <%s> >> /ID [<%s> <%s>] " % (
        owner.hex().encode(), Arcfour(key).process(padding).hex().encode(), *[number.hex().encode()] * 2)
    path.write_bytes(path.read_bytes().replace(b"/Root 1 0 R", entry + b"/Root 1 0 R"))
    return path


def test_encrypted_pdf_is_read_without_a_cipher_library(tmp_path):
    source = locked(tmp_path / "x.pdf")
    code = ("import sys; from pathlib import Path; from document_converter.core.router import ConverterRouter; "
            "result = ConverterRouter().convert(Path(sys.argv[1])); print(result.markdown); "
            "assert not hasattr(sys.modules['cryptography'], '__file__')")
    done = subprocess.run([sys.executable, "-c", code, str(source)], capture_output=True, text=True, env={
        **os.environ, "PYTHONPATH": str(Path(__file__).parents[1] / "src")})
    assert done.returncode == 0 and "Locked but readable" in done.stdout, done.stderr


def test_packed_character_maps_are_those_of_pdfminer(tmp_path, monkeypatch):
    from tools import build_release
    monkeypatch.setattr(build_release, "WORK_FOLDER", tmp_path)
    monkeypatch.setattr(tempfile, "tempdir", str(tmp_path))
    names = "90ms-RKSJ-H", "to-unicode-Adobe-Japan1", "UniGB-UTF16-V"
    expected = [vars(CMapDB._load_data(name)) for name in names]
    monkeypatch.setattr(fast_pdf_objects, "PACKED_CMAPS_PATH", build_release.write_character_maps())
    monkeypatch.setenv("CMAP_PATH", "")
    for name, facts in zip(names, expected):
        packed = vars(CMapDB._load_data(name))
        assert (tmp_path / f"{name}.json.gz").exists()
        assert {k: v for k, v in packed.items() if k[:2] != "__"} == {k: v for k, v in facts.items() if k[:2] != "__"}
    with pytest.raises(CMapDB.CMapNotFound):
        CMapDB._load_data("../x")
