"""Every place of a page, mail, book or data file that shows something to its reader has its words in the Markdown."""
import re

import pytest

from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter


def convert(path, content):
    path.write_bytes(content if isinstance(content, bytes) else content.encode())
    options = ConversionOptions(pdf_mode="images", metadata_mode="omit", encoding="auto", text_mode="readable")
    return ConverterRouter(options=options).convert(path)


@pytest.mark.parametrize("body, expected", [
    # Text that stands in an attribute.
    ("<p>Name <input placeholder='KATA'></p>", "Name [KATA]"),
    ("<p>Note <textarea placeholder='KATA'></textarea></p>", "Note [KATA]"),
    ("<p>x <input type=image alt='KATA' src='a.gif'></p>", "x KATA"),
    ("<select><optgroup label='KATA1'><option>KATA2<option label='KATA3'></option></optgroup></select>", "KATA1: KATA2 KATA3"),
    ("<datalist id=a><option value='KATA1'><option value='x' label='KATA2'></datalist>", "KATA1 KATA2"),
    ("<p>Done <progress value=30 max=100></progress> <meter value=0.6></meter> <meter value=1>KATA</meter></p>", "Done 30/100 0.6 KATA"),
    ("<p><abbr title='KATA long'>KL</abbr>, <abbr title='KATA long'>KL</abbr> <abbr title='2012-01-02T03:04'>May</abbr></p>", "KL (KATA long), KL May"),
    ("<p><abbr title='World Fund'>WF</abbr> is the World Fund</p>", "WF is the World Fund"),
    ("<p>go <a href='https://e.org/f' aria-label='KATA1'><i class=icon></i></a> <a href='https://e.org/g' title='KATA2'><i></i></a></p>",
     "go [KATA1](https://e.org/f) [KATA2](https://e.org/g)"),
    ("<p>x<a href='https://e.org/g' title='KATA'></a></p>", "x"),  # browsers show nothing of it
    ("<p>x <span role=img aria-label='KATA1'></span> <svg aria-label='KATA2'><path d='M0'/></svg></p>", "x KATA1 KATA2"),
    ("<map><area href='https://e.org/a' alt='KATA1'><area href='https://e.org/a' alt='KATA1'><area href='/b' title='KATA2'>"
     "<area href='/c.html'><area href='/d?x=1'><area alt='no link'></map>", "[KATA1](https://e.org/a) [KATA2](/b) [/c.html](/c.html)"),
    ("<video src='https://e.org/v.mp4' title='KATA'></video>", "[Video: KATA](https://e.org/v.mp4)"),
    ("<img src='https://e.org/a.png' title='KATA1'> <img src='https://e.org/b.png' alt='b' title='KATA2'>",
     "[Picture: KATA1](https://e.org/a.png) [Picture: b - KATA2](https://e.org/b.png)"),
    ("<img srcset='https://e.org/a.png 1x, https://e.org/b.png 2x' alt='KATA'>", "[Picture: KATA](https://e.org/a.png)"),
    ("<p><a href='ftp://e.org/KATA.zip'>file</a> <a href='ftp://e.org/x'>e.org/x</a> <a href='javascript:void(0)'>open</a></p>",
     "file (ftp://e.org/KATA.zip) e.org/x open"),
    # Pages, components and pictures inside other elements.
    ("<p>a</p><iframe srcdoc='<title>t</title><p>KATA</p><script>x</script>'></iframe>", "a\n\nKATA"),
    ("<div><template shadowrootmode=open><p>KATA</p></template></div><template><p>draft</p></template>", "KATA"),
    ("<object data='https://e.org/a.svg'>KATA</object>", "[Picture: KATA](https://e.org/a.svg)"),
    ("<svg><image href='https://e.org/a.png'/><a xlink:href='https://e.org/b'><text>KATA</text></a></svg>",
     "[Picture](https://e.org/a.png) [KATA](https://e.org/b)"),
    ("<svg><text>Jan</text><text>Feb</text><text>1<tspan>0</tspan><tspan x=5>20</tspan></text><metadata>image/svg+xml</metadata></svg>", "Jan Feb 10 20"),
    ("<p>go <a href='https://e.org'><svg><title>KATA</title></svg></a></p>", "go [KATA](https://e.org)"),  # not the title of the page
    # Text that would join the words, lines or items beside it.
    ("<textarea>KATA1\nKATA2</textarea>", "KATA1  \nKATA2"),
    ("<p>a<ul><li>b</ul>KATA1</p>KATA2", "a\n\n- b\n\nKATA1\n\nKATA2"),
    ("KATA1<p></p>KATA2<div></div>KATA3", "KATA1\n\nKATA2\n\nKATA3"),
    ("<ul><li>a<ul><li>b</li></ul>KATA</li><li>c<ol><li>d</li></ol></li></ul>", "- a\n  - b\n\n  KATA\n- c\n  1. d"),
    ("<ul>KATA1<li>a</li>KATA2 <b>x</b><li>b</li></ul>", "KATA1\n\n- a\n\nKATA2 **x**\n\n- b"),
    ("<ruby>A<rt>KATA1<rb>B<rt>KATA2</ruby> <ruby>C<rp>(<rt>KATA3<rp>)</ruby>", "A(KATA1)B(KATA2) C(KATA3)"),
    # Numbers and signs with a meaning.
    ("<ol style='list-style-type:lower-alpha'><li>a<li>b</ol><ol><li style='list-style: upper-roman'>c</ol><ol start=-1><li>d<li>e</ol>",
     "- a. a\n- b. b\n\n- I. c\n\n- -1. d\n- 0. e"),
    ("<p>e<sup>x<sup>2</sup></sup> a<sub>i<sub>j</sub></sub></p>", "e<sup>x<sup>2</sup></sup> a<sub>i<sub>j</sub></sub>"),
    ("<p>x<sup>[a]<i>(javascript:b)</i><sup>|</sup></sup></p>", "x<sup>[a&#93;(javascript:b)<sup>&#124;</sup></sup>"),
    ("<pre>10<sup>5</sup> H<sub>2</sub>O</pre>", "```\n10^5 H_2O\n```"),
    ("<pre>a <a href='https://e.org/KATA'>b</a> <a href='https://e.org/c'>e.org/c</a> <a href='#d'>d</a><img src='https://e.org/i.png' alt='i'></pre>",
     "```\na b e.org/c d\n```\n\n[Picture: i](https://e.org/i.png)\n\n- [b](https://e.org/KATA)"),
    ("<pre><table><tr><td>a</td><td>b</td></tr><tr><td>c</td></tr></table></pre>", "```\na\tb\t\nc\t\n\n```"),
    # Formulas.
    ("<math><mroot><mi>x</mi><mn>3</mn></mroot><mo>=</mo><mfrac linethickness=0><mi>n</mi><mi>k</mi></mfrac></math>", "(x)^(1/3)=(n over k)"),
    ("<math><mi>f</mi><mfenced><mi>a</mi><mi>b</mi></mfenced><mfenced open='{' close='}' separators=';'><mi>c</mi><mi>d</mi></mfenced></math>", "f(a,b){c;d}"),
    ("<math><munder><mi>lim</mi><mi>n</mi></munder><mover><mi>x</mi><mo>¯</mo></mover></math>", r"lim\_nx¯"),
    ("<math><mmultiscripts><mi>C</mi><mn>1</mn><none/><mprescripts/><mn>6</mn><mn>14</mn></mmultiscripts></math>", r"\_6^14C\_1"),
    ("<math><mtable><mlabeledtr><mtd>(1)</mtd><mtd><mi>x</mi></mtd></mlabeledtr></mtable></math>", "(1), x"),
    ("<math alttext='KATA'></math>", "KATA"),
    ("<m:math><m:mfrac><m:mn>1</m:mn><m:mn>2</m:mn></m:mfrac></m:math>", "1/2"),
    # Comments end where browsers end them.
    ("<p>a</p><!--> <p>KATA1</p> <!-- b --!> <p>KATA2</p> <!--[if !IE]><!--><p>KATA3</p><!--<![endif]-->", "a\n\nKATA1\n\nKATA2\n\nKATA3"),
])
def test_places_of_a_page(tmp_path, body, expected):
    assert convert(tmp_path / "page.html", "<!doctype html><meta charset=utf-8>" + body).markdown == expected


def test_a_page_is_read_in_the_encoding_of_its_xml_declaration(tmp_path):
    page = '<?xml version="1.0" encoding="iso-8859-2"?><html><body><p>zażółć gęślą</p></body></html>'
    assert convert(tmp_path / "page.xhtml", page.encode("iso-8859-2")).markdown == "zażółć gęślą"


def test_rulers_in_preformatted_text_are_named_and_no_list_of_pictures(tmp_path):
    result = convert(tmp_path / "page.html", "<pre>a" + "<img src='bar.gif'>" * 9 + "</pre>")
    assert result.markdown == "```\na\n```"
    assert "Small pictures without a description inside preformatted text were left out." in result.warnings


@pytest.mark.parametrize("body", [
    "<iframe srcdoc='<a href=&quot;javascript:x&quot;>a</a><img src=x onerror=x>&amp;lt;img src=x onerror=y>'></iframe>",
    "<input placeholder='<img src=x onerror=x>[a](javascript:x)'><abbr title='<img src=x onerror=x>'>a</abbr>",
    "<map><area href='javascript:x' alt='a'><area href='https://e.org' alt='](javascript:x)<img src=x onerror=x>'></map>",
    "<svg><a xlink:href='javascript:x' aria-label='<svg onload=x>'></a></svg><math alttext='<img src=x onerror=x>'></math>",
    "<pre><a href='javascript:x'>a</a><a href='https://e.org/&quot;)<img src=x onerror=x>'>](javascript:x)</a></pre>",
])
def test_words_from_attributes_never_become_active(tmp_path, body):
    markdown = re.sub(r"```.*?```", "", convert(tmp_path / "page.html", body).markdown, flags=re.S)
    assert re.search(r"(?<!\\)<(?:img|svg|script)", markdown) is None
    assert re.search(r"(?<!\\)\]\(<?javascript", markdown) is None
