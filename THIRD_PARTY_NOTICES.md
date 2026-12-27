# Third-Party Notices

This file names the third-party software in **Hybrid Document to Markdown**. The complete license texts are in the `licenses` folder of the portable release; `tools/build_release.py` copies them from the packages it builds with. This is not legal advice.

## License boundaries

- The repository [MIT License](LICENSE) applies only to original project code and documentation that the project contributors are authorized to license.
- Code adapted from Microsoft MarkItDown and dwml, and every dependency, retain their own copyright and license terms.
- Listing a package in a requirements file does not relicense that package under this project's MIT License.
- The portable Windows release bundles Python, the packages below and their native libraries, each under its own license.

## Current primary components

| Component | Version | Role | Upstream license | Current status |
|---|---:|---|---|---|
| [Microsoft MarkItDown](https://github.com/microsoft/markitdown) | parts of 0.1.9 | Word equations to LaTeX (`converters/omml.py`, which MarkItDown adapted from dwml); link, picture and checkbox rules of the Markdown writer (`converters/local_html_converter.py`) | MIT | Adapted source code, no package dependency |
| [dwml](https://github.com/xiilei/dwml) | through MarkItDown | Word equations to LaTeX (`converters/omml.py`) | Apache-2.0 | Adapted source code |
| [PySide6 / Qt for Python](https://doc.qt.io/qtforpython-6/) | 6.12.0 | Windows desktop framework | LGPL-3.0 (used here), GPL-3.0 or commercial | Shipped: Qt Core, Gui and Widgets, see below |
| [Press Start 2P](https://github.com/google/fonts/tree/main/ofl/pressstart2p) | 3.000 | Pixel heading font | SIL Open Font License 1.1 | Bundled with OFL and FONTLOG |
| [VT323](https://github.com/google/fonts/tree/main/ofl/vt323) | google/fonts main (2011 release) | Pixel body, list, and preview font | SIL Open Font License 1.1 | Bundled with OFL |
| [PP-OCRv6 models](https://github.com/PaddlePaddle/PaddleOCR) | ONNX files of RapidOCR v3.10.0 | Text recognition (OCR): `PP-OCRv6_det_tiny.onnx` (SHA256 `f42c0fbd294d95eac1a550e131b277dac97462c8025fa4b6c3cec1b7894bd3d5`) and `PP-OCRv6_rec_small.onnx` (SHA256 `6f327246b50388f3c176ae304bd95767ea6dc0c9ae92153ef8cbe210b3c14884`), from <https://www.modelscope.cn/models/RapidAI/RapidOCR> | Apache-2.0, Copyright PaddlePaddle Authors | Bundled, changed, as `finder.onnx`, `reader.onnx` and `characters.txt` with the license in `assets/ocr`. `tools/build_ocr_models.py` made these changes: weights stored as 8-bit numbers with a scale per channel, pictures taken as bytes, the best character and its chance as the result of the reader, the text map as bytes, the alphabet in a file of its own |
| [RapidOCR](https://github.com/RapidAI/RapidOCR) | 3.10.1 | Steps before and after the OCR models (`converters/ocr.py`) | Apache-2.0 | Adapted source code, rewritten for Pillow and plain Python |

## Format-specific runtime dependencies

These packages are direct dependencies listed in `requirements.in`. Versions reflect the current lock file.

| Component | Version | Used for | License | Notice requirement |
|---|---:|---|---|---|
| [Mammoth](https://github.com/mwilliamson/python-mammoth) | 1.13.0 | DOCX conversion | BSD-2-Clause | Retain copyright, conditions, and disclaimer |
| [pdfplumber](https://github.com/jsvine/pdfplumber) | 0.11.10 | PDF extraction | MIT | Retain copyright and license notice |
| [python-pptx](https://github.com/scanny/python-pptx) | 1.0.2 | PPTX conversion | MIT | Retain copyright and license notice |
| [openpyxl](https://openpyxl.readthedocs.io/) | 3.1.5 | XLSX processing | MIT | Retain copyright and license notice |
| [markdownify](https://github.com/matthewwithanm/python-markdownify) | 1.2.3 | HTML to Markdown | MIT | Retain copyright and license notice |
| [Beautiful Soup](https://www.crummy.com/software/BeautifulSoup/) | 4.15.0 | HTML parsing | MIT | Retain copyright and license notice |
| [lxml](https://lxml.de/) | 6.1.3 | XML parsing | BSD-3-Clause | Retain copyright, conditions, and disclaimer |
| [pypdfium2](https://github.com/pypdfium2-team/pypdfium2) | 5.14.0 | PDF rendering and text (PDFium) | BSD-3-Clause / Apache-2.0 | Retain notices, including PDFium's |
| [olefile](https://github.com/decalage2/olefile) | 0.47 | Container of Word, Excel and PowerPoint 97-2003 files and Outlook messages | BSD-2-Clause | Retain copyright, conditions, and disclaimer |
| [ONNX Runtime](https://github.com/microsoft/onnxruntime) | 1.31.1 | Runs the text recognition (OCR) models; only `onnxruntime.dll` is shipped | MIT | Retain copyright, license notice, and its ThirdPartyNotices (`licenses/onnxruntime-third-party.txt` in the release) |
| [XlsxWriter](https://github.com/jmcnamara/XlsxWriter) | 3.3.1 | Rewrites XLS, XLSB and ODS workbooks as XLSX | BSD-2-Clause | Retain copyright, conditions, and disclaimer |

These come with the packages above or with Python and are in the release too:

| Component | Version | License |
|---|---:|---|
| [Python](https://www.python.org/) | 3.13 | PSF-2.0, with the licenses of the software in it |
| [pdfminer.six](https://github.com/pdfminer/pdfminer.six), with Adobe's character maps | 20260107 | MIT; BSD-3-Clause for the character maps |
| [Pillow](https://python-pillow.github.io/) | 13.0.0 | MIT-CMU, with the licenses of its picture libraries |
| [charset-normalizer](https://github.com/jawah/charset_normalizer) | 3.5.2 | MIT |
| [cobble](https://github.com/mwilliamson/python-cobble) | 0.1.4 | BSD-2-Clause, Copyright Michael Williamson; the package has no license file, its text is that of Mammoth |
| [et_xmlfile](https://foss.heptapod.net/openpyxl/et_xmlfile) | 2.0.0 | MIT |
| [six](https://github.com/benjaminp/six) | 1.17.0 | MIT |
| [soupsieve](https://github.com/facelessuser/soupsieve) | 4.0.1 | MIT |
| [typing_extensions](https://github.com/python/typing_extensions) | 4.16.0 | PSF-2.0 |
| [PyInstaller](https://pyinstaller.org/) start program | 6.22.3 | GPL-2.0-or-later with an exception that allows any license for the packaged app; its run-time hooks are Apache-2.0 |
| Microsoft Visual C++ runtime (`MSVCP140.dll`, `VCRUNTIME140.dll`) | from the PySide6 packages | Microsoft redistributable code |

[pytest](https://github.com/pytest-dev/pytest) and [python-docx](https://github.com/python-openxml/python-docx) are used only by the tests and are not in the release.

## Microsoft MarkItDown attribution

The adapted MarkItDown code is licensed separately from this project under the MIT License. Its upstream license identifies Microsoft Corporation as the copyright holder.

<details>
<summary>Microsoft MarkItDown MIT License</summary>

```text
MIT License

Copyright (c) Microsoft Corporation.

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

</details>

Source: [Microsoft MarkItDown LICENSE](https://github.com/microsoft/markitdown/blob/main/LICENSE)

## Qt and PySide6 under the LGPL

The release uses the community packages of Qt for Python, PySide6 and Shiboken 6.12.0, unchanged, under the GNU Lesser General Public License, version 3. The texts of the LGPL and of the GPL it refers to are `licenses/LGPL-3.0.txt` and `licenses/GPL-3.0.txt`.

- **What is included:** Qt Core, Qt Gui and Qt Widgets, the Windows and offscreen platform plugins, the Windows style, and their Python bindings. Qt WebEngine and Chromium are not.
- **Replacing them:** Qt, PySide6 and Shiboken are separate files in the folders `PySide6` and `shiboken6` inside the folder that is named after the version, such as `_0.1.0b9`. You may replace them with your own build of a compatible version, and may debug such changes; nothing in this app or its license forbids it.
- **Source code:** Qt is at <https://download.qt.io/official_releases/qt/6.12/6.12.0/> and PySide6 with Shiboken at <https://download.qt.io/official_releases/QtForPython/pyside6/>.
- **Software inside Qt:** Qt contains third-party code such as FreeType, HarfBuzz, PCRE2, libpng and zlib. Its notices are listed at <https://doc.qt.io/qt-6/licenses-used-in-qt.html>.

## Independence statement

This is an independent portfolio project. It is not affiliated with, sponsored by, or endorsed by Microsoft, The Qt Company, or other upstream maintainers.
