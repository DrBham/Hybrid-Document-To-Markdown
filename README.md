<div align="center">

<img src="assets/branding/app-logo.png" alt="Hybrid Document to Markdown logo" width="112">

# Hybrid Document to Markdown

A Windows desktop app that converts local documents into one clean Markdown file, with images kept inside.

[![Tests](https://img.shields.io/badge/tests-303%20passed-16A34A?style=flat-square&logo=pytest&logoColor=white)](#-testing)
[![Python](https://img.shields.io/badge/python-3.13-3776AB?style=flat-square&logo=python&logoColor=white)](#-run-from-source)
[![PySide6](https://img.shields.io/badge/PySide6-6.12-41CD52?style=flat-square&logo=qt&logoColor=white)](https://doc.qt.io/qtforpython-6/)
[![Release](https://img.shields.io/github/v/release/DrBham/Hybrid-Document-To-Markdown?include_prereleases&style=flat-square&color=B59A68)](https://github.com/DrBham/Hybrid-Document-To-Markdown/releases)
[![Platform](https://img.shields.io/badge/platform-Windows-0078D4?style=flat-square&logo=windows&logoColor=white)](https://github.com/DrBham/Hybrid-Document-To-Markdown/releases)
[![License](https://img.shields.io/badge/license-MIT-F59E0B?style=flat-square)](LICENSE)

</div>

<p align="center">
  <img src="docs/images/app-window.png" alt="The app after converting two Word files: the format list on the left marks DOCX, the queue shows one row as Converted and one as Converted with warnings, and the Markdown tab shows the resulting heading, numbered list, and table" width="900">
</p>

## 💡 In plain words

You give the app a document, for example a Word report with a table and a photo. It gives back one text file in Markdown, a simple format that AI chat tools and note apps read well. The text, headings, tables, and pictures stay together in that one file. Everything happens on your own computer, so the document never leaves it.

## 🔎 Overview

Hybrid Document to Markdown turns Word, PDF, Office, web, and text files into Markdown that people and LLMs can read. It runs entirely on your computer, with no cloud service, account, or API key. Each document becomes one `.md` file, and its images travel inside that file as Base64.

> [!NOTE]
> This is an independent portfolio project, not affiliated with Microsoft. Its Word equation support is adapted from [Microsoft MarkItDown](https://github.com/microsoft/markitdown) (MIT license).

## ✨ Features

- One self-contained `.md` file per document, with images embedded as Base64.
- Headings, numbered lists, tables, footnotes, and Word equations (as LaTeX) carry over when the source defines them.
- Batches of same-type files convert together, and one failed file does not stop the rest.
- Hidden sheets, slides, and text are left out, with a warning that names what was skipped.
- Content outside the main text is kept: PDF links, form values, and comments; Excel formula results, links, comments, and chart titles; Word headers, footers, and comments; PowerPoint links.
- Each file in the queue shows its own progress and status, and counters at the top track files, conversions, warnings, and saves.
- A preview shows the Markdown, any warnings, and file details before you copy or save it.
- Each conversion runs in a separate process, so the window stays responsive a stuck file times out after 120 seconds, and a file that needs more than 2 GiB of memory stops with a clear message.

## ⬇️ Download

The portable build runs on 64-bit Windows 10 or 11 and needs no Python. Current version: **0.1.0-beta.6** (beta).

1. Open [v0.1.0-beta.6](https://github.com/DrBham/Hybrid-Document-To-Markdown/releases/tag/v0.1.0-beta.6), or the [list of all releases](https://github.com/DrBham/Hybrid-Document-To-Markdown/releases), and download `HybridDocToMarkdown-<version>-windows-x64.zip` (about 87 MB).
2. Extract the zip to any folder (about 195 MB).
3. Run `HybridDocToMarkdown.exe` inside the extracted `HybridDocToMarkdown` folder.

> [!IMPORTANT]
> The app is not code-signed yet, so Windows SmartScreen may say it "protected your PC". Choose **More info**, then **Run anyway**.

To check that the download is intact, compare its hash with the `.sha256` file on the release page:

```powershell
Get-FileHash .\HybridDocToMarkdown-<version>-windows-x64.zip -Algorithm SHA256
```

## 🔒 Privacy and trust

- **No network use.** The app opens no network connections. Conversion runs in a separate process that blocks Python network access, and links or remote images inside documents are never fetched.
- **No hidden script in the output.** Text in a document that looks like an HTML tag, such as `<script>`, is written as `\<script>`, so a Markdown viewer shows it instead of running it. Event handlers and `javascript:` links are removed from HTML kept for complex tables.
- **Your files stay where you put them.** The app reads only the files you add, writes Markdown only when you press **Save Markdown**, and deletes the worker's temporary files after each conversion.
- **Built in public.** From v0.1.0-beta.2 on, each release is built by [GitHub Actions](.github/workflows/release.yml) from the tagged source, tested, smoke-tested as a packaged app, and published with a signed build-provenance attestation.

To confirm a download came from that workflow, use the [GitHub CLI](https://cli.github.com/):

```powershell
gh attestation verify .\HybridDocToMarkdown-<version>-windows-x64.zip --repo DrBham/Hybrid-Document-To-Markdown
```

## 🚀 Run from source

You need Windows 10 or 11, Python 3.13, and Git. Dependencies are installed locally and are not stored in this repository.

1. Clone the repository:

   ```powershell
   git clone https://github.com/DrBham/Hybrid-Document-To-Markdown.git
   cd Hybrid-Document-To-Markdown
   ```

2. Create and activate a virtual environment:

   ```powershell
   python -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```

3. Install the pinned dependencies and check them:

   ```powershell
   python -m pip install -r requirements.txt
   python -m pip check
   ```

   Expected output of the last command:

   ```text
   No broken requirements found.
   ```

4. Start the app:

   ```powershell
   $env:PYTHONPATH = "src"
   python -m document_converter
   ```

   The window from the screenshot above opens.

5. Drop a document onto the window, press **Convert files**, and then **Save Markdown**.

`requirements.txt` pins the tested versions. `requirements.in` lists the direct dependencies.

## 🔬 Try it

These scenarios take about 10 minutes and use two Word documents of your own (any `.docx` files) plus one `.csv` file. Every result below was checked on 2026-12-15 by driving the app's window from a script, off screen, with real conversions.

### Scenario 1: Convert Word documents and save the Markdown

1. In **Formats** on the left, click **DOCX**.
   ✅ The dashed drop strip reads *Drop .DOCX files here, or*.
2. Click **Choose files** and pick your two `.docx` files. You can also drop them onto the drop strip.
   ✅ **Quest log** shows *2 files selected · .DOCX batch*, both rows say *Pending*, and the **DOCX** button shows *2*.
3. Click **Convert files**.
   ✅ Each row moves from *Pending* to *Converting* to *Converted* (or *Converted with warnings*) as its file finishes. A notice says *Converted 2 files — ready to save*, the **converted** counter at the top reads *2*, and the **Markdown** tab shows the first file.
4. Check the folder field under the preview, or click **Folder** to pick another one. The default is `Documents\Markdown Output`.
5. Click **Save Markdown**.
   ✅ Both rows change to *Saved*, a notice says *Saved 2 files to …*, the **saved** counter reads *2*, and the folder now holds one `.md` file per document.

### Scenario 2: Review a result and copy it

1. Click a row in **Quest log**.
   ✅ The **Markdown** tab shows that file's Markdown, and the **Details** tab lists its size, status, output name, and line count.
2. If the row says *Converted with warnings*, click the yellow **1 warning** chip under the preview.
   ✅ The **Warnings · 1** tab opens and lists the notes, for example *Hidden Word text was skipped*. Warnings are not errors; the file is saved normally.
3. Click **Copy**.
   ✅ The button shows *Copied!* for a moment, and the full Markdown is on your clipboard, ready to paste into a chat or note.

### Scenario 3: One file type per batch

1. Drop a `.docx` file and a `.csv` file onto the drop strip at the same time.
   ✅ A message explains that dropped files use different formats and asks for one file type per batch.
2. Click **Clear all**.
   ✅ The list empties and reads *0 files selected*, ready for a new batch.

### Example result

A Word file with a heading, a paragraph, a numbered list, a table, and an equation becomes this Markdown:

```markdown
# Quarterly results

Revenue grew in every region.

1. North
2. South

| Region | Growth |
| --- | --- |
| North | 12% |

Growth rate: $\frac{new}{old}$
```

### If something goes wrong

| Symptom | Fix |
|---|---|
| Windows shows "Windows protected your PC" | The app is not code-signed yet. Choose **More info**, then **Run anyway**. |
| *Dropped files use different formats* | Add one file type per batch; click **Clear all** before switching types. |
| The file picker does not show your files | Click the matching format under **Formats** first; dropping files works for any supported type. |
| A scanned PDF gives images but no text | The app does not read text from pictures (no OCR). |
| A row says *Failed* | Click it to read the reason. Encrypted, damaged, or over-100 MiB files cannot be converted. |

To start over, click **Clear all**. Saved `.md` files stay in the output folder until you delete them; when you save again, the app asks before overwriting files with the same name.

## 🗂️ Supported formats

| Format | Extensions | What carries over | Status |
|---|---|---|:---:|
| Word | `.docx` | Headings, list numbering, tables, equations, footnotes, images | ✅ |
| PDF | `.pdf` | Text layout, ruled tables, images placed in their table cells | ✅ |
| PowerPoint | `.pptx` | Slide text, images, chart data | ✅ |
| Excel | `.xlsx` | Cell values, formulas, images by cell anchor | ✅ |
| Text and data | `.txt`, `.csv`, `.json`, `.xml` | Source text, unchanged | ✅ |
| Web | `.html`, `.htm` | Text, tables, preformatted blocks | ✅ |
| Scanned PDF | `.pdf` (image only) | Page images are kept; text is not extracted (no OCR) | ⚠️ |
| Older Office files | `.doc`, `.xls`, `.xlsb`, `.ppt`, `.rtf` | Text, headings, lists, tables, notes, links, images | 🔜 |
| OpenDocument | `.odt`, `.ods`, `.odp` | Text, headings, lists, tables, notes, images | 🔜 |
| E-books and notebooks | `.epub`, `.fb2`, `.ipynb` | Chapters, notes, images; code cells with their output | 🔜 |
| Mail and web archives | `.eml`, `.msg`, `.mht`, `.mhtml` | Sender, date, body, attachments the app can read | 🔜 |

Rows marked 🔜 are in the source code on `main` and come with the next beta. The v0.1.0-beta.6 download does not have them.

## 🧭 Usage

- **Cancel** appears while a batch runs. It stops the current file and keeps the files that already finished.
- From the keyboard, press **Tab** until the drop strip is focused, then **Enter** or **Space** opens the file picker.
- The app writes nothing except the `.md` files you save. If a file with the same name already exists, it asks whether to overwrite it, keep it, or cancel.

<details>
<summary>Use the converter from Python</summary>

```python
from pathlib import Path

from document_converter.core.router import ConverterRouter
from document_converter.services.markdown_exporter import MarkdownExporter

result = ConverterRouter().convert(Path("report.docx"))
MarkdownExporter().export(result.markdown, Path("report.md"), overwrite=False)
```

Use `BatchConverter().convert(paths)` for several files of one type. Encoding, PDF modes, sheet selection, and asset ZIP export are covered in [docs/QUALITY_IMPLEMENTATION.md](docs/QUALITY_IMPLEMENTATION.md#api-and-compatibility).

</details>

## 🔄 How it works

The diagram shows one document's path: validation, a format converter, and image extraction run before the Markdown reaches the preview.

```mermaid
flowchart LR
    A[Document]:::input --> B[Validate]:::process
    B --> C[Route by extension]:::process
    C --> D[Format converter]:::process
    C --> E[Extract images]:::process
    D --> F[Markdown with Base64 images]:::output
    E --> F
    F --> G[Preview and save]:::output

    classDef input fill:#B59A68,stroke:#5E4F33,color:#171512
    classDef process fill:#2C2924,stroke:#B59A68,color:#D8D2C5
    classDef output fill:#879285,stroke:#4A5248,color:#171512
```

Each format has its own converter. DOCX uses Mammoth plus Word XML parsing, PDF uses pdfplumber geometry, PPTX uses python-pptx, XLSX uses openpyxl, and the text formats keep their source as is.

<details>
<summary>Project structure</summary>

```text
src/document_converter/
├── converters/      Format-specific converters (DOCX, PDF, Office, HTML, text)
├── core/            Models, options, validation, routing, output contract
├── embedded_media/  Image extraction and Base64 placement
├── services/        Batch runs, worker process, export
└── gui/             PySide6 window, pixel theme and widgets
tests/               Unit, integration, and GUI tests
tools/               Quality probes and the benchmark gate
docs/                Acceptance reports, benchmark results, screenshots
assets/              Logo and bundled pixel fonts (SIL OFL)
```

</details>

## 🧪 Testing

With the virtual environment active:

```powershell
python -m pytest -q
```

Expected last line:

```text
303 passed
```

The benchmark converts a generated corpus in fresh processes and exits non-zero if any check fails:

```powershell
python tools/evaluate_q5.py --repeat 3 --output benchmark-result.json
```

The latest recorded run is in [docs/benchmarks/q6-final-windows.json](docs/benchmarks/q6-final-windows.json).

<details>
<summary>Build the portable release</summary>

```powershell
python -m pip install pyinstaller
python tools/build_release.py
python tools/smoke_release.py dist/HybridDocToMarkdown/HybridDocToMarkdown.exe <folder-with-sample-files>
```

`build_release.py` writes the app folder to `dist/` and the zip plus its `.sha256` to `release/`. `smoke_release.py` starts the packaged window off screen and converts every file in the sample folder (or one generated sample per format when no folder is given) with the packaged parser; it exits non-zero on any failure.

Published releases are built by GitHub Actions instead. Versions follow [Semantic Versioning](https://semver.org/): set `__version__` in `src/document_converter/__init__.py`, commit, then push a matching tag. The workflow refuses a tag that differs from `__version__` and creates a draft release to review and publish.

```powershell
git tag v<version>
git push origin v<version>
```

</details>

## ⚠️ Limitations

> [!WARNING]
> Base64 makes a file about one third larger than its original images, and not every Markdown viewer or AI chat displays embedded images.

- Images are kept, not described. There is no OCR.
- A batch accepts one file type at a time, and files over 100 MiB are rejected.
- Encrypted or damaged files may fail to convert.
- A file that needs more than 2 GiB of memory to convert stops with a memory message.
- Scanned PDFs, and PDF text whose font has no Unicode mapping (shown as `(cid:N)` with a warning), need OCR, which the app does not do.
- In text files, tags outside top-level ``` code blocks are escaped, so `<div>` inside inline code shows as `\<div>` in a viewer.
- The app ships as a portable zip with no installer: to remove it, delete its folder.

## 🗺️ Roadmap

| Milestone | Scope | Status |
|---|---|:---:|
| Conversion core | Ten extensions, desktop app, embedded images | ✅ |
| Quality hardening | Fidelity, reliability, and benchmark gate ([final audit](docs/Q6_FINAL_AUDIT.md)) | ✅ |
| Word fidelity | Equations, list numbering, headings, image alt text | ✅ |
| Portable release | Windows zip on GitHub Releases (v0.1.0-beta) | ✅ |
| Trusted builds | Releases built by GitHub Actions with build provenance and file version info (v0.1.0-beta.2) | ✅ |
| Quest Log window | Format list, per-file progress, Markdown / Warnings / Details tabs (v0.1.0-beta.3) | ✅ |
| Stress-tested parsing | 2,443 public test files; damaged images, odd encodings, and malformed CSV or JSON no longer fail a whole file (v0.1.0-beta.4) | ✅ |
| Safe Markdown output | Document text shaped like HTML tags stays text; HTML tables lose event handlers and script links (v0.1.0-beta.5) | ✅ |
| Nothing silently dropped | 2,231 public files checked word by word; links, notes, form values, formula results, and headers or footers now reach the Markdown (v0.1.0-beta.6) | ✅ |
| More formats, faster, lighter | Older Office files, OpenDocument, e-books, mail, notebooks; files convert side by side (next beta, see [Unreleased](CHANGELOG.md#unreleased)) | 🔜 |
| Code signing | Signed executable to reduce SmartScreen warnings | 🔜 |

See [CHANGELOG.md](CHANGELOG.md) for the full history.

## 📖 Glossary

| Term | Meaning |
|---|---|
| Markdown (`.md`) | A plain-text format that marks headings, lists, and tables with simple symbols such as `#` and `-`. |
| LLM | A large language model, the kind of AI behind chat assistants. |
| Base64 | A way to write a picture as plain text so it can live inside the `.md` file. |
| OCR | Optical character recognition: reading text out of a picture. This app does not do it. |
| LaTeX | A text notation for math formulas, such as `\frac{a}{b}` for a fraction. |
| SHA256 hash | A fingerprint of a file; if one byte changes, the fingerprint changes. |
| SmartScreen | The Windows feature that warns about apps it does not know yet. |
| Build provenance | A signed record, kept by GitHub, of which source code and workflow produced a download. |

## 📄 License

Project code is released under the [MIT License](LICENSE). Third-party libraries and the bundled fonts keep their own licenses, listed in [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).
