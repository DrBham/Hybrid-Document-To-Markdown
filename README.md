<div align="center">

<img src="assets/branding/app-logo.png" alt="Hybrid Document to Markdown logo" width="112">

# Hybrid Document to Markdown

A Windows desktop app that turns Word, PDF, Excel, PowerPoint, mail, scans, and other files into Markdown text, on your own computer.

[![Tests](https://img.shields.io/badge/tests-1944%20passed-16A34A?style=flat-square&logo=pytest&logoColor=white)](#-testing)
[![Python](https://img.shields.io/badge/python-3.13-3776AB?style=flat-square&logo=python&logoColor=white)](#-run-from-source)
[![PySide6](https://img.shields.io/badge/PySide6-6.12-41CD52?style=flat-square&logo=qt&logoColor=white)](https://doc.qt.io/qtforpython-6/)
[![Release](https://img.shields.io/github/v/release/DrBham/Hybrid-Document-To-Markdown?include_prereleases&style=flat-square&color=B59A68)](https://github.com/DrBham/Hybrid-Document-To-Markdown/releases)
[![Platform](https://img.shields.io/badge/platform-Windows-0078D4?style=flat-square&logo=windows&logoColor=white)](https://github.com/DrBham/Hybrid-Document-To-Markdown/releases)
[![License](https://img.shields.io/badge/license-MIT-F59E0B?style=flat-square)](LICENSE)

</div>

<p align="center">
  <img src="docs/images/window-result.png" alt="The window after converting seven files: the list on the left shows five files as Converted, one as 1 to check, and a locked PDF that asks for its password; the pane on the right shows the Markdown of a Word file with headings, a numbered list, and a table; the gold key at the bottom says Save 6 files" width="900">
</p>

## 💡 What it does

The app turns a document, such as a Word report or a scanned letter, into a Markdown file. Markdown is plain text with simple marks for headings, lists, tables, and pictures, and AI chat tools, note apps, and wikis can read it. The conversion runs on your own computer. You need no account, and your documents never leave it.

## ✨ Features

- Reads files with 35 different extensions, from Word, PDF, Excel, and PowerPoint to e-mail, e-books, and Office files from the 1990s. Microsoft Office is not needed.
- Reads printed text in scans and pictures offline. The picture stays in the result, so you can check the text against it.
- Keeps headings, numbered lists, tables, footnotes, links, comments, and Word equations.
- Converts files inside files, such as a sheet in a Word document or an attachment of a mail or a PDF, up to 50 for each document.
- Takes whole folders and any mix of file types in one list. A file that fails does not stop the others.
- Shows the result before you save it, with a list of the places to check.
- Saves pictures inside the Markdown file or in a folder beside it.
- Opens a locked PDF, Word, Excel, or PowerPoint file with its password, typed in its row. The password is not kept.
- Leaves out hidden sheets, slides, and text, and tells you what it left out.

> [!NOTE]
> This is an independent portfolio project, not affiliated with Microsoft. Its Word equation support is adapted from [Microsoft MarkItDown](https://github.com/microsoft/markitdown) (MIT license).

## ⬇️ Download

The app is a zip file that needs no installation and no Python. It runs on 64-bit Windows 10 (version 1809 or later) and Windows 11, on screens from 1024 x 600. Current version: **0.1.0-beta.9** (beta).

1. Open [v0.1.0-beta.9](https://github.com/DrBham/Hybrid-Document-To-Markdown/releases/tag/v0.1.0-beta.9), or the [list of all releases](https://github.com/DrBham/Hybrid-Document-To-Markdown/releases), and download `HybridDocToMarkdown-0.1.0-beta.9-windows-x64.zip` (about 47 MB).
2. Extract the zip to any folder (about 101 MB).
3. Run `HybridDocToMarkdown.exe` inside the extracted `HybridDocToMarkdown` folder.

> [!IMPORTANT]
> The app is not code-signed yet, so Windows SmartScreen may say it "protected your PC". Choose **More info**, then **Run anyway**.

If you have v0.1.0-beta.8, press **Update** in the app instead. Please replace every older version by hand. In v0.1.0-beta.6, a prepared PDF could make Windows sign in to a stranger's server with your account, and the versions before it use the same PDF library. The [changelog](CHANGELOG.md) has the details.

To check that the download is intact, also download the `.sha256` file from the release page. In File Explorer, hold **Shift**, right-click an empty spot in the download folder, choose **Open in Terminal** or **Open PowerShell window here**, and run:

```powershell
$zip = "HybridDocToMarkdown-0.1.0-beta.9-windows-x64.zip"; (Get-FileHash $zip).Hash -eq (Get-Content "$zip.sha256").Split()[0]
```

`True` means that the file is complete and unchanged. After `False`, delete it and download it again.

## 🔬 Try it

The four scenarios take about 10 minutes with your own files.

### Scenario 1: Convert a few documents and save them

1. Drag three documents onto the window, for example a Word file, an Excel file, and a CSV file. **Add files** and **Add folder** do the same.\
   ✅ The headline says *3 files to convert*, and every row in **Quest log** says *Waiting*.
2. Click the gold key **Convert 3 files**.\
   ✅ Each row changes to *Converted*, or to *1 to check* if the app has a note about that file. The headline says *3 files converted*.
3. Click a row.\
   ✅ The **Markdown** tab on the right shows the text of that file.
4. Look at **Save to** at the bottom. The folder is `Documents\Markdown Output`; **Change** picks another one.
5. Click **Save 3 files**.\
   ✅ The headline says *Quest complete*, the rows say *Saved*, and the gold key becomes **Open folder**.
6. Click **Open folder**.\
   ✅ Windows Explorer shows one `.md` file for each document.

### Scenario 2: Read a scan

1. Click **New batch** to empty the list. Add a picture of a printed page, such as a `.png` or `.jpg` file, or a scanned PDF.
2. Click **Convert 1 file**.\
   ✅ The row says *1 to check*, or *2 to check* for a PDF. The **Markdown** tab shows the text of the page and the picture itself.
3. Open the **To check** tab.\
   ✅ It says that the page was read by text recognition, and asks you to check names, numbers, and amounts against the picture.
4. Click **Text only**, beside **Copy**.\
   ✅ The text is on your clipboard. A note such as *[Picture: Page 1]* stands where a picture was.

### Scenario 3: Open a locked file

1. Add a PDF or an Office file that needs a password, and click **Convert 1 file**.\
   ✅ The row says *Failed* and *Needs a password*, and a field opens in it.
2. Type the password and press **Enter**.\
   ✅ The headline says *1 file converted*. If the password was wrong, the row says *Wrong password*, and you can type it again.

<p align="center">
  <img src="docs/images/window-password.png" alt="A locked PDF is selected: its row says Failed and Needs a password, with a field and the key Unlock; the pane on the right explains what happened and offers the keys Enter password and Remove" width="760">
</p>

### Scenario 4: Keep pictures in a folder

1. Add a document with pictures and convert it.
2. Click **Pictures inside** at the bottom and choose **In a folder beside the file**.\
   ✅ The key now says **Pictures beside**.
3. Click **Save 1 file**.\
   ✅ For `report.docx`, the output folder has `report.md` and a folder `report_files` with `image1.png`.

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

| What you see | What to do |
|---|---|
| Windows says "Windows protected your PC" | Choose **More info**, then **Run anyway**. The app is not code-signed yet. |
| A row says *Failed* | Click it. The tab **What happened** gives the reason and the next step. |
| A row says *1 to check* | The file is converted, and the tab **To check** lists what to compare with the original. Almost every PDF gets such a note, because the app has to work out its reading order and tables. |
| *Needs a password. Add a copy without one.* | The app cannot open this kind of lock. Save a copy without the password in the program of the file, and add that. |
| *Stopped: no progress for a long time.* | The file gave no new page for 120 seconds, or longer on a slow computer. Open it in its own program, save a new copy, and add that. |
| The text of a scan has mistakes | Compare it with the picture. A straight and sharp scan of printed text gives the best result. |
| *Files with these names exist* | Choose **Replace**, **Save only new names**, or **Cancel**. |

To start over, click **Clear all**. Saved files stay in the output folder until you delete them.

## 🗂️ Supported formats

| Kind | File types | What carries over |
|---|---|---|
| Word | `.docx` `.docm` `.doc` | Headings, list numbers, tables, equations, notes, comments, pictures |
| PDF | `.pdf` | Text in reading order, tables, links, form values, comments, pictures, printed text of scanned pages, attached files |
| PowerPoint | `.pptx` `.pptm` `.ppsx` `.ppsm` `.ppt` `.pps` | Slide text, nested lists, tables, speaker notes, chart data, pictures |
| Excel | `.xlsx` `.xlsm` `.xls` | Cells as Excel shows them, formulas, links, comments, drop-down choices, chart data, pictures |
| Rich text | `.rtf` | Text, headings, lists, tables, notes, pictures |
| Web pages | `.html` `.htm` `.xhtml` `.mht` `.mhtml` | Text, headings, lists, tables, links, code |
| E-mail | `.eml` `.msg` | Subject, sender, recipients, date, text, and attachments of the kinds in this table |
| E-books | `.epub` | Chapters, notes, pictures |
| Scans and pictures | `.png` `.jpg` `.jpeg` `.tif` `.tiff` `.bmp` `.webp` `.gif` | The printed text and the picture |
| Text and tables | `.txt` `.csv` `.tsv` | The same words; line breaks and columns stay, and tables become Markdown tables |
| Data | `.json` `.xml` | The content as it is, in a code block |

Files of Word 2 to 2003, Excel 2 to 2003, and PowerPoint 97 to 2003 are included. The app looks at the content of a file as well as its name, so a web page that was saved as `.xls` is read as a web page.

## 🧭 Usage

The gold key at the bottom right does the next step: convert, save, or open the folder. The window also works from the keyboard, and **Tab** reaches every part of it.

| Keys | What they do |
|---|---|
| **Ctrl+O**, **Ctrl+Shift+O** | Add files, add a folder |
| **Ctrl+Enter** | Press the gold key |
| **Ctrl+S** | Save everything that is converted |
| **F5** | Try the failed files again |
| **Delete** | Remove the selected files from the list; the documents stay where they are |

- **Cancel** stops the work. Files that are done stay done, and the others wait for the next **Convert**.
- **Update** at the bottom left asks GitHub for a newer version. If there is one, the app shows what is new and how large the download is, and nothing is downloaded until you agree. Then the app checks the SHA-256 checksum of the zip, closes, replaces its own files, and opens again. An update that breaks off leaves an app that still starts, the old version or the new one. Versions before v0.1.0-beta.8 do not have this button: download the new version by hand once.
- The effects are off when Windows has its animations off.
- The app asks before it replaces a file, and before it closes or clears results that are not saved.

## 🔒 Privacy and trust

- The app connects to the internet only when you press **Update**. It then contacts GitHub, which sees your IP address as with any download, and sends nothing from your documents. The app never opens links, web pictures, or linked files in a document, and the process that reads documents blocks Python network access.
- Text in a document that looks like an HTML tag, such as `<script>`, is written as `\<script>`, so a Markdown viewer shows it and does not run it. Pictures on the web become links, so opening the result contacts no server. The app removes location, camera, and author data from photos.
- The app reads only the files you add and writes Markdown only when you press **Save**. While it works, temporary copies are in the TEMP folder of your Windows user, for a locked file also an unlocked copy, and for a PDF with attached files copies of those. The app deletes them, at the latest when it closes or, after a crash, at the next start. The password itself is never written to the disk.
- The app stores one setting in the Windows registry: where pictures go.
- From v0.1.0-beta.2 on, [GitHub Actions](.github/workflows/release.yml) builds each release from the tagged source, runs the tests, tries the finished app, and publishes a signed record of the build.

To confirm that a download came from that workflow, use the [GitHub CLI](https://cli.github.com/):

```powershell
gh attestation verify .\HybridDocToMarkdown-0.1.0-beta.9-windows-x64.zip --repo DrBham/Hybrid-Document-To-Markdown
```

## ⚠️ Limitations

> [!WARNING]
> Text recognition makes mistakes. It found 96.5 % of the words on 40 scanned letters, magazines, newspapers, and reports, 84.9 % on 50 scanned forms, some filled in by hand, and 88.4 % on 24 photos of receipts. Handwriting and poor photos are worse. Always compare names and amounts with the picture.

- Text recognition knows Latin and Greek letters, Chinese, and Japanese. Other scripts, such as Arabic and Cyrillic, are not read. It needs a processor with SSE4.1; without it, scans keep their picture and get a note.
- Compare the tables of a PDF with the original. On 188 benchmark pages, 776 of 1,020 table checks passed. Most of these pages were used to improve the app; of the 186 checks on the 36 pages that were not, 140 passed.
- Files that are locked to an account (rights management) or with a certificate, and e-books with copy protection (DRM), cannot be opened. A locked file inside another file is named, not opened. Opening `.docx`, `.xlsx`, and `.pptx` files with a password was tested with files made for the tests, not with files saved by Office.
- Files attached to a PDF are converted up to 100 MB each and 256 MB together. Kinds the app does not read, such as `.zip`, are named.
- A file that makes no progress for 120 seconds is stopped; a slow computer gets more time.
- Files over 100 MB, PDF files over 500 pages, and workbooks over 1,000,000 cells are refused. Split them first.
- One conversion may use half of the installed memory, at least 768 MB and at most 2 GB. These limits were tested on a fast computer, not yet on an old one with 2 GB.
- A Markdown file with its pictures inside is about one third larger than the pictures alone, and some viewers and AI chats do not show them. **Pictures beside** avoids both.
- A code sample in a text file can show `\<div>` instead of `<div>` when it stands inside a line.
- The window is in English. To remove the app, delete its folder.

## 🚀 Run from source

Developers need Windows 10 or 11, Python 3.13, and Git.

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

   The window from the first picture opens with an empty list.

5. Drop a document onto the window, click **Convert 1 file**, and then **Save 1 file**.

`requirements.txt` pins the tested versions and the hashes of their files, so pip refuses a package that was changed. After an update of a version, `python tools/pin_hashes.py` writes the new hashes. `requirements.in` lists the direct dependencies.

<details>
<summary>Use the converter from Python</summary>

```python
from pathlib import Path

from document_converter.core.router import ConverterRouter
from document_converter.services.markdown_exporter import MarkdownExporter

result = ConverterRouter().convert(Path("report.docx"))
MarkdownExporter().export(result.markdown, Path("report.md"), overwrite=False)
```

`BatchConverter().convert(paths)` takes several files of any supported type and converts them outside your own process. Encoding, PDF modes, sheet selection, and export with picture files are covered in [docs/QUALITY_IMPLEMENTATION.md](docs/QUALITY_IMPLEMENTATION.md#api-and-compatibility).

</details>

## 🔄 How it works

The app checks a document first. A reader for its format then turns it into Markdown, with text recognition for scans, and you see the result before it is saved.

```mermaid
flowchart LR
    A[Document]:::input --> B[Check size and content]:::process
    B --> C[Reader for the format]:::process
    B --> D[Text recognition for scans]:::process
    C --> E[Pictures]:::process
    C --> F[Markdown]:::output
    D --> F
    E --> F
    F --> G[Look and save]:::output

    classDef input fill:#B59A68,stroke:#5E4F33,color:#171512
    classDef process fill:#2C2924,stroke:#B59A68,color:#D8D2C5
    classDef output fill:#879285,stroke:#4A5248,color:#171512
```

Files convert in separate processes with a time limit and a memory limit, so a crash affects only the file being converted. Up to four files run side by side, depending on the processor and the free memory.

Related formats share a path: `.doc` and `.rtf` become a page like `.docx`, and `.xls` becomes a plain `.xlsx` first. Word files use Mammoth and direct reading of the Word XML, slides use python-pptx, and PDF pages use pdfplumber and PDFium with separate code for columns and tables. ONNX Runtime runs two small PP-OCR models for text recognition.

<details>
<summary>Project structure</summary>

```text
src/document_converter/
├── converters/      One reader for each family of formats, text recognition, equations
├── core/            File checks, choice of the reader, options, rules for the output
├── embedded_media/  Finds pictures, cleans them, puts them in their place
├── services/        Batches, the separate process, limits, saving
└── gui/             The PySide6 window: strip, list, result pane, bottom row
assets/              Logo, pixel fonts (SIL OFL), window pictures, text recognition models
tests/               Unit, integration, window, and hostile-file tests
tools/               Release build, smoke test, benchmark, model builder, package hashes
packaging/           Start file of the packaged app, extra license texts
docs/                Quality reports, benchmark results, screenshots
```

</details>

## 🧪 Testing

With the virtual environment active:

```powershell
python -m pytest -q
```

Expected last line, with the time your computer needs:

```text
1944 passed
```

The benchmark converts a generated set of files in fresh processes and exits with an error if any check fails:

```powershell
python tools/evaluate_q5.py --repeat 3 --output benchmark-result.json
```

Results on public files that are not in this repository, recorded in December 2026:

| Files | Result |
|---|---|
| 629 Word 97-2003 and older | 615 converted, 13 damaged or locked ones refused with a message, 1 was an Excel file with a wrong name |
| 639 Excel 97-2003 and older | 618 converted, the others refused with a message |
| 390 PowerPoint 97-2003 | 357 converted, the others refused with a message |
| 238 mails and web archives | 237 converted |
| 1,187 PDF files | The same Markdown as before in half of the processor time (316 s instead of 619 s) |

<details>
<summary>Build the portable release</summary>

```powershell
python -m pip install -r requirements-build.txt
python tools/build_release.py
python tools/smoke_release.py (Get-Item release/*.zip).FullName
```

`build_release.py` writes the app folder to `dist/` and the zip with its `.sha256` file to `release/`. `smoke_release.py` unpacks the zip into a folder with a space and an accent in its name, opens the window off screen, and converts one sample of every format; it exits with an error on any failure.

Published releases are built by GitHub Actions instead. Versions follow [Semantic Versioning](https://semver.org/): set `__version__` in `src/document_converter/__init__.py`, write the text of the release page in `.github/release-notes.md`, commit, then push a matching tag. The workflow refuses a tag that differs from `__version__` and creates a draft release to review and publish.

```powershell
git tag v<version>
git push origin v<version>
```

</details>

## 📊 Comparison with other converters

The same files went through this app, [MarkItDown](https://github.com/microsoft/markitdown) 0.1.10, and [Pandoc](https://pandoc.org) 3.15 on one computer on 2027-01-01. Most of these files were also used to improve this app, so the numbers favor it. The 36 table pages in the fifth row were kept apart while the tables were improved for the next version.

| Files | What counts | This app | MarkItDown | Pandoc |
|---|---|:---:|:---:|:---:|
| 231 PDF pages with columns | Text in the right order | 650 of 884 | 347 of 884 | ❌ |
| 62 PDF pages with long, small text | Text found | 371 of 442 | 138 of 442 | ❌ |
| 266 PDF pages | Page headers and footers left out | 249 of 753 | 289 of 753 | ❌ |
| 188 PDF pages with tables | Values in the right cell | 776 of 1,020 | 202 of 1,020 | ❌ |
| 36 of these, kept apart | Values in the right cell | 140 of 186 | 42 of 186 | ❌ |
| 98 old scans | Text found, and in order | 78 of 456 | 0 of 456 | ❌ |
| 150 Word 97-2003 files | Words kept | 98.7 % | ❌ | ❌ |
| 150 PowerPoint 97-2003 files | Words kept | 97.0 % | ❌ | ❌ |
| 150 Excel 97-2003 files | Words kept | 84.6 % | 81.6 % | ❌ |
| 150 web pages | Words kept | 99.8 % | 97.4 % | 98.4 % |
| 27 RTF files | Words kept | 95.0 % | 85.1 % | 77.2 % |

❌ means that the program does not read this kind of file.

The speed is close: 40 web pages took 1.8 s with this app, 1.2 s with MarkItDown, and 3.4 s with Pandoc. 20 PDF pages with columns took 3.5 s with this app and 4.7 s with MarkItDown.

Choose another program when you need one of these:

- **MarkItDown** is a Python library and a command, also for macOS and Linux. It reads audio, ZIP files, and workbooks over 1,000,000 cells, which this app refuses. With an AI service that you connect, it can read scans.
- **Pandoc** is a command for Windows, macOS, and Linux. It reads more than 40 text formats, such as LaTeX and OpenDocument, and writes Word, HTML, and many others.

<details>
<summary>How this was measured</summary>

- The PDF pages and their checks come from [olmOCR-bench](https://huggingface.co/datasets/allenai/olmOCR-bench), without its checks for formulas. This app keeps page headers and footers on purpose, so it scores low there.
- "Words kept" is the share of the words in a file that are also in the Markdown, averaged over the files; a file that failed counts as 0. Numbers are not counted, and neither is text that a converter adds.
- The words of the old Office and RTF files come from the text filters of Windows. For Excel they include names and hidden sheets, which this app leaves out with a note, so no program reaches 100 %.
- MarkItDown ran without plugins and without an AI service. It reads the 27 RTF files as plain text, so their control codes are in the result. One Excel file was stopped after 150 seconds.
- New Word, Excel, and PowerPoint files are not in the table: there were too few with a reference text to compare.

</details>

## 🗺️ Roadmap

| Milestone | Scope | Status |
|---|---|:---:|
| Conversion core | Ten file extensions, desktop app, embedded pictures | ✅ Done |
| Quality hardening | Fidelity, reliability, and benchmark gate ([final audit](docs/Q6_FINAL_AUDIT.md)) | ✅ Done |
| Portable release | Windows zip on GitHub Releases (v0.1.0-beta) | ✅ Done |
| Trusted builds | Releases built by GitHub Actions with build provenance (v0.1.0-beta.2) | ✅ Done |
| Stress-tested parsing | 2,443 public and generated test files; damaged pictures and odd encodings no longer fail a whole file (v0.1.0-beta.4) | ✅ Done |
| Safe Markdown output | Document text shaped like HTML tags stays text (v0.1.0-beta.5) | ✅ Done |
| Nothing silently dropped | 2,231 public files checked word by word (v0.1.0-beta.6) | ✅ Done |
| Old formats, scans, new window | 50 file extensions, text recognition, files inside files, the window with four steps (v0.1.0-beta.7) | ✅ Done |
| Update button | The app finds, checks, and installs its next version after you agree (v0.1.0-beta.8) | ✅ Done |
| Bug hunt | 87 problems found in security, updates, and conversion, and fixed (v0.1.0-beta.9) | ✅ Done |
| Code signing | A signed program, so that SmartScreen warns less | 🔜 Next |

See [CHANGELOG.md](CHANGELOG.md) for the full history.

## 🤝 Contributing

Bug reports, ideas, and code are welcome.

- Something converts badly, or you miss a feature: [open an issue](https://github.com/DrBham/Hybrid-Document-To-Markdown/issues/new/choose). Issues are public, so never attach a private document.
- You want to change the code: read [CONTRIBUTING.md](CONTRIBUTING.md) first.
- You found a security hole: report it privately, as [SECURITY.md](SECURITY.md) describes.

## 📖 Glossary

| Term | Meaning |
|---|---|
| Markdown (`.md`) | A plain-text format that marks headings, lists, and tables with simple signs such as `#` and `-`. |
| Text recognition (OCR) | Reading the letters in a picture of a page and writing them as text. |
| CSV | A table saved as plain text, with a comma or another sign between the columns. |
| LaTeX | A way to write formulas as text, such as `\frac{a}{b}` for a fraction. The app writes Word equations this way. |
| Zip | One file that holds a whole folder. Windows opens it with a right-click and **Extract All**. |
| SmartScreen | The part of Windows that warns about programs it does not know yet. |
| SHA256 hash | A fingerprint of a file. If one byte changes, the fingerprint changes. |
| Build provenance | A signed record, kept by GitHub, of the source code and the workflow that made a download. |
| DRM | Copy protection of e-books that were bought. |
| SSE4.1 | A group of processor instructions that very old processors do not have. |

## 📄 License

Project code is released under the [MIT License](LICENSE). Third-party libraries, the bundled fonts, and the text recognition models keep their own licenses, listed in [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).
