<div align="center">

<img src="assets/branding/app-logo.png" alt="Hybrid Document to Markdown logo" width="112">

# Hybrid Document to Markdown

A Windows app that turns Word, PDF, Excel, PowerPoint, mail, and scans into Markdown text, on your own computer.

[![Tests](https://img.shields.io/badge/tests-1923%20passed-16A34A?style=flat-square&logo=pytest&logoColor=white)](#-run-from-source)
[![Release](https://img.shields.io/github/v/release/DrBham/Hybrid-Document-To-Markdown?include_prereleases&style=flat-square&color=B59A68)](https://github.com/DrBham/Hybrid-Document-To-Markdown/releases)
[![Platform](https://img.shields.io/badge/platform-Windows-0078D4?style=flat-square&logo=windows&logoColor=white)](https://github.com/DrBham/Hybrid-Document-To-Markdown/releases)
[![License](https://img.shields.io/badge/license-MIT-F59E0B?style=flat-square)](LICENSE)

</div>

<p align="center">
  <img src="docs/images/window-result.png" alt="The window after converting seven files: the list on the left shows five files as Converted, one as 1 to check, and a locked PDF that asks for its password; the pane on the right shows the Markdown of a Word file with headings, a numbered list, and a table; the gold key at the bottom says Save 6 files" width="900">
</p>

## 💡 What it does

You add documents, the app converts them, and you save the result as Markdown. Markdown is plain text with simple marks for headings, lists, tables, and pictures. AI chat tools, note apps, and wikis can read it, so a long report or contract is ready to be summarized by an AI. You need no account and no Microsoft Office, and the app sends your documents nowhere.

- Keeps headings, lists, tables, links, footnotes, comments, equations, and pictures.
- Reads printed text in scans and photos, without internet.
- Converts files inside files, such as the attachments of a mail or a PDF.
- Opens a locked PDF when you type its password.
- Shows the result before you save it, and lists the places you should check.

| Kind | File types |
|---|---|
| Word | `.docx` `.docm` `.doc` |
| PDF | `.pdf` |
| PowerPoint | `.pptx` `.pptm` `.ppsx` `.ppsm` `.ppt` `.pps` |
| Excel and tables | `.xlsx` `.xlsm` `.xls` `.csv` |
| Pictures and scans | `.png` `.jpg` `.jpeg` `.tif` `.tiff` `.webp` |
| Web pages | `.html` `.htm` |
| E-mail | `.eml` `.msg` |
| Plain text | `.txt` |

> [!NOTE]
> This is an independent project, not affiliated with Microsoft. Its Word equation support is adapted from [Microsoft MarkItDown](https://github.com/microsoft/markitdown) (MIT license).

## ⬇️ Download

For 64-bit Windows 10 (version 1809 or later) and Windows 11. Nothing to install. Current version: **0.1.0-beta.9** (beta).

This page describes the code in this repository, which is newer than the download. Beta.9 reads more file types, but it knows less about tables and charts. The [changelog](CHANGELOG.md) lists the differences under *Unreleased*.

1. Open the [release page](https://github.com/DrBham/Hybrid-Document-To-Markdown/releases/tag/v0.1.0-beta.9) and download `HybridDocToMarkdown-0.1.0-beta.9-windows-x64.zip` (about 47 MB).
2. Right-click the zip, choose **Extract All**, and pick any folder (about 101 MB).
3. Run `HybridDocToMarkdown.exe` in the extracted folder.

> [!IMPORTANT]
> The app is not code-signed yet, so Windows may say it "protected your PC". Choose **More info**, then **Run anyway**.

In v0.1.0-beta.8, press **Update** in the app instead. Replace older versions by hand: in v0.1.0-beta.6, and probably in those before it, a prepared PDF could make Windows sign in to a stranger's server with your account ([changelog](CHANGELOG.md)).

<details>
<summary>Check that the download is unchanged</summary>

Download the `.sha256` file from the same page, open PowerShell in the download folder, and run:

```powershell
$zip = "HybridDocToMarkdown-0.1.0-beta.9-windows-x64.zip"; (Get-FileHash $zip).Hash -eq (Get-Content "$zip.sha256").Split()[0]
```

`True` means that the file is complete and unchanged. After `False`, delete it and download it again.

[GitHub Actions](.github/workflows/release.yml) builds and tests every release and signs a record of it. With the [GitHub CLI](https://cli.github.com/), you can confirm that your zip came from there:

```powershell
gh attestation verify .\HybridDocToMarkdown-0.1.0-beta.9-windows-x64.zip --repo DrBham/Hybrid-Document-To-Markdown
```

</details>

## 🔬 Try it

1. Drag a few documents onto the window.\
   ✅ Every row in the list says *Waiting*.
2. Click the gold key **Convert**.\
   ✅ The rows change to *Converted*, or to *1 to check* when the app has a note about the file.
3. Click a row.\
   ✅ The **Markdown** tab shows the text. The **To check** tab lists what to compare with the original.
4. Click the gold key again, now called **Save**.\
   ✅ The rows say *Saved*, and the gold key becomes **Open folder**.

More to try:

- **A summary from an AI chat:** click **Copy** above the result, paste it into the chat, and ask for a summary. If the document has pictures, click **Text only** beside it: each picture becomes its name, so the text stays short. What you paste goes to the company behind the chat.
- **A scan:** add a photo or scanned PDF of a printed page. The result holds the picture and the text that the app read from it. Compare names and amounts with the picture.
- **A locked PDF:** add a PDF with a password. Its row says *Needs a password* and opens a field. Type the password and press **Enter**.

A Word file with a heading, a list, a table, and an equation becomes:

```markdown
# Quarterly results

1. North
2. South

| Region | Growth |
| --- | --- |
| North | 12% |

Growth rate: $\frac{new}{old}$
```

| What you see | What to do |
|---|---|
| *Failed* | Click the row. The tab **What happened** gives the reason and the next step. |
| *1 to check* | The file is converted. Almost every PDF gets a note, because a PDF does not store its reading order or tables. |
| *Stopped: no progress for a long time.* | Open the file in its own program, save a new copy, and add that. |
| The pictures do not show in your Markdown program | Click **Pictures inside** at the bottom, choose **In a folder beside the file**, and save again. |

Everything also works from the keyboard: **Ctrl+O** adds files, **Ctrl+Enter** presses the gold key, **F5** tries failed files again.

## 🔒 Privacy

- The app goes online only when you press **Update**. It asks GitHub for a newer version and downloads nothing until you agree. It sends nothing from your documents.
- It never opens links or web pictures in a document. Text that looks like HTML code stays plain text, so a Markdown program shows it and does not run it.
- It removes the location, camera, and author from photos.
- Temporary copies are deleted, at the latest when the app closes or, after a crash, at the next start. Passwords are never written to the disk.

## ⚠️ Limits

- **Scans:** the app found 96.5 % of the words on 40 scanned letters and magazines, 88.4 % on 24 photos of receipts, and 84.9 % on 50 forms. Handwriting and poor photos are worse. It reads Latin, Greek, Chinese, and Japanese, but not Arabic or Cyrillic. Very old processors (without SSE4.1) cannot use this part.
- **PDF tables:** about one in five checks failed in our test (803 of 1,020 passed). Compare tables with the original.
- **PDF charts:** a chart or diagram comes out as a picture. The numbers along its axes are in the description, but its values are not a table.
- **Size:** files over 100 MB, PDF files over 500 pages, and workbooks over 1,000,000 cells are refused.
- **Locks:** the app opens PDF files with a password, but no locked Word, Excel, or PowerPoint files. Save a copy without the password and add that.
- **Not tested yet:** an old computer with 2 GB of memory.

## 📊 Compared with MarkItDown and Pandoc

The same public files went through this app, [MarkItDown](https://github.com/microsoft/markitdown) 0.1.10, and [Pandoc](https://pandoc.org) 3.15 on 2027-01-01; the PDF rows of this app are from 2027-01-02. Most of these files were also used to improve this app, so the numbers favor it.

| Files | What counts | This app | MarkItDown | Pandoc |
|---|---|:---:|:---:|:---:|
| 231 PDF pages with columns | Text in the right order | **651** of 884 | 347 | ❌ |
| 188 PDF pages with tables | Values in the right cell | **803** of 1,020 | 202 | ❌ |
| 266 PDF pages | Page headers and footers left out | 251 of 753 | **289** | ❌ |
| 98 old scans | Text found, and in order | **78** of 456 | 0 | ❌ |
| 150 old Word files (`.doc`) | Words kept | **98.7 %** | ❌ | ❌ |
| 150 old PowerPoint files (`.ppt`) | Words kept | **97.0 %** | ❌ | ❌ |
| 150 old Excel files (`.xls`) | Words kept | **84.6 %** | 81.6 % | ❌ |
| 150 web pages | Words kept | **99.8 %** | 97.4 % | 98.4 % |

❌ means that the program does not read this kind of file.

Real Excel also opened 221 of the public workbooks: 98.6 % of their 739,127 cells show the same text in this app.

MarkItDown is faster with web pages, runs on macOS and Linux, and reads e-books, audio, and ZIP files. Pandoc reads more than 40 text formats and also writes Word and HTML. [docs/COMPARISON.md](docs/COMPARISON.md) has all results and how they were measured.

## 🚀 Run from source

You need Windows 10 or 11, Python 3.13, and Git.

```powershell
git clone https://github.com/DrBham/Hybrid-Document-To-Markdown.git
cd Hybrid-Document-To-Markdown
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
$env:PYTHONPATH = "src"
python -m document_converter
```

The window opens with an empty list. To run the tests, use `python -m pytest -q`; the last line says `1923 passed`.

```mermaid
flowchart LR
    A[Document]:::input --> B[Check size and content]:::process
    B --> C[Reader for the format]:::process
    B --> D[Text recognition for scans]:::process
    C --> E[Markdown with pictures]:::output
    D --> E
    E --> F[Look and save]:::output

    classDef input fill:#B59A68,stroke:#5E4F33,color:#171512
    classDef process fill:#2C2924,stroke:#B59A68,color:#D8D2C5
    classDef output fill:#879285,stroke:#4A5248,color:#171512
```

Files are converted outside the window's own process, with a time and memory limit, so a damaged file does not stop the app or the other files.

## 🤝 Contributing

- Something converts badly, or you miss a feature: [open an issue](https://github.com/DrBham/Hybrid-Document-To-Markdown/issues/new/choose). Issues are public, so never attach a private document.
- You want to change the code: [CONTRIBUTING.md](CONTRIBUTING.md) shows where everything is and how to test and build.
- You found a security hole: report it privately, as [SECURITY.md](SECURITY.md) describes.

## 📄 License

[MIT](LICENSE). Libraries, fonts, and text recognition models keep their own licenses, listed in [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).
