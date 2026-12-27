This version fixes the 87 problems that a bug hunt after v0.1.0-beta.8 found. If you have v0.1.0-beta.8, press **Update** at the bottom left of the app. You do not need the files below.

## What is new

- HTML right behind a web address in a document can no longer run in some viewers.
- More is kept: struck text, WordArt, stamps, form fields, page headers.
- An update that breaks off leaves an app that still starts. Your own files stay.
- Text that a PDF hides from its reader is in the result, and a note says so.
- Scans: receipts keep prices beside the goods, and pages on their side keep single digits.
- One damaged slide, layout, or picture costs only itself. Before, the whole file could be refused.
- Damaged files made to keep the app busy for hours, or to fill the memory, stop at a limit.
- The app also starts from a folder with a semicolon in its name, and ignores DLL files that lie beside it.

If you use v0.1.0-beta.6 or older, please replace it: a prepared PDF could make Windows sign in to a stranger's server with your account.

## Install

1. Download `HybridDocToMarkdown-0.1.0-beta.9-windows-x64.zip` below and extract it to any folder. It needs 64-bit Windows 10 (version 1809 or later) or Windows 11, and no Python.
2. Run `HybridDocToMarkdown.exe` in the extracted folder.
3. The app is not code-signed yet, so Windows SmartScreen may say it "protected your PC". Choose **More info**, then **Run anyway**.

If you have v0.1.0-beta.7 or older, delete its folder. Move Markdown files out first if you saved any there.

## Check the download

Download the `.sha256` file too. In that folder, hold **Shift**, right-click an empty spot, open the terminal or PowerShell, and run this line. `True` means that the zip is complete and unchanged.

```powershell
$zip = "HybridDocToMarkdown-0.1.0-beta.9-windows-x64.zip"; (Get-FileHash $zip).Hash -eq (Get-Content "$zip.sha256").Split()[0]
```

## Limits

Text recognition makes mistakes, above all with handwriting and poor photos, so compare names and amounts with the picture. The app unlocks PDF files only, not locked Office files. All changes are in the [changelog](https://github.com/DrBham/Hybrid-Document-To-Markdown/blob/v0.1.0-beta.9/CHANGELOG.md).
