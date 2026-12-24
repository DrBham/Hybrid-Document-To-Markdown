**Please replace older versions.** In v0.1.0-beta.6, a prepared PDF could make Windows sign in to a stranger's server with your account. This version never opens such addresses. The versions before beta.6 use the same PDF library, so replace them too.

## What is new

- 50 file extensions instead of 10: old Office files (`.doc`, `.xls`, `.ppt`), OpenDocument, RTF, e-mail, e-books, notebooks, and more. Microsoft Office is not needed.
- Printed text in scanned PDFs and pictures is read on your computer, without internet. The picture stays, so that you can compare.
- A new window with four steps: add, convert, check, save. It takes whole folders and mixed file types in one list.
- Files inside files are converted too, such as a sheet in a Word document or an attachment of a mail.
- A locked PDF opens with its password. The app does not keep the password.
- Pictures can be saved in a folder beside the Markdown file.
- Better tables in PDF and Excel files, and better reading order in PDF pages with columns.
- Several files convert at the same time, and the download has about 47 MB instead of 87 MB.

## Install

1. Download `HybridDocToMarkdown-0.1.0-beta.7-windows-x64.zip` below and extract it to any folder. It needs 64-bit Windows 10 (version 1809 or later) or Windows 11, and no Python.
2. Run `HybridDocToMarkdown.exe` in the extracted folder.
3. The app is not code-signed yet, so Windows SmartScreen may say it "protected your PC". Choose **More info**, then **Run anyway**.

If you have an older version, delete its folder. Move Markdown files out first if you saved any there.

## Check the download

Download the `.sha256` file too. In that folder, hold **Shift**, right-click an empty spot, open the terminal or PowerShell, and run this line. `True` means that the zip is complete and unchanged.

```powershell
$zip = "HybridDocToMarkdown-0.1.0-beta.7-windows-x64.zip"; (Get-FileHash $zip).Hash -eq (Get-Content "$zip.sha256").Split()[0]
```

## Good to know

Text recognition makes mistakes, above all with handwriting and poor photos, so compare names and amounts with the picture. The app unlocks PDF files only, not locked Office files. All changes are in the [changelog](https://github.com/DrBham/Hybrid-Document-To-Markdown/blob/v0.1.0-beta.7/CHANGELOG.md).
