This version can update itself. Older versions have no Update button, so please download this one by hand once.

## What is new

- **Update** at the bottom left asks GitHub for a newer version and shows what is new. It downloads and installs only after you agree.
- The download is checked before it is installed. If the installation fails, the old version comes back.
- The app contacts GitHub only when you press **Update**. Your documents stay on your computer.
- The torch that switched the effects is gone. The effects follow the animation setting of Windows.

If you use v0.1.0-beta.6 or older, please replace it: a prepared PDF could make Windows sign in to a stranger's server with your account.

## Install

1. Download `HybridDocToMarkdown-0.1.0-beta.8-windows-x64.zip` below and extract it to any folder. It needs 64-bit Windows 10 (version 1809 or later) or Windows 11, and no Python.
2. Run `HybridDocToMarkdown.exe` in the extracted folder.
3. The app is not code-signed yet, so Windows SmartScreen may say it "protected your PC". Choose **More info**, then **Run anyway**.

If you have an older version, delete its folder. Move Markdown files out first if you saved any there.

## Check the download

Download the `.sha256` file too. In that folder, hold **Shift**, right-click an empty spot, open the terminal or PowerShell, and run this line. `True` means that the zip is complete and unchanged.

```powershell
$zip = "HybridDocToMarkdown-0.1.0-beta.8-windows-x64.zip"; (Get-FileHash $zip).Hash -eq (Get-Content "$zip.sha256").Split()[0]
```

## Limits

Text recognition makes mistakes, above all with handwriting and poor photos, so compare names and amounts with the picture. The app unlocks PDF files only, not locked Office files. All changes are in the [changelog](https://github.com/DrBham/Hybrid-Document-To-Markdown/blob/v0.1.0-beta.8/CHANGELOG.md).
