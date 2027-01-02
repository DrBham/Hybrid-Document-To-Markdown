# Comparison with MarkItDown and Pandoc

The same files went through this app, [MarkItDown](https://github.com/microsoft/markitdown) 0.1.10, and [Pandoc](https://pandoc.org) 3.15 on one computer on 2027-01-01; the PDF rows of this app are from 2027-01-02. Most of these files were also used to improve this app, so the numbers favor it. The 36 table pages in the fifth row were kept apart while the tables were improved for the next version.

| Files | What counts | This app | MarkItDown | Pandoc |
|---|---|:---:|:---:|:---:|
| 231 PDF pages with columns | Text in the right order | 651 of 884 | 347 of 884 | ❌ |
| 62 PDF pages with long, small text | Text found | 371 of 442 | 138 of 442 | ❌ |
| 266 PDF pages | Page headers and footers left out | 251 of 753 | 289 of 753 | ❌ |
| 188 PDF pages with tables | Values in the right cell | 803 of 1,020 | 202 of 1,020 | ❌ |
| 36 of these, kept apart | Values in the right cell | 144 of 186 | 42 of 186 | ❌ |
| 98 old scans | Text found, and in order | 78 of 456 | 0 of 456 | ❌ |
| 150 Word 97-2003 files | Words kept | 98.7 % | ❌ | ❌ |
| 150 PowerPoint 97-2003 files | Words kept | 97.0 % | ❌ | ❌ |
| 150 Excel 97-2003 files | Words kept | 84.6 % | 81.6 % | ❌ |
| 150 web pages | Words kept | 99.8 % | 97.4 % | 98.4 % |

❌ means that the program does not read this kind of file.

The speed is close: 40 web pages took 1.8 s with this app, 1.2 s with MarkItDown, and 3.4 s with Pandoc. 20 PDF pages with columns took 3.5 s with this app and 4.7 s with MarkItDown.

## When to choose another program

- **MarkItDown** is a Python library and a command, also for macOS and Linux. It reads e-books (EPUB), audio, ZIP files, and workbooks over 1,000,000 cells, which this app refuses. With an AI service that you connect, it can read scans.
- **Pandoc** is a command for Windows, macOS, and Linux. It reads more than 40 text formats, such as LaTeX, OpenDocument, RTF, and EPUB, and writes Word, HTML, and many others.

## How this was measured

- The PDF pages and their checks come from [olmOCR-bench](https://huggingface.co/datasets/allenai/olmOCR-bench), without its checks for formulas. Each page is a file of its own there. This app leaves out a header only when it repeats on several pages, so it scores low there.
- "Words kept" is the share of the words in a file that are also in the Markdown, averaged over the files; a file that failed counts as 0. Numbers are not counted, and neither is text that a converter adds.
- The words of the old Office files come from the text filters of Windows. For Excel they include names and hidden sheets, which this app leaves out with a note, so no program reaches 100 %.
- MarkItDown ran without plugins and without an AI service. One Excel file was stopped after 150 seconds.
- New Word, Excel, and PowerPoint files are not in the table. This app was compared with Microsoft Office instead, see below.

## Checked against Microsoft Office

Recorded on 2027-01-02. Word, Excel, and PowerPoint opened the same public files, and a script compared what they show with the result of this app. These files were also used to improve it.

| Files | What was compared | Result |
|---|---|---|
| 221 Excel workbooks | The text that Excel shows in 739,127 cells | 98.6 % are the same. Most of the others are dates, which Excel shows in the format of the computer. |
| 87 Word files | 3,999 list numbers and bullets | 3,855 are the same. The other 144 were checked by hand, and none was a mistake of the app. |
| 78 PowerPoint files | 9,409 paragraphs with their bullets and numbers | 9,136 are the same. The others were looked through: dates, page numbers, and footers that the app writes once, typed dashes, and web addresses. |

Word also saves the structure of a document in its PDF files. 78 such PDF files, whose original Word or Google file is public too, were kept apart while the app learned to use that structure:

| What the original holds | Found in the result of the PDF file |
|---|:---:|
| Headings | 967 of 1,044 |
| Table rows | 1,433 of 1,508 |
| List items | 2,915 of 3,745 |
| Paragraphs in one piece | 2,524 of 2,760 |

## Results of this app on public files

Recorded in December 2026, the e-mail files on 2027-01-02. The files are not in this repository.

| Files | Result |
|---|---|
| 629 Word 97-2003 and older | 615 converted, 13 damaged or locked ones refused with a message, 1 was an Excel file with a wrong name |
| 639 Excel 97-2003 and older | 618 converted, the others refused with a message |
| 390 PowerPoint 97-2003 | 357 converted, the others refused with a message |
| 171 e-mail files (`.eml`, `.msg`) | All converted |
| 1,187 PDF files | The same Markdown as before in half of the processor time (316 s instead of 619 s) |
