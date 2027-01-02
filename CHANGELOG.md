# Changelog

## Unreleased

- The app now reads the 25 file types that people use most at work. It no longer reads `.rtf`, OpenDocument files (`.odt`,
  `.ods`, `.odp`), binary Excel workbooks (`.xlsb`), and Office templates (`.dot`, `.dotx`, `.dotm`, `.xlt`, `.xltx`,
  `.xltm`, `.pot`, `.potx`, `.potm`): Office and LibreOffice can save them as `.docx`, `.xlsx`, or `.pptx`. It no longer
  reads `.gif` and `.bmp` pictures, which any picture program saves as `.png`, and no e-books (`.epub`, `.fb2`), web
  archives (`.mht`, `.mhtml`, `.xhtml`), data files (`.json`, `.xml`, `.tsv`), and Jupyter notebooks (`.ipynb`).
- PDF files that Word, PowerPoint, or Google Docs saved hold the structure of the document. The app now uses it: headings,
  lists, paragraphs that go on over a page, and tables without lines, also with merged cells and turned headers, come out
  as in the original document. Large or bold text that is no heading is no longer shown as one.
- A part of an Excel sheet that was pasted into Word or PowerPoint as a picture is now also in the result as a table, below
  the picture. Other Windows drawings (EMF) have their words in the description of the picture.
- Excel: the result of a calculation that was pasted as a value is shown as Excel displays it: 43,784 and not
  43,783.766267309. Numbers that somebody typed keep all their decimals.
- Word and PowerPoint equations keep every part. Scripts before a letter (as in carbon-14), boxed formulas, phantoms,
  brackets with more than one part, such as P(A|B), and tracked changes inside an equation were lost without a note.
- An equation that cannot be written as LaTeX in full is now written as plain text, with a note.
- The app starts when an unused Windows DLL, such as `EdgeAngle.dll` or `dpnet.dll`, lies beside it.
- Office files that are locked to an account or a certificate (rights management) get a message of their own.
- Files attached to a PDF are converted and stand at the end of the result under "Embedded files". Before, they were only
  named.
- PDF charts and diagrams that are drawn with lines are in the result as pictures. Before, they were missing, and the
  numbers along their axes stood in the text. Those numbers are now the description of the picture.
- PDF tables with every other row shaded, as in many annual reports, stay one table. Before, the shaded rows and the
  others came out as separate tables. A currency sign at the edge of a column stands with its number: `$75,405`.
- PDF tables of numbers with names of sections between their rows, such as "Europe:" or "Operating expenses:", stay one
  table too. A label of two lines is one label, and a raised note sign such as "(1)" stays in its row.
- PDF tables: more tables without a full grid are found, rows and headings of several lines stay whole, and values stay
  below their own heading.
- PDF page headers, footers, and page numbers that repeat through a document are found in more cases and stay only once:
  with the page number inside the line ("Page 3 GAO-04-559"), with small Roman numerals, and close above the text.
- PDF scans that already hold a text layer: their ruled tables come out as tables. If that text is mostly unreadable, the
  app reads the page again, and keeps its own reading only when it has more sound words.
- A picture of a ruled table on a PDF page comes out as a table, with a note to compare it with the picture.
- Text recognition: more words are found in forms and receipts, above all between ruled lines, in lone digits, and in dark
  photos. Check boxes are recognized.

Security, from a check of the new code:

- A letter in a PDF font can stand for an empty line. In a table with merged cells, that ended the table for a Markdown
  viewer, and text behind it could load a picture from the web. It now stays inside its cell.
- Small PDF and Office files made to keep the app busy until it gave up, or to unpack gigabytes to the disk, stop at a
  limit. The limit for attached files counts for the whole document.
- About one in 30,000 old `.xls` files with a password was read as if it had none, and gave unreadable text. Such a file is
  now refused like the others.

Fixed:

- An `.xls` workbook whose first sheet is hidden showed that sheet empty, without a note. It is now skipped with a note.
- A Word table with a bookmark between two rows lost its merged cells.
- Some numbers of Word lists with several levels were wrong, such as 2.1 instead of 3.1. They now match those of Word.
- A list sign of a symbol font came out of some Word files as an unreadable character. It is a bullet now.
- A damaged drawing, attached to a PDF or inside a document, no longer stops the whole file.

Content in rare places of a file that was lost without a note, or came out wrong, is now kept:

- PDF: signs of the Symbol, Wingdings, Webdings, and ZapfDingbats fonts, such as Greek letters, ticks, and boxes, come out
  as the page shows them; an α was an "a" before. Vertical Japanese and Chinese text, descriptions of figures, comments in
  text boxes, more kinds of form fields, and the names of files that a link opens are kept too.
- Word: logos in the headers and footers of `.doc` files, addresses of links in headers and comments and
  on shapes, check boxes, list labels in notes, typed labels of charts, descriptions of drawings, and values that a form
  takes from its data.
- Excel: the choices and input messages of cells, the marks of check boxes, the choices of drop-downs, links and
  descriptions of shapes, numbers that only the chart holds, and errors such as `#SPILL!`. In `.xls` files also the meaning
  of names in formulas.
- PowerPoint: text on the master of old `.ppt` files, section names, descriptions of shapes, charts, and SmartArt, list
  numbers in tables, and the charts of Office 2016. A damaged shape no longer stops the whole file.
- Web pages: menus made of a picture with clickable areas, meanings of abbreviations, names of icon buttons, framed content,
  words that a style sheet adds, links in preformatted text, and MathML roots and fractions.
- E-mail: Reply-To, Sender, categories, and more details of invitations.
- Links and descriptions that hold a folder or a server name now show only the file name.

## 0.1.0-beta.9 — Bug hunt

A bug hunt and penetration test after beta.8 found 87 problems. This version fixes them. In beta.8, press **Update** to get it.

Security:

- Some Markdown viewers make a link of a bare web address and take the next sign with it. HTML that stood right behind
  an address in a document became live in them. Such a tag is now written as text.
- Pictures that a web page or notebook holds as data, style sheets that hide an address, and Mermaid drawings can no
  longer load something from the web when the Markdown is opened.
- The button that opens the output folder could start a program with the same name beside that folder.
- The app no longer loads DLL files that somebody put beside it in its folder.
- PDF text that a reader does not see (invisible, on a layer that is off, or outside the page) is still in the result, and
  a note now says so.
- A small damaged PDF could keep the app busy for hours, and a small page could unpack to more than the memory of the
  computer. Both now stop at a limit.
- The release build installs only packages whose content matches the recorded hashes, and the job that signs the download
  no longer runs any of them.

Fixed, update and window:

- An update that breaks off at any moment leaves an app that starts, and the next update clears up. Each version now
  keeps its parts in a folder with the version in its name, so that a single step changes the old app into the new one.
- The update waits for a second running installer, keeps files that you put into the folder of the app, and works with
  read-only files and a renamed program.
- The app starts from a folder with a semicolon in its name.
- The window saves before it closes, keeps the earlier result when a second conversion fails, and asks before it removes
  several unsaved results.
- Documents with very long paths open. A search for files does not run in circles through linked folders.

Fixed, conversion:

- Word, RTF: a table row that starts in a later column keeps its place. Raised, lowered and struck text also counts when
  a character style makes it.
- Word: older WordArt, symbols of the fonts Symbol and Wingdings, fields that Word draws without a stored result,
  pictures in footnotes, and table cells that old files hold beyond the declared number are no longer missing.
- PowerPoint: links on pictures and buttons and the text of the slide background are kept, and numbering starts again
  where the slide does.
- PowerPoint, Word: one damaged slide, layout or list of links costs only itself. Before, the whole file was refused.
- Excel: pictures inside cells and the chart types of Excel 2016 are read.
- All sheets (`.xlsx`, `.xls`, `.xlsb`, `.ods` and the XML format of Excel 2003): struck, raised and lowered text shows as
  such, and the header and footer of the page are named.
- OpenDocument sheets: a cell with several links keeps all addresses, and Indonesian dates keep their month names.
- CSV files with backslash escapes keep their columns.
- PDF: pictures look as on the page (no negatives, no black boxes, not upside down). Text of stamps, signatures and form
  fields is read, vertical headings in tables read forwards, attached files are named, and an amount, year or invoice
  number at the foot of a page is no longer taken for a page number. A note names pages whose text is damaged. On 188
  benchmark pages, 697 of 1,020 table checks pass; in beta.7 it was 634.
- Scans: a value in larger print stays beside its label, the prices of a receipt stay beside the goods, pages that lie on
  their side keep single digits and marks, "Jl." is no longer read as "JI.", and dirt no longer becomes Chinese signs.
- Web pages, mail: mail links and phone numbers stay, blocks such as header, nav and details no longer run together,
  frames and drawings are named in a note, and one unreadable byte no longer changes the character set of the whole text.
- Web pages: numbered lists keep their start, order and letters, list boxes show the chosen entry, links follow the base
  address of the page, and neighbouring bold parts no longer show asterisks.
- Mail: invitations keep their duration, exceptions and link, and the reply address is named.
- Text files of settings (`key=value`) keep their lines and comments. Very long lines and numbers with hundreds of zeros
  no longer stop a conversion.
- A picture that a page, book or notebook shows many times is written once, so the result stays small.
- E-books: a note mark is no longer glued to the number before it.
- Saving a text with thousands of "![" took minutes and is now immediate.

## 0.1.0-beta.8 — Update from inside the app

This is the first version that can update itself. Older versions have no Update button, so download this one by hand.

- **Update** at the bottom left asks GitHub for a newer version, shows what is new, and installs it after you agree. The download is checked against its SHA-256 checksum, other files in the app folder stay, and the old version comes back if the replacement fails. The app contacts GitHub only when you press the button.
- The torch that switched the effects is gone. The effects follow the animation setting of Windows.

## 0.1.0-beta.7 — Old formats, scans, and a new window

The app reads 50 file extensions instead of 10, reads the printed text in scans without internet, and has a new window. Please replace older versions; the security part says why.

Security:

- v0.1.0-beta.6 has a hole: a prepared PDF could name a font table on a network address, and Windows would have signed in to that server with the user's account. Such names are never opened now. The versions before beta.6 use the same PDF library, so please replace them too.
- Pictures that a document loads from the internet become links, and the camera and location data of pictures is removed.
- Files built to use up memory or time (deep nesting, repeated cells, huge pictures) are refused or cut with a warning.
- The new readers were attacked again with prepared files, and what was found is fixed. Three examples: a saved SVG drawing could run a script in a browser, text attached to a mail could become a live `javascript:` link, and a formula in a notebook could load a picture from the web.
- Commands in formulas that could open a script, load a picture, or restyle the page (`\href`, `\includegraphics`, `\style`, and their kind) are switched off in every format. Ordinary formulas stay as they are.

New formats, all read without Microsoft Office:

- Word 97-2003 and older (`.doc`, `.dot`), PowerPoint 97-2003 (`.ppt`, `.pps`, `.pot`), Excel 2 to 2003 (`.xls`, `.xlt`), `.xlsb`, and XML Spreadsheet 2003.
- Rich text (`.rtf`), and mail and web archives (`.eml`, `.msg`, `.mht`, `.mhtml`) with their attachments. Remote pictures are named, never fetched.
- OpenDocument (`.odt`, `.ods`, `.odp`), EPUB and FictionBook (`.fb2`) books, and Jupyter notebooks (`.ipynb`).
- Macro, template, and slide-show variants of the Office formats, Strict Open XML, `.tsv`, and `.xhtml`.
- Scanned PDF pages and pictures (`.png`, `.jpg`, `.tif`, `.bmp`, `.webp`, `.gif`). The app reads the printed text itself, without internet. The picture stays in the result, so the text can be compared with it.
- Files inside files: a sheet, document, slide deck, or PDF inside a Word, PowerPoint, Excel, or OpenDocument file is converted where it stands or listed under "Embedded files", at most 50 for one document. Linked files are named, never opened. Files attached to a PDF are named, not converted.
- The app looks at the content of a file as well as its name, so a web page saved as `.xls` is read as a web page.

Better results:

- PDF: tables with few or no ruled lines, superscripts, nested lists, words joined again after a line-end hyphen, and page numbers and repeated headers written once.
- PDF: tables that only have horizontal lines, shaded rows, two columns, or wrapped cells. On 188 benchmark pages, 634 of 1,020 table checks pass; without this work it was 539.
- PDF: text that was printed twice for a shadow or a bold look is read once ("CLIA", not "CCLLIIAA"), and pictures of turned or cropped pages stay in their place.
- PDF: pages with several columns, pages set sideways, and slanted text come out in reading order. A watermark is kept once.
- Excel: a sheet reads the way Excel shows it. Numbers, dates, and currencies keep their format, links stand in their cells, tables that share a sheet stay apart, and each formula is listed once below its table. Text boxes, discussions, choice lists, and check boxes are kept.
- Excel: `.xls`, `.xlsb`, and XML workbooks keep their merged cells and may have up to 1,000,000 cells. A damaged list of links, notes, or pictures costs only itself, with a warning.
- Word: labels nest as Word shows them, so "(a)" stands below "1.", in every number format of Word. A damaged Word file keeps the parts that can still be read.
- Word and PowerPoint: contents lists, charts, SmartArt, text boxes, task lists, and nested lists.
- Web pages saved by Word, Excel, Outlook, LibreOffice, or Google Docs keep their lists, notes, comments, and tables. A workbook saved as one web page gives a table for each sheet.
- Indonesian laws, letters, contracts, and theses: "BAB I", "Bagian Kesatu", and "Pasal 1" become headings with their titles in PDF, Word, RTF, and OpenDocument files, signature blocks and lines such as "Nama : ..." stay together, and "undang-undang" keeps its hyphen at a line end. This was checked with documents built for the tests.
- EMF, WMF, and TIFF pictures are redrawn as PNG, because browsers cannot show the originals.
- Plain text keeps its line breaks, columns, and boxes, and rows with tabs become a table.

Speed and old computers:

- The download has about 47 MB, text recognition included; v0.1.0-beta.6 has 87 MB.
- Files convert side by side, and a parser process stays ready for the next file. Fourteen Word files took 16.4 s and take 7.0 s; ten PDFs took 17.4 s and take 7.9 s.
- PDFs need about half the processor time: 316 s instead of 619 s for 1,187 public files, with the same result.
- The memory limit follows the computer: half of the installed memory, at least 768 MB and at most 2 GB. Conversions run below normal priority.
- The 120 second limit starts again after every finished page, slide, sheet, or chapter, and a slow computer gets more time.
- The window fits a 1024 x 600 screen.
- Large books convert chapter by chapter. A book of 3,000 chapters (27 MB) takes 85 s and 510 MB of memory; the time limit stopped such books before.

Window and reliability:

- The window is new: a writing desk with four steps, the list of files, a reading pane for the result, and one gold key that names the next step. The effects can be switched off.
- Pictures can be saved in a folder beside the Markdown file instead of inside it, and the result can be copied as text without its pictures.
- Notes and failures say what happened and what to do next.
- Files of different types and whole folders go into one list. Failed files can be tried again.
- A locked PDF opens with its password, typed in its row. The app does not store the password.
- The keyboard reaches every part of the window. Ctrl+Enter presses the gold key, Ctrl+O adds files, Ctrl+S saves, and F5 tries failed files again.
- The app asks before it closes or clears results that are not saved.
- A crashed parser, a locked file, or a sleeping computer no longer costs a finished result, and paths longer than 260 characters work.
- Python clears away unused parts of the window only in the thread of the window. In the converting thread, this could crash the app.

For developers: the MarkItDown package is no longer a dependency. The parts still in use (Word equations to LaTeX, and rules for links, pictures, and checkboxes) are in the source with their license notice. The zip has a `licenses` folder with the texts of all libraries in it, and the release workflow unpacks the finished zip and converts one sample of every format with it.

## 0.1.0-beta.6 — Nothing silently dropped

Checked against 2,231 public files (pdf.js, Apache POI, py-pdf, python-docx, python-pptx, MarkItDown, JSONTestSuite, csv-spectrum, Wikipedia, IRS forms, arXiv papers) plus a synthetic set where every feature carries a unique marker word. Each output is compared word by word with an independent text extraction.

- PDF: links (with their visible text), filled form fields, and comments or sticky notes are listed after each page. Links with a scheme other than http, https, or mailto are left out.
- PDF: sideways text on an upright page, such as an arXiv margin label, reads forward instead of reversed.
- PDF: right-to-left lines (Arabic, Hebrew) come out in reading order with base letters instead of reversed presentation forms.
- PDF: when the layout reader returns under half of the words PDFium finds on a page, that page uses PDFium's plain text, with a warning. A detected table grid that cannot hold the text beneath it is read as plain text instead of dropping that text.
- PDF: a malformed annotation (no `/Rect`) is skipped with a warning instead of failing the file.
- Excel: formula cells show their last cached result (`=A1*3 → 6`); cell hyperlinks, comments with their author, and chart, axis, and series titles are listed under each sheet. Date-only cells no longer show `T00:00:00`.
- Excel: Strict Open XML and pre-release workbooks fail with a message that says how to resave them, instead of converting to empty sheets.
- Word: headers, footers, and comments (with the text they refer to and the author) are listed at the end instead of being skipped. Tracked deletions now get a warning.
- PowerPoint: text hyperlinks keep their address.
- HTML: the page `<title>` is kept as a heading unless the first `<h1>` already says it; text, checkbox, and button values in forms are kept, while password and hidden fields never are.

## 0.1.0-beta.5 — Safe Markdown output

A security test with hostile HTML, Word, PowerPoint, PDF, and text files showed that text shaped like an HTML tag could reach the Markdown as live HTML, which some viewers run. This release writes it as plain text.

- HTML: complex tables kept as HTML no longer carry event handlers (`onerror`, `onclick`, ...), `javascript:` or non-image `data:` URLs, `<svg>`/`<form>` wrappers, or `<embed>`/`<meta>`/`<link>`/`<input>` tags. Image alt text is escaped too.
- Word, PowerPoint, PDF, and HTML: document text that looks like an HTML tag (for example `<script>` typed into a slide) is written as `\<script>`, so Markdown viewers show it as text instead of running it.
- Text files: tags outside top-level fenced code are escaped the same way, with a warning. Files without tag-like text are still kept exactly.
- PDF: monospace code blocks use a fence longer than any backtick run inside them, so code cannot close its own block.

## 0.1.0-beta.4 — Stress-tested parsing

Tested against 2,443 public and synthetic files (pdf.js and Apache POI test corpora, py-pdf samples, JSONTestSuite, csv-spectrum, Wikipedia pages, and generated edge cases). Files that used to fail as a whole now keep their text and say what was left out.

- PDF images that are too large, JPEG 2000 encoded, or undecodable are left out with a warning per image; the PDF's text is still converted instead of the whole file failing.
- Cap each conversion worker at 2 GiB of committed memory on Windows; a file that needs more fails with a clear memory message.
- Check an Excel workbook's real cell count against `max_cells` before openpyxl loads it, so oversized workbooks fail in seconds.
- Remove NUL characters from the output with a warning instead of failing the file.
- Word: keep simple-field results (`w:fldSimple`) and ruby base text, and warn when headers, footers, or comments hold text that is not converted.
- Malformed CSV (for example an unclosed quote) is kept as raw text with a warning instead of failing.
- JSON nested too deeply to validate is kept as raw text with a warning instead of failing with `RecursionError`.
- Text that is not UTF-8 and cannot be guessed is read as Latin-1 with a warning; binary data reports "Source looks like binary data, not text" instead of a raw decode error.
- An Excel sheet whose few cells span a huge range (for example A1 and XFD1048576) is listed cell by cell instead of being rejected by `max_cells`.
- Warn when PDF text contains `(cid:N)` glyphs that have no Unicode mapping in their font.
- Warn when a text file has an unclosed ``` or ~~~ line, which makes Markdown viewers show the rest as code; the text itself is still kept exactly.
- HTML: honour a `<meta charset>` declaration (Latin-1 and ASCII labels read as windows-1252, as browsers do) instead of guessing the encoding.
- PDF images that Pillow cannot save directly (CMYK, low bit depth) are rendered to RGB through PDFium instead of failing the file.
- JPEG 2000 images in PDFs are skipped before anything decodes them, which avoids a native PDFium abort on malformed JPX data.
- When pdfplumber cannot parse a PDF that PDFium can open (for example a page without a MediaBox), its plain text is extracted with a warning instead of failing.

## 0.1.0-beta.3 — Quest Log window

- Redesign the window as a quest log: a header with live counters (files, converted, warnings, saved), a format list with an icon per document type, a compact drop strip, and a queue where each file shows its own progress bar.
- Show each file's result as soon as it finishes instead of after the whole batch; `BatchConverter.convert` takes an optional `on_outcome` callback.
- Split the preview into Markdown, Warnings, and Details tabs; the warning chip opens the Warnings tab instead of a dialog.
- Reject UTF-16 Office relationship parts that declare a DTD, like every other Office XML part.
- Escape `<` and `&` inside PowerPoint superscripts and subscripts.
- Remove unused code, imports, colours, and style rules.

## 0.1.0-beta.2 — Trusted builds

- Build releases with GitHub Actions from the tagged source: install pinned dependencies, run the tests, build, smoke-test the packaged app, attach a signed build-provenance attestation, and create a draft release. The workflow fails if the tag and app version differ.
- Add Windows file properties to the executable (product name, version, author, MIT copyright).
- Smoke test generates one fixture per format when no sample folder is given.
- README: Privacy and trust section (no network use, file handling, verifying downloads with SHA256 and gh attestation verify).
- Version follows Semantic Versioning; this release is 0.1.0-beta.2 and the zip name carries the full version.

## 0.1.0-beta — First portable release

- Ship a portable Windows build (PyInstaller folder in a zip, about 85 MB) with a SHA256 checksum; no Python needed.
- Packaged app runs its parser worker through the executable (`--conversion-worker`) and finds bundled fonts and logo; `--self-test` checks the window builds.
- Slim dependencies: PySide6-Essentials instead of full PySide6, no pandas-based markitdown `[xlsx]` extra; drop unused Qt translations, software OpenGL, network plugins, and Pillow AVIF from the build.
- Show the version (0.1.0) in the window title; add `tools/build_release.py` and `tools/smoke_release.py`.

## Unreleased — Stress-test fixes

- Keep word spaces in tightly set PDFs (LaTeX papers) by measuring word gaps relative to font size, including table cells.
- Keep superscripts and subscripts in DOCX, PPTX, and HTML as `<sup>` / `<sub>`.
- Read three- and four-column PDF pages in order, and re-order sideways or upside-down page text with a warning.
- Read UTF-16/32 files with a byte-order mark; the GUI also detects legacy encodings (cp1252, Shift-JIS, and others) and warns. The API stays strict unless `encoding="auto"`.
- Skip hidden worksheets, rows, columns, slides, Word text, and HTML elements by default, with a warning; `include_hidden=True` keeps them.
- Warn on empty text sources and invalid JSON.

## Unreleased — PDF reading order

- Detect two text columns per PDF page from word geometry (`pdf_columns="auto"`, now the default); full-width bands such as titles and abstracts stay whole. `pdf_columns=1` or `2` still forces the layout.
- Rebuild paragraphs from wrapped PDF lines, drop footer page numbers, mark bold or larger lines as Markdown headings, and fence monospace lines as code.
- Use `<!-- Page N -->` page markers in the readable GUI profile so pages do not appear as headings; the API keeps `## Page N`.
- Add five PDF layout regressions, including single-column text with an accidental gap and a full-width line that breaks at the gutter.

## Unreleased — Repository cleanup

- Rewrite the README as a short, task-focused guide and fix the clone URL.
- Remove unused legacy modules (`txt_converter`, `markitdown_converter`, `markdown_builder`) and their tests, the superseded `design-system/` notes, `assets/.gitkeep`, and `tools/evaluate_quality.py` (its memory probe now lives in `tools/evaluate_q5.py`).
- Split long functions in the DOCX preprocessor and GUI window into named steps; share one preview reset in the GUI.
- Ignore virtual environments, caches, local converter output, and editor/agent folders so only project files are committed.

## Unreleased — Pixel GUI refresh

- Restyle the desktop app with square bevelled pixel buttons that visibly press, hard-shadow cards with corner rivets, square scrollbars, segmented progress, and parchment pixel tooltips.
- Replace the header badge with Add → Convert → Save workflow steps that follow the batch state.
- Colour file statuses, confirm Copy on the button, and show short pop-up confirmations after conversion and saving.
- Colour headings, lists, tables, emphasis, and math in the read-only Markdown preview; long embedded image lines stay dim and are not parsed.
- Wrap the preview to the panel width and shorten embedded Base64 image data on screen only, so there is no long sideways scroll; Copy and Save keep the full file.
- Add a warnings chip that explains "Converted with warnings" (notes worth a check, not errors) and hide Word style-name notices that do not change the output.
- Add a subtle checker background and hard button shadows that collapse while pressed; colour whole list items with their labels highlighted.
- Bundle the VT323 pixel font (SIL OFL 1.1, from google/fonts) for body text, lists, tooltips and the Markdown preview; Press Start 2P stays for titles and buttons.
- Add six GUI regressions; the suite passes 264 tests.

## Unreleased — Q6-C DOCX P1 fidelity (2026-11-22)

- Map Word structure to Markdown headings when built-in Heading styles are absent: outline levels, Title, bold numeric labels (`2.1.` becomes a level-3 heading), and short bold uppercase section names.
- Keep whitespace-only formatted runs so adjacent words such as `Contoh Gambar` stay separated.
- Honor direct `w:b w:val="0"` over bold character styles such as Strong.
- Replace empty or noise image alt text with the nearest caption (caption style, SEQ field, or label-number pattern).
- Add five DOCX regressions, including two-column reading order and byte-identical full-resolution image round-trip; the suite passes 258 tests and the Q5 corpus gate still passes.

## Unreleased — Q6-C DOCX P0 fidelity (2026-11-22)

- Convert Word OMML equations to inline `$...$` or display `$$...$$` LaTeX, filling OMML default properties the bundled converter requires; unconvertible equations keep their plain text with a warning.
- Use the first row of simple Word tables as the Markdown header instead of an empty generated header row.
- Compute list labels from `numbering.xml` in document order, including custom level text, letter/roman formats, start overrides, style-linked numbering, and nested bullets.
- Add six DOCX regressions; the suite passes 253 tests and the Q5 corpus gate still passes 42 fresh-process runs.

## Unreleased — Q6 P2–P4 complete (2026-11-20)

- Map extracted PDF raster images to source table cells with generic page-space bounding boxes; preserve unmatched images in the appendix with a warning.
- Remove empty PDF page headings created when table continuations merge into an earlier logical table.
- Keep prior PDF structured-value and cross-page table repairs intact without document-specific filenames or content rules.
- Pass 247 automated tests plus 42 fresh-process corpus runs and 303/303 checks across ten formats and four stress cases.
- Record the Q6 go decision, benchmark evidence, remaining limits, and Q7 installer handoff.

## Unreleased — Q6 PDF P1 user-facing output profile (2026-11-19)

- Make GUI PDF conversion embed source image objects instead of full-page screenshots.
- Omit diagnostic geometry appendices from GUI exports while retaining readable tables and Base64 image data.
- Keep the API fidelity profile unchanged; callers can still request rendered pages and embedded source metadata.

## Unreleased — Q6 PDF P0 quality fixes (2026-11-19)

- Repair structured values split by visual line wrapping inside PDF table cells, including numeric fragments and punctuation-delimited JSON fields.
- Join compatible table segments that continue across adjacent PDF pages while keeping repeated-header tables separate.
- Preserve original extracted rows in embedded geometry metadata whenever a repair changes visible cell text.
- Add regressions for token repair, cross-page row continuation, repeated headers, and existing merged/multiline table behavior.

## Unreleased — Q6-B shared output policy and all-format audit (2026-11-17)

- Add a router-level output contract for source identity, format identity, UTF-8 safety, NUL rejection, unresolved-placeholder rejection, warning canonicalization, and final output limits.
- Add explicit structured-metadata boundaries for XLSX cell records, PDF table geometry, and PPTX source structure while preserving fidelity-first Markdown by default.
- Add `metadata_mode="omit"` for consumers that want readable content without diagnostic source appendices.
- Add twenty Q6-B regression cases, including a direct gate for TXT, CSV, JSON, XML, HTML, HTM, DOCX, PPTX, XLSX, and PDF.
- Validation: **242 tests pass**; the unchanged source-authored corpus passes **101/101 checks** across ten formats and four stress cases. See `docs/Q6_CHECKPOINT_2.md`.

## Unreleased — Q6 drag-and-drop P0 fixed (2026-11-17)

- Detect the extension of files dropped from local URL payloads instead of applying the initial TXT Browse filter.
- Accept drag-enter and drag-move only when at least one existing local file uses a supported extension; decode Windows file URLs through Qt.
- Keep same-extension batch policy, reject mixed supported formats atomically, skip unsupported files with feedback, and preserve the existing Browse filter workflow.
- Clarify the GUI helper text: the selector filters Browse while drag-and-drop detects the file type automatically.
- Follow up on the supplied Windows recording: make the complete Add documents card—including its labels, selector, and button—the sole document drop target.
- Add seventeen Q6 GUI cases covering all ten extensions, uppercase names, spaces, Unicode, multiple files, unsupported payloads, mixed formats, visual drag state, Add documents child routing, and Browse regression.
- Validation: 29 focused GUI tests and the complete **222-test** suite pass. Native Explorer automation could not run because the Windows UI helper failed to initialize; a manual recheck is documented.

## Unreleased — Q5 reliability and evaluation complete (2026-11-11)

- Run built-in batch conversions in disposable parser processes with active cancellation, a configurable 120-second per-file deadline, private scratch cleanup and independent failure outcomes.
- Block Python socket networking in workers and avoid exposing parser exception contents in user-facing diagnostics.
- Load parsers on demand so text conversion does not require Office/PDF dependencies.
- Read Excel formula caches in one pass instead of repeatedly reparsing worksheet XML. The 5,000-formula fixture previously timed out at 120 seconds; the new three-run median is 0.503206 seconds on the recorded machine.
- Add source-authored semantic goldens for ten extensions, four bounded stress cases and a benchmark runner that fails on broken gates.
- Add 55 regression cases, including actual worker results, cancellation, crashes, missing dependencies, empty/malformed documents and GUI heartbeat checks. Full suite: 205 passed in 40.50s.
- Record 42 passing evaluation runs with timing/memory methodology; update README and roadmap for stabilization before packaging. No new dependency or model is added.

## Unreleased — Q4 contextual media complete (2026-11-11)

- Preserve Word/PPTX image occurrences beside their source text and captions; place Excel media by worksheet/drawing anchor and PDF visuals by page.
- Read Excel images from original archive bytes and exclude unselected worksheets' assets.
- Deduplicate repeated Markdown payloads with reference definitions; retain optional appendix placement and explicit fallback warnings.
- Extend portable ZIP export to image reference definitions and HTML image sources while preserving code examples.
- Verify PDF native JPEG byte preservation, package overwrite failure behavior and malformed Base64 rejection.
- Add sixteen Q4 acceptance cases; full suite: 150 passed. Update README and Q4 acceptance report; Q5 remains WIP.

## Unreleased — Q3 format acceptance complete (2026-11-11)

- Add page-aware PDF text, explicit two-column reading, merged-table HTML and source geometry; respect nonzero page origins.
- Preserve Word merged/nested tables, nested numbering, and two-way footnote anchors; expose parser warnings.
- Preserve PowerPoint connector IDs and chart/diagram source data alongside readable output.
- Retain XLSX numeric XML literals before float coercion and use them in numeric table cells.
- Preserve complex HTML table spans and nested code; add explicit TXT prose mode with a warning.
- Add fifteen source-backed acceptance cases. Full suite: 134 passed.
- Update README and Q3 acceptance report. Q4 and Q5 remain WIP.

## Unreleased — Q2–Q5 implementation checkpoints

- Add conversion policies, result warnings, resource budgets and atomic Markdown export.
- Preserve TXT whitespace; fence JSON/XML; retain original CSV and multiline cells; preserve XLSX string values, formulas, cache metadata, merges and worksheet selection.
- Preserve HTML preformatted text, embed allowed local images, and report unresolved assets/links.
- Add OOXML media provenance, PDF pages/images/text modes, and optional deduplicated Markdown/assets ZIP export.
- Add cooperative batch cancellation and bounded GUI preview with complete clipboard/export content.
- Add fault-injection, fidelity, privacy, resource, media and GUI regression tests; 119 tests pass.
- Add isolated ten-format timing/memory corpus and document remaining complex-format acceptance work.
- Repair README navigation with explicit anchors and correct links to installation, requirements and tests.

## Unreleased — Conversion quality audit

- Preserve converter output exactly in the embedded-media decorator, including trailing spaces, tabs, and blank lines. Add only the separator needed before the media appendix.
- Add 12 regression cases with and without embedded images; verify the complete decoded DOCX image bytes.
- Record architecture, reproducible fidelity findings, prioritized risks, quality metrics, and checkpoints Q1–Q6 in `docs/CONVERSION_QUALITY_AUDIT.md`.
- Add synthetic fidelity probes in `tools/audit_conversion_quality.py`.
- Update README status and limitations. Q1 is complete; Q2 is WIP. Release packaging follows quality hardening.
- Validation: 80 tests passed before the change; 92 passed afterwards. Upstream whitespace normalization and the documented XLSX/CSV issues remain unresolved.
