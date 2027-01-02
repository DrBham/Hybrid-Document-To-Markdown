# Contributing

Bug reports, ideas, and code are welcome. You do not need to write code to help: a file that converts badly is a useful report.

## Report a problem or suggest something

1. Search the [open issues](https://github.com/DrBham/Hybrid-Document-To-Markdown/issues) first.
2. Open a [new issue](https://github.com/DrBham/Hybrid-Document-To-Markdown/issues/new/choose) and choose the form that fits.

Issues are public. Never attach a private document. Make a small file with invented text that shows the same problem.

Report security holes privately, as [SECURITY.md](SECURITY.md) describes.

## Change the code

For anything larger than a small fix, open an issue first, so that we agree on the change before you spend time on it.

1. Fork the repository and create a branch.
2. Set up the project as in [Run from source](README.md#-run-from-source). You need Windows 10 or 11 and Python 3.13.
3. Make the change, with a test that fails without it.
4. Run all tests:

   ```powershell
   python -m pytest -q
   ```

5. Open a pull request against `main`. GitHub runs the same tests on it.

## Where to find what

A file goes through these steps: `core/router.py` checks it and chooses a reader, the reader in `converters/` writes the Markdown, `embedded_media/` puts the pictures in, and `core/output_checks.py` checks the result. In the app this happens in a separate process (`services/process_converter.py` starts it, `services/conversion_worker.py` runs in it).

| In `src/document_converter/` | What it holds |
|---|---|
| `core/` | File checks, choice of the reader, options, and the rules for safe Markdown (`markdown_escaping.py`) |
| `converters/` | The readers, see below |
| `embedded_media/` | Finds pictures, removes hidden data from them, and puts them in their place |
| `services/` | Batches, the separate process, memory limits, saving, and the update |
| `gui/` | The window; start at `main_window.py` |

| Format | Files in `converters/` |
|---|---|
| `.docx`, `.docm` | `office_converter.py`, `docx_structure.py`, the other files that start with `docx_`, and `omml_to_latex.py` (equations) |
| `.doc` | `legacy_word.py`, `doc_format.py`, and `rtf_reader.py` (many `.doc` files hold RTF) |
| `.xlsx`, `.xlsm` | `worksheets.py`, `cell_format.py` |
| `.xls` | `legacy_excel.py`, `xls_records.py`, `xls_encryption.py`, `excel_formulas.py` |
| `.pptx` and its relatives | `pptx_reader.py` |
| `.ppt`, `.pps` | `legacy_powerpoint.py` |
| Charts and diagrams in Office files | `office_charts.py` |
| Text inside Windows drawings (EMF) | `drawing_text.py` |
| `.pdf` | `pdf_converter.py`, and the other files that start with `pdf_`; `pdf_tags.py` reads the structure that Office saves in a PDF |
| Scans and pictures | `picture_converter.py`, `ocr.py`, `pdf_scans.py` |
| Web pages | `html_converter.py` |
| `.eml`, `.msg` | `mail_reader.py`, `outlook_reader.py` |
| `.txt`, `.csv` | `text_data_converter.py`, `plain_text.py` |
| Files inside files | `embedded_files.py`, `pdf_attachments.py` |

The tests are in `tests/`, and most are named after the module or the kind of content that they check.

## Use the converter from Python

```python
from pathlib import Path

from document_converter.core.router import ConverterRouter
from document_converter.services.markdown_exporter import MarkdownExporter

result = ConverterRouter().convert(Path("report.docx"))
MarkdownExporter().export(result.markdown, Path("report.md"), overwrite=False)
```

`ConverterRouter(options=ConversionOptions(...))` changes how files are read; `core/options.py` explains every option. `BatchConverter().convert(paths)` takes several files and converts them outside your own process.

## Measure, pin, and build

The benchmark converts generated files in fresh processes and ends with an error if a check fails:

```powershell
python tools/run_benchmark.py --repeat 3 --output benchmark-result.json
```

`requirements.in` lists the direct dependencies. `requirements.txt` pins all versions with the hashes of their files, so that pip refuses a changed package. After a version changed, write the new hashes:

```powershell
python tools/pin_hashes.py
```

Build the portable program, and test it:

```powershell
python -m pip install -r requirements-build.txt
python tools/build_release.py
python tools/smoke_release.py (Get-Item release/*.zip).FullName
```

The app folder is then in `dist/`, and the zip with its `.sha256` file in `release/`. The smoke test opens the window off screen and converts one sample of every format.

Published releases are built by GitHub Actions. Versions follow [Semantic Versioning](https://semver.org/). To release, set `__version__` in `src/document_converter/__init__.py`, write the text of the release page in `.github/release-notes.md`, commit, and push a tag with the same version. The workflow refuses a tag that differs, and creates a draft release to review and publish.

```powershell
git tag v<version>
git push origin v<version>
```

## What a change must respect

- Documents stay on the computer. The app connects to the internet only when the user presses **Update**.
- Text from a document is untrusted. It must not become active HTML, a script, or a file path.
- Nothing is dropped silently. What cannot be converted gets a note in the result.
- The app reads only the file types that many people use at work. Open an issue before you add one.
- Old computers count: keep the download small, and the use of memory and processor low. Discuss a new dependency in an issue first.
- Test files must be your own or free to share, without personal data.

Text for the user of the app, comments, and commit messages are in English.

## License

Your contribution is released under the [MIT License](LICENSE) of this project.
