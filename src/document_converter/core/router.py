"""Chooses the reader for a file by its real format, and checks the file before and the result after it."""
import re
from dataclasses import replace
from pathlib import Path
from shutil import copyfile
from tempfile import TemporaryDirectory

from . import progress
from .base_converter import BaseConverter
from .models import TOO_LARGE_MESSAGE, ConversionResult, UnsupportedSource
from .validator import SUPPORTED_FORMATS, validate_file
from .options import ConversionOptions
from .output_checks import finalize_result
from .markdown_escaping import replace_tokens

TEXT_FORMATS = frozenset({".txt", ".csv", ".tsv", ".json", ".html", ".htm", ".xhtml"})
PICTURE_FORMATS = frozenset({".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp", ".gif"})


def _find_rewriter(kind):
    """The function that rewrites an old or unusual format as a web page or workbook; None when a parser reads it as is.

    rewrite(source, folder, options) returns the path of the file that it wrote in ``folder``, notes for the user,
    and optionally finished Markdown: a dict or EmbeddedFiles with the Markdown for each token that stands in the page.
    """
    if kind == ".epub":
        from ..converters.epub_reader import epub_to_html as rewrite
    elif kind == ".doc":
        from ..converters.legacy_word import doc_to_html as rewrite
    elif kind in {".ppt", ".pps"}:
        from ..converters.legacy_powerpoint import ppt_to_html as rewrite
    elif kind == ".xls":
        from ..converters.legacy_excel import workbook_to_xlsx as rewrite
    elif kind == ".rtf":
        from ..converters.rtf_reader import rtf_to_html as rewrite
    elif kind in {".eml", ".msg", ".mht", ".mhtml"}:
        from ..converters.mail_reader import mail_to_html as rewrite
    else:
        rewrite = None
    return rewrite


def _check_pdf(source, options, password, folder):
    """Returns (the PDF to parse, notes for the user).

    That is the file itself, or an unlocked copy in ``folder`` when the user gave the password. A note tells when the
    PDF shows its content only in Acrobat.
    """
    import pypdfium2
    from ..converters.office_package import WRONG_PASSWORD_MESSAGE
    try:
        document = pypdfium2.PdfDocument(str(source), password=password)
    except pypdfium2.PdfiumError as exc:
        is_locked = "password" in str(exc).lower()
        if is_locked and password:
            message = WRONG_PASSWORD_MESSAGE
        elif is_locked:
            message = "This PDF is password-protected. Save a copy without the password and convert again."
        else:
            message = ("This PDF is damaged or incomplete. Try a fresh copy, or open it in a PDF reader and print it "
                       "to a new PDF.")
        raise UnsupportedSource(message) from exc
    try:
        if len(document) > options.max_pdf_pages:
            raise UnsupportedSource(
                f"This PDF has more than {options.max_pdf_pages} pages. Split it into smaller files.")
        if password:
            source = folder / "unlocked.pdf"
            document.save(str(source), flags=pypdfium2.raw.FPDF_REMOVE_SECURITY)
        needs_acrobat = document.get_formtype() == pypdfium2.raw.FORMTYPE_XFA_FULL
        return source, [_XFA_WARNING] if needs_acrobat else []
    finally:
        document.close()


_XFA_WARNING = ("This form draws its pages only in Adobe Acrobat (XFA), so its fields and text are missing here. "
        "Open it there, print it to a new PDF, and convert that.")


def _find_parser(kind):
    """The class that parses this format."""
    if kind in {".txt", ".csv", ".tsv", ".json", ".xml", ".xlsx"}:
        from ..converters.text_data_converter import TextDataConverter as parser
    elif kind in {".html", ".htm", ".xhtml"}:
        from ..converters.html_converter import HtmlConverter as parser
    elif kind == ".pdf":
        from ..converters.pdf_converter import PdfConverter as parser
    elif kind in PICTURE_FORMATS:
        from ..converters.picture_converter import PictureConverter as parser
    else:
        from ..converters.office_converter import OfficeConverter as parser
    return parser


def preload_parser(kind):
    """Import the parser of this format before the first file comes."""
    try:
        if _find_rewriter(kind) is None:
            _find_parser(kind)
    except ImportError:
        pass  # the conversion itself reports it


class _FileConverter:
    """Converts files with one extension. It imports only the parser that the file needs."""

    def __init__(self, extension, options, password=None):
        self.extension, self.options, self.password = extension, options, password

    def convert(self, path):
        if self.extension in TEXT_FORMATS:
            return self._parse(path, self.extension, self.options)
        # A parser that failed may still hold a file in the folder.
        with TemporaryDirectory(prefix="hybrid-source-", ignore_cleanup_errors=True) as folder:
            result, notes = self._convert_by_content(path, Path(folder))
        return replace(result, source_path=path, source_format=self.extension[1:],
                       warnings=(*notes, *result.warnings))

    def _convert_by_content(self, path, folder):
        """Convert the file as what it really is, whatever its extension says; returns (result, notes for the user)."""
        from ..converters.office_package import (
            ENCRYPTED_FORMAT, REPAIRED_WARNING, ZIP_BASED_EXTENSIONS, check_archive, detect_real_format,
        )
        kind, source, notes = detect_real_format(path, self.extension), path, []
        if kind == ENCRYPTED_FORMAT:
            from ..converters.office_crypto import decrypt_package
            source, notes = decrypt_package(path, folder, self.password)
            kind = detect_real_format(source, self.extension)
        if kind != self.extension:
            source = Path(copyfile(source, folder / ("source" + kind)))
            notes += [f"This {self.extension} file holds {kind} content and was read as {kind}."]
        if kind in ZIP_BASED_EXTENSIONS:
            check_archive(source, self.options)
        elif kind == ".pdf":
            source, pdf_notes = _check_pdf(source, self.options, self.password, folder)
            notes += pdf_notes
        try:
            return self._rewrite_and_parse(kind, source, folder), notes
        except Exception as exc:
            return self._convert_repaired_copy(kind, source, folder, exc), [*notes, REPAIRED_WARNING]

    def _convert_repaired_copy(self, kind, source, folder, error):
        """Mend a damaged package and convert it again; raises what the user should read when that is not possible."""
        from ..converters.office_package import (
            DAMAGED_MESSAGE, PASSWORD_NEEDED_MESSAGE, ZIP_BASED_EXTENSIONS, repair_package,
        )
        is_refused = isinstance(error, UnsupportedSource) and str(error) != DAMAGED_MESSAGE
        if isinstance(error, MemoryError) or is_refused:
            raise error
        copy = repair_package(source, folder) if kind in ZIP_BASED_EXTENSIONS else None
        if copy is None:
            raise error
        try:
            result = self._rewrite_and_parse(kind, copy, folder)
        except MemoryError:
            raise
        except UnsupportedSource as refusal:  # what the mended copy lacks was lost with the damage
            if str(refusal) in {PASSWORD_NEEDED_MESSAGE, TOO_LARGE_MESSAGE}:
                raise refusal from error
            raise UnsupportedSource(DAMAGED_MESSAGE) from error
        except Exception:
            raise UnsupportedSource(DAMAGED_MESSAGE) from error
        is_workbook = kind.startswith(".xl")
        content = re.sub("^## .*", "", result.markdown, flags=re.M) if is_workbook else result.markdown
        if not content.strip():  # nothing but the names of the sheets
            raise UnsupportedSource(DAMAGED_MESSAGE) from error
        return result

    def _rewrite_and_parse(self, kind, source, folder):
        """Rewrite the file if its format needs it, parse it, and put finished Markdown in its place."""
        from ..converters.office_package import ZIP_BASED_EXTENSIONS, normalize_package
        rewrite, notes, markdown_by_token, options = _find_rewriter(kind), (), {}, self.options
        if rewrite is not None:
            password_argument = (self.password,) if kind in {".doc", ".ppt", ".pps", ".xls"} else ()
            source, notes, *finished = rewrite(source, folder, options, *password_argument)
            markdown_by_token = finished[0] if finished else {}
            options = replace(options, encoding="utf-8-sig")  # of the page that was just written
        elif kind in ZIP_BASED_EXTENSIONS:
            source = normalize_package(source, folder)
        result = self._parse(source, source.suffix.lower(), options)
        return replace(result, markdown=replace_tokens(result.markdown, markdown_by_token),
                       warnings=(*notes, *result.warnings))

    @staticmethod
    def _parse(path, extension, options):
        parser = _find_parser(extension)(options)
        if extension in TEXT_FORMATS or extension == ".xml":
            return parser.convert(path)
        from ..embedded_media.converter import EmbeddedMediaDocumentConverter
        return EmbeddedMediaDocumentConverter(parser, options=options).convert(path)


class ConverterRouter:
    """Route documents to their registered converters."""

    def __init__(
        self,
        converters: dict[str, BaseConverter] | None = None,
        *, options: ConversionOptions | None = None, password: str | None = None,
    ):
        self.options = options or ConversionOptions()
        if converters is None:
            converters = {
                extension: _FileConverter(extension, self.options, password)
                for extension in SUPPORTED_FORMATS
            }

        self.converters = converters

    def convert(self, file_path: Path) -> ConversionResult:
        validate_file(file_path)

        extension = file_path.suffix.lower()
        if extension not in self.converters:
            raise ValueError(
                f"No converter registered for: {extension}"
            )

        converter = self.converters[extension]
        progress.start_document()

        result = converter.convert(file_path)
        return finalize_result(
            file_path,
            result,
            max_output_bytes=self.options.max_output_bytes,
        )
