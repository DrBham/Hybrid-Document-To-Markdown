import re
from dataclasses import replace
from pathlib import Path
from shutil import copyfile
from tempfile import TemporaryDirectory

from .base_converter import BaseConverter
from .models import TOO_LARGE, ConversionResult, UnsupportedSource
from .validator import SUPPORTED_FORMATS, validate_file
from .options import ConversionOptions
from .output_contract import finalize_result
from .serialization import put_back

PLAIN = frozenset({".txt", ".csv", ".tsv", ".json", ".html", ".htm", ".xhtml"})
PICTURES = frozenset({".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp", ".gif"})


def _reader(kind):
    """The function that rewrites this format as a page, workbook or PDF the parsers below read; None if they read it as it is.

    read(source, folder, options) returns the path it wrote in ``folder``, notes for the user, and
    optionally {token: Markdown} or embedded.Objects for finished Markdown whose token stands in the page.
    """
    if kind == ".epub":
        from ..converters.open_documents import epub_to_html as read
    elif kind in {".odt", ".odp"}:
        from ..converters.open_text import odf_to_html as read
    elif kind == ".ods":
        from ..converters.open_sheets import ods_to_xlsx as read
    elif kind in {".doc", ".dot"}:
        from ..converters.legacy_word import doc_to_html as read
    elif kind in {".ppt", ".pps", ".pot"}:
        from ..converters.legacy_powerpoint import ppt_to_html as read
    elif kind in {".xls", ".xlt", ".xlsb"}:
        from ..converters.legacy_excel import workbook_to_xlsx as read
    elif kind == ".rtf":
        from ..converters.rich_text import rtf_to_html as read
    elif kind in {".eml", ".msg", ".mht", ".mhtml"}:
        from ..converters.mail import mail_to_html as read
    elif kind == ".ipynb":
        from ..converters.notebook import notebook_to_html as read
    elif kind == ".fb2":
        from ..converters.fiction_book import fb2_to_html as read
    else:
        read = None
    return read


def _check_pdf(source, options, password, folder):
    """The PDF to parse: the file itself, or an unlocked copy in the private folder when the user gave the password.

    With a note that names the files attached to it.
    """
    import pypdfium2
    try:
        document = pypdfium2.PdfDocument(str(source), password=password)
    except pypdfium2.PdfiumError as exc:
        raise UnsupportedSource(
            "The password was not right. Type it again."
            if password and "password" in str(exc).lower() else
            "This PDF is password-protected. Save a copy without the password and convert again."
            if "password" in str(exc).lower() else
            "This PDF is damaged or incomplete. Try a fresh copy, or open it in a PDF reader and print it to a new PDF."
        ) from exc
    try:
        if len(document) > options.max_pdf_pages:
            raise UnsupportedSource(f"This PDF has more than {options.max_pdf_pages} pages. Split it into smaller files.")
        if password:
            source = folder / "unlocked.pdf"
            document.save(str(source), flags=pypdfium2.raw.FPDF_REMOVE_SECURITY)
        return source, _attached(document)
    finally:
        document.close()


def _attached(document):
    """A note that names the files attached to a PDF, if there are any."""
    names, count = [], document.count_attachments()
    for index in range(min(count, 10)):
        try:
            names.append(re.split(r"[\\/]", document.get_attachment(index).get_name())[-1][:100] or "unnamed")
        except RuntimeError:  # PDFium cannot read its entry
            names.append("unnamed")
    more = f" and {count - 10} more" if count > 10 else ""
    return [f"Files attached to this PDF were not converted: {', '.join(names)}{more}."] if names else []


def _parser(kind):
    """The class that parses this format."""
    if kind in {".txt", ".csv", ".tsv", ".json", ".xml", ".xlsx"}:
        from ..converters.faithful_converter import FaithfulConverter as parser
    elif kind in {".html", ".htm", ".xhtml"}:
        from ..converters.local_html_converter import LocalHtmlConverter as parser
    elif kind == ".pdf":
        from ..converters.layout_pdf import LayoutPdfConverter as parser
    elif kind in PICTURES:
        from ..converters.pictures import PictureConverter as parser
    else:
        from ..converters.semantic_office import SemanticOfficeConverter as parser
    return parser


def load(kind):
    """Import the parser of this format before the first file comes."""
    try:
        if _reader(kind) is None:
            _parser(kind)
    except ImportError:
        pass  # the conversion itself reports it


class _LazyConverter:
    """Import only the parser needed by this file, especially in short-lived workers."""

    def __init__(self, extension, options, password=None):
        self.extension, self.options, self.password = extension, options, password

    def convert(self, path):
        if self.extension in PLAIN:
            return self._parse(path, self.extension, self.options)
        from ..converters.office_package import DAMAGED, LOCKED, REPAIRED, ZIPPED, check_archive, real_format, repaired_package
        kind, source, notes, options = real_format(path, self.extension), path, [], self.options
        with TemporaryDirectory(prefix="hybrid-source-", ignore_cleanup_errors=True) as folder:  # a parser that failed may hold a file
            if kind != self.extension:
                source = Path(folder) / ("source" + kind)
                copyfile(path, source)
                notes = [f"This {self.extension} file holds {kind} content and was read as {kind}."]
            if kind in ZIPPED:
                check_archive(source, options)
            elif kind == ".pdf":
                source, attached = _check_pdf(source, options, self.password, Path(folder))
                notes += attached
            try:
                result = self._read(kind, source, Path(folder), options)
            except Exception as exc:
                if isinstance(exc, MemoryError) or isinstance(exc, UnsupportedSource) and str(exc) != DAMAGED:
                    raise
                copy = repaired_package(source, Path(folder)) if kind in ZIPPED else None
                if copy is None:
                    raise
                try:
                    result = self._read(kind, copy, Path(folder), options)
                except MemoryError:
                    raise
                except UnsupportedSource as refusal:  # what the mended copy lacks was lost with the damage
                    raise refusal if str(refusal) in {LOCKED, TOO_LARGE} else UnsupportedSource(DAMAGED) from exc
                except Exception:
                    raise UnsupportedSource(DAMAGED) from exc
                left = re.sub("^## .*", "", result.markdown, flags=re.M) if kind.startswith(".xl") else result.markdown
                if not left.strip():  # nothing but the names of the sheets
                    raise UnsupportedSource(DAMAGED) from exc
                notes.append(REPAIRED)
        return replace(result, source_path=path, source_format=self.extension[1:], warnings=(*notes, *result.warnings))

    def _read(self, kind, source, folder, options):
        """Rewrite the file if its format needs it, parse it, and put finished parts in their places."""
        from ..converters.office_package import ZIPPED, plain_package
        read, notes, parts = _reader(kind), (), {}
        if read is not None:
            source, notes, *finished = read(source, folder, options)
            parts = finished[0] if finished else {}
            options = replace(options, encoding="utf-8-sig")  # the page we just wrote
        elif kind in ZIPPED:
            source = plain_package(source, folder)
        result = self._parse(source, source.suffix.lower(), options)
        if kind.startswith(".od"):  # the sheets and texts inside an OpenDocument file nest like in Word
            from ..converters.embedded import put_parts
            markdown = put_parts(result.markdown, parts)
        else:
            markdown = put_back(result.markdown, parts)
        return replace(result, markdown=markdown, warnings=(*notes, *result.warnings))

    @staticmethod
    def _parse(path, extension, options):
        parser = _parser(extension)(options)
        if extension in PLAIN or extension == ".xml":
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
                extension: _LazyConverter(extension, self.options, password)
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

        result = converter.convert(file_path)
        return finalize_result(
            file_path,
            result,
            max_output_bytes=self.options.max_output_bytes,
        )
