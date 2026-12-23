from dataclasses import replace
from pathlib import Path
from shutil import copyfile
from tempfile import TemporaryDirectory

from .base_converter import BaseConverter
from .models import ConversionResult, UnsupportedSource
from .validator import SUPPORTED_FORMATS, validate_file
from .options import ConversionOptions
from .output_contract import finalize_result

PLAIN = frozenset({".txt", ".csv", ".tsv", ".json", ".html", ".htm", ".xhtml"})
PICTURES = frozenset({".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp", ".gif"})


def _reader(kind):
    """The function that rewrites this format as a page, workbook or PDF the parsers below read; None if they read it as it is.

    read(source, folder, options) returns the path it wrote in ``folder``, notes for the user, and
    optionally {token: Markdown} for finished Markdown whose token stands in the page.
    """
    if kind == ".epub":
        from ..converters.open_documents import epub_to_html as read
    elif kind in {".odt", ".ods", ".odp"}:
        from ..converters.open_documents import odf_to_html as read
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
    elif kind in PICTURES:
        raise UnsupportedSource("This file is a picture, and this version does not read the text in pictures.")
    else:
        read = None
    return read


def _check_pdf(source, options):
    import pypdfium2
    try:
        document = pypdfium2.PdfDocument(str(source))
    except pypdfium2.PdfiumError as exc:
        raise UnsupportedSource(
            "This PDF is password-protected. Save a copy without the password and convert again."
            if "password" in str(exc).lower() else
            "This PDF is damaged or incomplete. Try a fresh copy, or open it in a PDF reader and print it to a new PDF."
        ) from exc
    try:
        if len(document) > options.max_pdf_pages:
            raise UnsupportedSource(f"This PDF has more than {options.max_pdf_pages} pages. Split it into smaller files.")
    finally:
        document.close()


def _parser(kind):
    """The class that parses this format."""
    if kind in {".txt", ".csv", ".tsv", ".json", ".xml", ".xlsx"}:
        from ..converters.faithful_converter import FaithfulConverter as parser
    elif kind in {".html", ".htm", ".xhtml"}:
        from ..converters.local_html_converter import LocalHtmlConverter as parser
    elif kind == ".pdf":
        from ..converters.layout_pdf import LayoutPdfConverter as parser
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

    def __init__(self, extension, options):
        self.extension, self.options = extension, options

    def convert(self, path):
        if self.extension in PLAIN:
            return self._parse(path, self.extension, self.options)
        from ..converters.office_package import ZIPPED, check_archive, plain_package, real_format
        kind, source, notes, parts, options = real_format(path, self.extension), path, [], {}, self.options
        with TemporaryDirectory(prefix="hybrid-source-") as folder:
            if kind != self.extension:
                source = Path(folder) / ("source" + kind)
                copyfile(path, source)
                notes = [f"This {self.extension} file holds {kind} content and was read as {kind}."]
            if kind in ZIPPED:
                check_archive(source, options)
            elif kind == ".pdf":
                _check_pdf(source, options)
            read = _reader(kind)
            if read is not None:
                source, more, *finished = read(source, Path(folder), options)
                notes += more
                parts = finished[0] if finished else {}
                options = replace(options, encoding="utf-8-sig")  # the page we just wrote
            elif kind in ZIPPED:
                source = plain_package(source, Path(folder))
            result = self._parse(source, source.suffix.lower(), options)
        markdown = result.markdown
        for token, text in parts.items():
            markdown = markdown.replace(token, text)
        return replace(result, source_path=path, source_format=self.extension[1:], markdown=markdown,
                       warnings=(*notes, *result.warnings))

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
        *, options: ConversionOptions | None = None,
    ):
        self.options = options or ConversionOptions()
        if converters is None:
            converters = {
                extension: _LazyConverter(extension, self.options)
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
