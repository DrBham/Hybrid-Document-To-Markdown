from dataclasses import replace
from pathlib import Path
from tempfile import TemporaryDirectory

from .base_converter import BaseConverter
from .models import ConversionResult, UnsupportedSource
from .validator import SUPPORTED_FORMATS, validate_file
from .options import ConversionOptions
from .output_contract import finalize_result

OPEN_DOCUMENTS = frozenset({".odt", ".ods", ".odp"})
PACKAGES = SUPPORTED_FORMATS - {".txt", ".csv", ".tsv", ".json", ".xml", ".html", ".htm", ".xhtml", ".pdf"}


class _LazyConverter:
    """Import only the parser needed by this file, especially in short-lived workers."""

    def __init__(self, extension, options):
        self.extension, self.options = extension, options
        self.engine = None

    def convert(self, path):
        if self.extension not in PACKAGES:
            return self._parse(path, self.extension)
        with TemporaryDirectory(prefix="hybrid-package-") as folder:
            if self.extension == ".epub" or self.extension in OPEN_DOCUMENTS:
                from ..converters.open_documents import epub_to_html, odf_to_html
                build = epub_to_html if self.extension == ".epub" else odf_to_html
                plain, notes = build(path, Path(folder), self.options)
                self.options = replace(self.options, encoding="utf-8-sig")  # the page we just wrote
            else:
                from ..converters.office_package import plain_package
                plain, notes = plain_package(path, Path(folder)), []
            if plain == path:
                return self._parse(path, self.extension)
            result = self._parse(plain, plain.suffix)
        return replace(result, source_path=path, source_format=path.suffix[1:], warnings=(*notes, *result.warnings))

    def _parse(self, path, extension):
        if self.engine is None:
            options = self.options
            if extension in {".txt", ".csv", ".tsv", ".json", ".xml"}:
                from ..converters.faithful_converter import FaithfulConverter
                self.engine = FaithfulConverter(options)
            elif extension in {".html", ".htm", ".xhtml"}:
                from ..converters.local_html_converter import LocalHtmlConverter
                self.engine = LocalHtmlConverter(options)
            else:
                from ..embedded_media.converter import EmbeddedMediaDocumentConverter
                if extension == ".xlsx":
                    from ..converters.faithful_converter import FaithfulConverter
                    base = FaithfulConverter(options)
                elif extension == ".pdf":
                    from ..converters.layout_pdf import LayoutPdfConverter
                    base = LayoutPdfConverter(options)
                else:
                    from ..converters.semantic_office import SemanticOfficeConverter
                    base = SemanticOfficeConverter(options)
                self.engine = EmbeddedMediaDocumentConverter(base, options=options)
        return self.engine.convert(path)


class ConverterRouter:
    """Route documents to their registered converters."""

    def __init__(
        self,
        converters: dict[str, BaseConverter] | None = None,
        *, options: ConversionOptions | None = None,
    ):
        self.options = options or ConversionOptions()
        self._default_converters = converters is None
        if converters is None:
            converters = {
                extension: _LazyConverter(extension, self.options)
                for extension in SUPPORTED_FORMATS
            }

        self.converters = converters

    def convert(self, file_path: Path) -> ConversionResult:
        validate_file(file_path)

        extension = file_path.suffix.lower()
        if self._default_converters and extension == ".pdf":
            import pypdfium2
            try:
                document = pypdfium2.PdfDocument(str(file_path))
            except pypdfium2.PdfiumError as exc:
                raise UnsupportedSource(
                    "This PDF is password-protected. Save a copy without the password and convert again."
                    if "password" in str(exc).lower() else
                    "This PDF is damaged or incomplete. Try a fresh copy, or open it in a PDF reader and print it to a new PDF."
                ) from exc
            try:
                if len(document) > self.options.max_pdf_pages:
                    raise UnsupportedSource(f"This PDF has more than {self.options.max_pdf_pages} pages. Split it into smaller files.")
            finally:
                document.close()
        if self._default_converters and extension in PACKAGES:
            from ..converters.office_package import check_archive
            check_archive(file_path, self.options)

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
