"""Takes the pictures out of documents and puts them into the Markdown."""

from .converter import EmbeddedMediaDocumentConverter, encode_image_data_uri
from .extractor import DocumentImageExtractor, ExtractedImage

__all__ = [
    "DocumentImageExtractor",
    "EmbeddedMediaDocumentConverter",
    "ExtractedImage",
    "encode_image_data_uri",
]
