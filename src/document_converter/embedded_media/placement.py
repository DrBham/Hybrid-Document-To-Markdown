"""Marks the places of pictures in the text, so that the pictures can be put there when the Markdown is finished."""
from uuid import uuid4

from ..core.models import InlineImage
from ..core.markdown_escaping import description_without_path


class ImageCollector:
    """Keeps the pictures of a document while it is read, and gives a token for each one to stand in the text."""

    def __init__(self):
        self.images: list[InlineImage] = []
        self._data: dict[bytes, bytes] = {}  # a picture that is shown many times is kept in memory once

    def add(self, data: bytes, mime_type: str, label: str, *, html: bool = False) -> str:
        token = "HYBRIDIMAGE" + uuid4().hex.upper()
        same_data = self._data.setdefault(data, data)
        self.images.append(InlineImage(token, same_data, mime_type, description_without_path(label), html))
        return token
