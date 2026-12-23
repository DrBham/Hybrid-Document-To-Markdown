"""Opaque markers keep source positions independent of Markdown rendering."""
from uuid import uuid4

from ..core.models import InlineImage
from ..core.serialization import without_path


class ImageCollector:
    def __init__(self):
        self.images, self._data = [], {}

    def add(self, data, mime_type, label, *, html=False):
        token = "HYBRIDIMAGE" + uuid4().hex.upper()
        self.images.append(InlineImage(token, self._data.setdefault(data, data), mime_type, without_path(label), html))
        return token
