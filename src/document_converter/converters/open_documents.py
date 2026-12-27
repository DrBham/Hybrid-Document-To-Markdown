"""Turn EPUB packages into one local HTML page.

The page then goes through LocalHtmlConverter, so sanitizing, tables, images and
escaping behave as they do for any other HTML file.
"""
from html import escape
from io import BytesIO
from pathlib import Path
import posixpath
import re
from urllib.parse import unquote
from zipfile import ZipFile

from bs4 import BeautifulSoup
from lxml import etree

from ..core import progress
from ..core.models import UnsupportedSource
from ..embedded_media.converter import MIME_TYPES
from ..embedded_media.pictures import as_png
from .local_html_converter import PART, picture_link, url_scheme


def _parse(data):
    # lxml keeps entities unresolved, never touches the network, and caps amplification.
    return etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False, collect_ids=False))


def _page(title, blocks, folder, between=""):
    path = folder / "document.html"
    path.write_text(f"<html><head><title>{escape(title)}</title></head><body>{between.join(blocks)}</body></html>",
                    encoding="utf-8")
    return path


class _Media:
    """Copy referenced pictures out of the package under names we choose."""

    def __init__(self, archive, folder):
        self.archive, self.folder, self.saved, self.skipped = archive, folder, {}, 0
        self.names = set(archive.namelist())

    def tag(self, part, alt="", address=""):
        if address:
            return picture_link(alt, address)
        suffix = Path(part).suffix.lower()
        if part in self.names and part not in self.saved and (suffix not in MIME_TYPES or suffix in {".tif", ".tiff"}):
            drawn = as_png(self.archive.read(part))
            if drawn is not None:
                self.saved[part] = f"image{len(self.saved) + 1}.png"
                (self.folder / self.saved[part]).write_bytes(drawn)
        if part not in self.saved and (part not in self.names or suffix not in MIME_TYPES):
            self.skipped += 1
            return escape(f"[Picture not included: {alt or re.split(r'[\\/]', part)[-1]}]")
        if part not in self.saved:
            name = f"image{len(self.saved) + 1}{suffix}"
            (self.folder / name).write_bytes(self.archive.read(part))
            self.saved[part] = name
        return f'<img src="{self.saved[part]}" alt="{escape(alt or "Image")}">'

    def warnings(self):
        return [f"{self.skipped} picture(s) are missing, linked, or in a format Markdown viewers cannot show."] if self.skipped else []


def epub_to_html(source, folder, options):
    with ZipFile(source) as archive:
        names = set(archive.namelist())
        if "META-INF/container.xml" not in names:
            raise UnsupportedSource("This file is not a valid EPUB book.")
        rootfile = _parse(archive.read("META-INF/container.xml")).find(".//{*}rootfile")
        package = _parse(archive.read(rootfile.get("full-path")))
        base = posixpath.dirname(rootfile.get("full-path"))

        def resolve(owner, address):
            return posixpath.normpath(posixpath.join(owner, unquote(re.split("[?#]", address)[0])))

        items = {item.get("id"): item for item in package.iterfind(".//{*}manifest/{*}item")}
        chapters = [resolve(base, items[ref.get("idref")].get("href") or "")
                    for ref in package.iterfind(".//{*}spine/{*}itemref") if ref.get("idref") in items]
        if "META-INF/encryption.xml" in names:
            locked = {unquote(node.get("URI", "")) for node in _parse(archive.read("META-INF/encryption.xml")).iter("{*}CipherReference")}
            if locked & set(chapters):  # font obfuscation alone is harmless
                raise UnsupportedSource("This book is protected by DRM and cannot be converted.")
        media, blocks, warnings = _Media(archive, folder), [], []
        present = [part for part in dict.fromkeys(chapters) if part in names]
        if len(present) < len(set(chapters)):
            warnings.append(f"{len(set(chapters)) - len(present)} chapter(s) listed in the book are missing from the file.")
        for number, part in enumerate(present, 1):
            soup = BeautifulSoup(archive.read(part), "lxml")  # twice as fast on long chapters
            owner = posixpath.dirname(part)
            for node in soup.find_all(["img", "image", "svg:image"]):
                address = node.get("src") or node.get("xlink:href") or node.get("href") or ""
                if url_scheme(address):
                    node.name, node["src"] = "img", address
                    continue
                node.replace_with(BeautifulSoup(media.tag(resolve(owner, address), node.get("alt", "")), "html.parser"))
            for link in soup.find_all("a", href=True):
                if "noteref" in f"{link.get('epub:type')} {link.get('role')}" and link.find_parent("sup") is None and link.find("sup") is None:
                    link.wrap(soup.new_tag("sup"))  # often only the style sheet raises it: 1990 and note 1 would be 19901
                if not url_scheme(link["href"]):
                    link.unwrap()  # chapter files no longer exist in the single output
            body = soup.body or soup
            blocks.append(body.decode_contents())
            progress.report(number, 2 * len(present))  # the other half is writing the Markdown
        title = package.findtext(".//{*}metadata/{*}title") or ""
        authors = [node.text.strip() for node in package.iterfind(".//{*}metadata/{*}creator") if node.text and node.text.strip()]
        if authors:
            blocks.insert(0, f"<p>{escape(', '.join(authors))}</p>")
        return _page(title, blocks, folder, PART), warnings + media.warnings()
