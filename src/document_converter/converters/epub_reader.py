"""Turns e-books (.epub) into one local HTML page.

An EPUB is a zip with one web page for each chapter and a "package" file that lists them in order. The page
then goes through HtmlConverter, so cleaning, tables, pictures and escaping work as for any other HTML file.
"""
from html import escape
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
from ..embedded_media.picture_formats import convert_to_png
from .html_converter import (HIDDEN_STYLE_PATTERN, PART_SEPARATOR, convert_object_pictures, move_title_to_alt_text,
                             replace_custom_entities, url_scheme)

_NOTE_PATTERN = re.compile(r"\b(?:foot|end|rear)?notes?\b")
_CONTAINER_FILE = "META-INF/container.xml"
_ENCRYPTION_FILE = "META-INF/encryption.xml"


def _parse_xml(data):
    # lxml keeps entities unresolved, never touches the network, and limits what entities may grow to.
    return etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False,
                                                  collect_ids=False))


def _resolve_cdata_and_entities(chapter: bytes) -> bytes:
    """The chapter with its CDATA sections and its own entities as ordinary text, which the HTML parser would drop."""
    if b"<!ENTITY" in chapter[:0x10000]:
        chapter = replace_custom_entities(chapter.decode("latin-1")).encode("latin-1")
    end = chapter.rfind(b"]]>") + 3
    if b"<![CDATA[" not in chapter[:end]:
        return chapter

    def escape_cdata(match):
        return escape(match[1].decode("latin-1"), quote=False).encode("latin-1")

    return re.sub(rb"(?s)<!\[CDATA\[(.*?)\]\]>", escape_cdata, chapter[:end]) + chapter[end:]


def write_html_page(title, blocks, folder, between=""):
    """Write the blocks of HTML as one page into the folder; returns its path."""
    path = folder / "document.html"
    path.write_text(f"<html><head><title>{escape(title)}</title></head><body>{between.join(blocks)}</body></html>",
                    encoding="utf-8")
    return path


class _PictureCopier:
    """Copies the pictures that the chapters show out of the book, under names we choose."""

    def __init__(self, archive, folder):
        self.saved_names = {}  # by the name in the book
        self._archive, self._folder = archive, folder
        self._names_in_book = set(archive.namelist())
        self._missing_count = 0

    def write_image_tag(self, name_in_book, alt=""):
        if name_in_book not in self.saved_names and not self._save(name_in_book):
            self._missing_count += 1
            return escape(f"[Picture not included: {alt or re.split(r'[\\/]', name_in_book)[-1]}]")
        return f'<img src="{self.saved_names[name_in_book]}" alt="{escape(alt or "Image")}">'

    def _save(self, name_in_book) -> bool:
        if name_in_book not in self._names_in_book:
            return False
        data, ending = None, Path(name_in_book).suffix.lower()
        if ending not in MIME_TYPES or ending in {".tif", ".tiff"}:
            data = convert_to_png(self._archive.read(name_in_book))
        if data is not None:
            ending = ".png"
        elif ending in MIME_TYPES:
            data = self._archive.read(name_in_book)
        else:
            return False
        name = f"image{len(self.saved_names) + 1}{ending}"
        (self._folder / name).write_bytes(data)
        self.saved_names[name_in_book] = name
        return True

    def warnings(self):
        if not self._missing_count:
            return []
        return [f"{self._missing_count} picture(s) are missing, linked, or in a format Markdown viewers cannot show."]


def _resolve_address(folder, address):
    """The name inside the book that an address in a file of this folder leads to."""
    return posixpath.normpath(posixpath.join(folder, unquote(re.split("[?#]", address)[0])))


class _Package:
    """The list of contents of a book: its chapters in reading order, its other pages, title, authors and cover."""

    def __init__(self, archive):
        names = set(archive.namelist())
        if _CONTAINER_FILE not in names:
            raise UnsupportedSource("This file is not a valid EPUB book.")
        package_name = _parse_xml(archive.read(_CONTAINER_FILE)).find(".//{*}rootfile").get("full-path")
        self._xml = _parse_xml(archive.read(package_name))
        self._folder = posixpath.dirname(package_name)
        self._items = {item.get("id"): item for item in self._xml.iterfind(".//{*}manifest/{*}item")}
        self.chapters = [self._name_of(self._items[reference.get("idref")])
                         for reference in self._xml.iterfind(".//{*}spine/{*}itemref")
                         if reference.get("idref") in self._items]
        if _ENCRYPTION_FILE in names:
            references = _parse_xml(archive.read(_ENCRYPTION_FILE)).iter("{*}CipherReference")
            encrypted_names = {unquote(reference.get("URI", "")) for reference in references}
            if encrypted_names & set(self.chapters):  # encrypted fonts alone are harmless
                raise UnsupportedSource("This book is protected by DRM and cannot be converted.")
            names -= encrypted_names
        self.readable_names = names
        self.pages = names & {
            self._name_of(item) for item in self._items.values()
            if "html" in item.get("media-type", "") and "nav" not in item.get("properties", "").split()}

    def _name_of(self, item):
        return _resolve_address(self._folder, item.get("href") or "")

    def find_cover(self):
        """The name of the cover picture; None when the book has none."""
        cover = next((item for item in self._items.values()
                      if "cover-image" in item.get("properties", "").split()), None)
        if cover is None:  # as EPUB 2 says it
            cover = next((self._items.get(meta.get("content")) for meta in self._xml.iterfind(".//{*}metadata/{*}meta")
                          if meta.get("name") == "cover"), None)
        if cover is None or not cover.get("media-type", "").startswith("image/"):
            return None
        name = self._name_of(cover)
        return name if name in self.readable_names else None

    def titles(self):
        return [" ".join(node.text.split()) for node in self._xml.iterfind(".//{*}metadata/{*}title")
                if node.text and node.text.strip()]

    def authors(self):
        return [node.text.strip() for node in self._xml.iterfind(".//{*}metadata/{*}creator")
                if node.text and node.text.strip()]


def epub_to_html(source, folder, _options):
    """Write the book as ``document.html`` into ``folder``; returns its path and the warnings, as the router expects."""
    with ZipFile(source) as archive:
        package = _Package(archive)
        pictures = _PictureCopier(archive, folder)
        blocks, warnings = _read_chapters(archive, package, pictures)
        cover = package.find_cover()
        if cover is not None and cover not in pictures.saved_names:  # no page shows it
            blocks.insert(0, f"<p>{pictures.write_image_tag(cover, 'Cover')}</p>")
        titles, authors = package.titles(), package.authors()
        title = titles[0] if titles else ""
        if authors:
            blocks.insert(0, f"<p>{escape(', '.join(authors))}</p>")
        blocks[:0] = [f"<p>{escape(subtitle)}</p>" for subtitle in dict.fromkeys(titles[1:]) if subtitle not in title]
        return write_html_page(title, blocks, folder, PART_SEPARATOR), warnings + pictures.warnings()


def _read_chapters(archive, package, pictures):
    """([HTML of every chapter], warnings); pages that only a link opens come behind the chapters."""
    warnings = []
    to_read = [name for name in dict.fromkeys(package.chapters) if name in package.readable_names]
    missing_count = len(set(package.chapters)) - len(to_read)
    if missing_count:
        warnings.append(f"{missing_count} chapter(s) listed in the book are missing from the file.")
    known_names = set(to_read)
    blocks = []
    for number, name in enumerate(to_read, 1):  # grows while it is read
        soup = BeautifulSoup(_resolve_cdata_and_entities(archive.read(name)), "lxml")  # twice as fast on long chapters
        chapter_folder = posixpath.dirname(name)
        _show_hidden_notes(soup)
        _replace_pictures(soup, chapter_folder, pictures)
        for linked_name in _unwrap_links(soup, chapter_folder):
            if linked_name in package.pages and linked_name not in known_names:
                known_names.add(linked_name)
                to_read.append(linked_name)
        blocks.append((soup.body or soup).decode_contents())
        progress.report(number, 2 * len(to_read))  # the other half is writing the Markdown
    unread_count = len(package.pages - known_names)
    if unread_count:
        warnings.append(f"{unread_count} page(s) of this book that neither its reading order nor a link leads to were "
                        "left out.")
    return blocks, warnings


def _show_hidden_notes(soup):
    """Readers open a hidden note from its number; here it stands in the text."""
    for element in soup(["aside", "section", "div", "ol", "li", "p"]):
        if _NOTE_PATTERN.search(f"{element.get('epub:type')} {element.get('role')}"):
            element.attrs.pop("hidden", None)
            if HIDDEN_STYLE_PATTERN.search(element.get("style", "")):
                del element["style"]


def _replace_pictures(soup, chapter_folder, pictures):
    convert_object_pictures(soup)
    for element in soup.find_all(["img", "image", "svg:image"]):
        address = element.get("src") or element.get("xlink:href") or element.get("href") or ""
        move_title_to_alt_text(element)
        if url_scheme(address):
            element.name, element["src"] = "img", address
            continue
        tag = pictures.write_image_tag(_resolve_address(chapter_folder, address), element.get("alt", ""))
        element.replace_with(BeautifulSoup(tag, "html.parser"))


def _unwrap_links(soup, chapter_folder):
    """Keep only the text of links between chapters, as these files do not exist in the result; returns their names."""
    linked_names = []
    for link in soup.find_all("a", href=True):
        is_note_number = "noteref" in f"{link.get('epub:type')} {link.get('role')}"
        if is_note_number and link.find_parent("sup") is None and link.find("sup") is None:
            link.wrap(soup.new_tag("sup"))  # often only the style sheet raises it: 1990 and note 1 would be 19901
        if not url_scheme(link["href"]):
            linked_names.append(_resolve_address(chapter_folder, link["href"]))
            link.unwrap()
    return linked_names
