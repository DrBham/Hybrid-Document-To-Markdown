"""Saves Markdown together with its pictures as files in a folder beside it."""
import base64
import re
from contextlib import suppress
from pathlib import Path
from urllib.parse import quote

from .machine import long_path
from .markdown_exporter import create_new_file

EXTENSION_BY_IMAGE_TYPE = {
    "png": "png", "jpeg": "jpg", "gif": "gif", "webp": "webp", "bmp": "bmp", "tiff": "tiff", "svg+xml": "svg",
}
# A picture that stands at the end of the text under a name: [hybrid-media-1]: data:image/png;base64,...
_IMAGE_DEFINITION_PATTERN = re.compile(r"^\[(hybrid-media-[^\]\n]+)\]: (data:image/[^\n]+)\n?", re.M)
_IMAGE_REFERENCE_PATTERN = re.compile(r"\]\[(hybrid-media-[^\]\n]+)\]")
_DATA_URI = r"data:image/(?:png|jpeg|gif|webp|bmp|tiff|svg\+xml);base64,[A-Za-z0-9+/]+={0,2}"
_IMAGE_PATTERNS = (
    re.compile(r"(!\[(?:\\.|[^\[\]\\\r\n])*+\]\()(?P<uri>" + _DATA_URI + r")\)"),  # ![text](data:...)
    re.compile(r"^ {0,3}\[[^\]\r\n]+\]:[ \t]*(?P<uri>" + _DATA_URI + r")(?=[ \t]*$)", re.M),  # [name]: data:...
    re.compile(r"<img\b[^<>]*?\bsrc=(?P<quote>[\"'])(?P<uri>" + _DATA_URI + r")(?P=quote)", re.I),
)
_CODE_FENCE_PATTERN = re.compile(r"^ {0,3}(`{3,}|~{3,})(.*)$")
_INLINE_CODE_PATTERN = re.compile(r"(?<!`)(`+)(?!`)(.*?)(?<!`)\1(?!`)")
_MAX_FILE_NAME_LETTERS = 255  # in Windows


def pictures_folder_for(output_path):
    """Where the pictures of report.md go: report_files."""
    suffix = "_files"
    return output_path.with_name(output_path.stem[:_MAX_FILE_NAME_LETTERS - len(suffix)] + suffix)


def _with_pictures_in_place(markdown):
    """Move pictures with a name at the end of the text into their links: not every reader knows the other form."""
    uri_by_name = dict(_IMAGE_DEFINITION_PATTERN.findall(markdown))
    if not uri_by_name:
        return markdown
    text = _IMAGE_DEFINITION_PATTERN.sub("", markdown).rstrip("\n") + "\n"
    return _IMAGE_REFERENCE_PATTERN.sub(
        lambda reference: f"]({uri_by_name[reference[1]]})" if reference[1] in uri_by_name else reference[0], text)


def export_with_pictures(markdown: str, output_path: Path, overwrite: bool = False, after_picture=lambda: None) -> int:
    """Write the Markdown, and its pictures as files that it links to; returns the number of pictures.

    ``after_picture`` is called after every picture, so that a window can stay responsive.
    """
    folder = pictures_folder_for(output_path)
    file_name_by_uri = {}

    def link_to_picture(uri):
        image_type = uri.split(";", 1)[0].lower().removeprefix("data:image/")
        file_name = file_name_by_uri.setdefault(
            uri, f"image{len(file_name_by_uri) + 1}.{EXTENSION_BY_IMAGE_TYPE[image_type]}")
        return f"{quote(folder.name)}/{file_name}"  # a space or a bracket would end the link

    content = rewrite_image_uris(_with_pictures_in_place(markdown), link_to_picture)
    creates_folder = bool(file_name_by_uri) and not long_path(folder).exists()
    written_files = []
    try:
        if file_name_by_uri:
            long_path(folder).mkdir(exist_ok=overwrite)
        for uri, file_name in file_name_by_uri.items():
            with create_new_file(folder / file_name, overwrite) as picture:
                picture.write(base64.b64decode(uri.split(",", 1)[1], validate=True))
            written_files.append(file_name)
            after_picture()
        with create_new_file(output_path, overwrite) as file:
            file.write(content.encode("utf-8"))
    except (OSError, MemoryError):
        if creates_folder:  # no half of a document stays behind
            with suppress(OSError):  # the first error is the one to tell
                for file_name in written_files:
                    long_path(folder / file_name).unlink(missing_ok=True)
                long_path(folder).rmdir()
        raise
    return len(file_name_by_uri)


def _replace_uris(text, replace_uri):
    """The text with ``replace_uri(uri)`` in the place of every picture that it holds as a data URI."""
    def rewrite(match):
        start, end = match.start("uri") - match.start(), match.end("uri") - match.start()
        base64_length = len(match["uri"]) - match["uri"].index(",") - 1
        if base64_length % 4:  # the text of a document that looks like a picture
            return match[0]
        return match[0][:start] + replace_uri(match["uri"]) + match[0][end:]

    for pattern in _IMAGE_PATTERNS:
        text = pattern.sub(rewrite, text)
    return text


def rewrite_image_uris(markdown, replace_uri):
    """Replace the data URI of every picture, but not in code blocks and inline code."""
    output = []
    open_fence = None
    for line in markdown.splitlines(keepends=True):
        fence = _CODE_FENCE_PATTERN.match(line.rstrip("\r\n"))
        if open_fence is not None:
            output.append(line)
            if (fence and fence[1][0] == open_fence[0] and len(fence[1]) >= len(open_fence)
                    and not fence[2].strip()):
                open_fence = None
            continue
        if fence:
            open_fence = fence[1]
            output.append(line)
            continue
        is_indented_code = line.startswith(("    ", "\t"))
        if "data:image/" not in line or is_indented_code:
            output.append(line)
            continue
        position = 0
        for code in _INLINE_CODE_PATTERN.finditer(line):
            output.append(_replace_uris(line[position:code.start()], replace_uri))
            output.append(code[0])
            position = code.end()
        output.append(_replace_uris(line[position:], replace_uri))
    return "".join(output)
