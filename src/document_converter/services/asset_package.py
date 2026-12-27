"""Export of Markdown with its pictures as files: in a folder beside it, or in one ZIP."""
import base64
import hashlib
import re
from contextlib import suppress
from pathlib import Path
from urllib.parse import quote
from zipfile import ZipFile, ZIP_DEFLATED

from .machine import reachable
from .markdown_exporter import new_file

EXTENSIONS = {"png": "png", "jpeg": "jpg", "gif": "gif", "webp": "webp", "bmp": "bmp", "tiff": "tiff", "svg+xml": "svg"}
_DEFINITION = re.compile(r"^\[(hybrid-media-[^\]\n]+)\]: (data:image/[^\n]+)\n?", re.M)


def pictures_folder(output_path):
    """Where the pictures of report.md go: report_files."""
    return output_path.with_name(output_path.stem[:249] + "_files")  # Windows takes names of up to 255 characters


def export_with_folder(markdown: str, output_path: Path, overwrite: bool = False, breathe=lambda: None) -> int:
    """Write the Markdown, and its pictures as files that it links to; the number of pictures.

    ``breathe`` is called after every picture.
    """
    folder, names, written = pictures_folder(output_path), {}, []

    def name(uri):
        kind = uri.split(";", 1)[0].lower().removeprefix("data:image/")
        file = names.setdefault(uri, f"image{len(names) + 1}.{EXTENSIONS[kind]}")
        return f"{quote(folder.name)}/{file}"  # a space or a bracket would end the link

    # Pictures with a name at the end of the text become ordinary links: not every reader knows the other form.
    known = dict(_DEFINITION.findall(markdown))
    if known:
        markdown = _DEFINITION.sub("", markdown).rstrip("\n") + "\n"
        markdown = re.sub(r"\]\[(hybrid-media-[^\]\n]+)\]",
                          lambda use: f"]({known[use[1]]})" if use[1] in known else use[0], markdown)
    content = rewrite_image_uris(markdown, name)
    created = bool(names) and not reachable(folder).exists()
    try:
        if names:
            reachable(folder).mkdir(exist_ok=overwrite)
        for uri, file in names.items():
            with new_file(folder / file, overwrite) as picture:
                picture.write(base64.b64decode(uri.split(",", 1)[1], validate=True))
            written.append(file)
            breathe()
        with new_file(output_path, overwrite) as file:
            file.write(content.encode("utf-8"))
    except (OSError, MemoryError):
        if created:  # no half of a document stays behind
            with suppress(OSError):  # the first error is the one to tell
                for file in written:
                    reachable(folder / file).unlink(missing_ok=True)
                reachable(folder).rmdir()
        raise
    return len(names)


def rewrite_image_uris(markdown, replace_uri):
    """Rewrite generated image syntax, preserving fenced/inline code examples."""
    uri = r"data:image/(?:png|jpeg|gif|webp|bmp|tiff|svg\+xml);base64,[A-Za-z0-9+/]+={0,2}"
    patterns = [
        re.compile(r"(!\[(?:\\.|[^\[\]\\\r\n])*+\]\()(?P<uri>" + uri + r")\)"),
        re.compile(r"^ {0,3}\[[^\]\r\n]+\]:[ \t]*(?P<uri>" + uri + r")(?=[ \t]*$)", re.M),
        re.compile(r"<img\b[^<>]*?\bsrc=(?P<quote>[\"'])(?P<uri>" + uri + r")(?P=quote)", re.I),
    ]
    def rewrite(segment):
        for pattern in patterns:
            def substitute(match):
                start, end = match.span("uri")
                if (end - match.start("uri") - match["uri"].index(",") - 1) % 4:  # the text of a document, not a picture
                    return match.group()
                return match.group()[:start - match.start()] + replace_uri(match.group("uri")) + match.group()[end - match.start():]
            segment = pattern.sub(substitute, segment)
        return segment
    output = []
    fence = None
    for line in markdown.splitlines(keepends=True):
        marker = re.match(r"^ {0,3}(`{3,}|~{3,})(.*)$", line.rstrip("\r\n"))
        if fence is not None:
            output.append(line)
            if marker and marker[1][0] == fence[0] and len(marker[1]) >= len(fence) and not marker[2].strip():
                fence = None
            continue
        if marker:
            fence = marker[1]
            output.append(line)
            continue
        if "data:image/" not in line or line.startswith(("    ", "\t")):
            output.append(line)
            continue
        position = 0
        for code in re.finditer(r"(?<!`)(`+)(?!`)(.*?)(?<!`)\1(?!`)", line):
            output.append(rewrite(line[position:code.start()]))
            output.append(code.group())
            position = code.end()
        output.append(rewrite(line[position:]))
    return "".join(output)


class AssetPackageExporter:
    def export(self, markdown: str, output_path: Path, overwrite: bool = False) -> Path:
        if output_path.suffix.lower() != ".zip":
            raise ValueError("Asset package must have a .zip extension")
        assets = {}
        def replace(uri):
            media, payload = uri.split(";base64,", 1)
            kind = media.lower().removeprefix("data:image/")
            data = base64.b64decode(payload, validate=True)
            name = f"assets/{hashlib.sha256(data).hexdigest()}.{EXTENSIONS[kind]}"
            assets[name] = data
            return name
        content = rewrite_image_uris(markdown, replace)
        with new_file(output_path, overwrite) as file, ZipFile(file, "w", ZIP_DEFLATED) as archive:
            archive.writestr("document.md", content.encode("utf-8"))
            for name, data in assets.items():
                archive.writestr(name, data)
        return output_path
