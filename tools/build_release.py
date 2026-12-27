"""Build the portable Windows release: PyInstaller folder, zip, and SHA256.

Run from the repository root with the project virtual environment active:

    python -m pip install -r requirements-build.txt
    python tools/build_release.py

"folder" or "zip" as an argument makes only that step, so that the program can be signed in between.
"""
import gzip
import hashlib
from io import BytesIO
import shutil
import subprocess
import sys
import tarfile
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
from document_converter import __version__  # noqa: E402

NAME = "HybridDocToMarkdown"
PARTS = f"_internal-{__version__}"  # a name of its own for each version: see services/update.py
BUILD, DIST, RELEASE = ROOT / "build", ROOT / "dist", ROOT / "release"

# Libraries import these for work this app never asks them for. Without them the download
# is half as large and the app needs less memory. tools/smoke_release.py checks every format.
UNUSED_MODULES = (
    "tkinter", "pytest", "_pytest", "unittest", "doctest", "pydoc", "pydoc_data", "pdb", "asyncio", "multiprocessing", "xmlrpc",
    "ssl", "_ssl", "_hashlib", "_pydecimal", "_pydatetime", "numpy", "cryptography", "defusedxml", "PySide6.QtNetwork",
    "PySide6.QtSvg", "PIL.ImageQt", "PIL.ImageTk", "PIL.AvifImagePlugin", "PIL._imagingcms", "PIL._imagingft", "PIL._avif",
    "onnxruntime", "lxml.html", "lxml.objectify", "lxml.isoschematron", "lxml.doctestcompare",
)
# Collected with Qt whether or not something uses them: software OpenGL, translations,
# network, a second drawing engine, and picture formats other than the built-in PNG.
UNUSED_FILES = (
    "PySide6/opengl32sw.dll", "PySide6/translations", "PySide6/plugins/tls", "PySide6/plugins/networkinformation",
    "PySide6/plugins/generic", "PySide6/plugins/imageformats", "PySide6/plugins/iconengines",
    "PySide6/plugins/platforms/qdirect2d.dll", "PySide6/plugins/platforms/qminimal.dll", "PySide6/Qt6Network.dll",
    "PySide6/Qt6Svg.dll", "PySide6/QtNetwork.pyd", "PySide6/QtSvg.pyd", "libcrypto-3.dll", "libcrypto-3-x64.dll",
    "libssl-3.dll", "libssl-3-x64.dll", "numpy.libs", "pdfminer/cmap",
)

# In requirements.txt for the tests, or for libraries that UNUSED_MODULES leaves out: nothing of them is shipped.
NOT_SHIPPED = frozenset({
    "cffi", "colorama", "cryptography", "flatbuffers", "iniconfig", "numpy", "onnxruntime", "packaging", "pluggy", "protobuf",
    "pycparser", "pygments", "pytest", "python-docx",
})


def text_recognition() -> Path:
    """The library that runs the models in assets/ocr; its Python package would bring NumPy along."""
    from importlib.util import find_spec

    return Path(find_spec("onnxruntime").origin).parent / "capi" / "onnxruntime.dll"


def icon() -> Path:
    from PIL import Image

    target = BUILD / "app.ico"
    target.parent.mkdir(exist_ok=True)
    Image.open(ROOT / "assets" / "branding" / "app-logo.png").save(
        target, sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
    )
    return target


def character_maps() -> Path:
    """pdfminer's 149 character maps in one file: 0.7 MB instead of 6.4 MB in the zip."""
    import pdfminer

    target = BUILD / "cmaps.tar.xz"
    target.parent.mkdir(exist_ok=True)
    with tarfile.open(target, "w:xz", preset=9) as archive:
        for path in sorted((Path(pdfminer.__file__).parent / "cmap").iterdir()):
            data = path.read_bytes()
            if path.suffix == ".gz":  # stored, so that the maps are compressed together
                data = gzip.compress(gzip.decompress(data), 0, mtime=0)
            member = tarfile.TarInfo(path.name)
            member.size = len(data)
            archive.addfile(member, BytesIO(data))
    return target


def version_file() -> Path:
    """Windows file properties: product name, version, author (Explorer > Properties > Details)."""
    numbers = tuple(int(part) for part in __version__.split("-")[0].split(".")) + (0,)
    target = BUILD / "version_info.txt"
    target.write_text(f"""VSVersionInfo(
  ffi=FixedFileInfo(filevers={numbers}, prodvers={numbers}, mask=0x3f, flags=0x0, OS=0x40004,
                    fileType=0x1, subtype=0x0, date=(0, 0)),
  kids=[
    StringFileInfo([StringTable('040904B0', [
      StringStruct('CompanyName', 'DrBham'),
      StringStruct('FileDescription', 'Hybrid Document to Markdown'),
      StringStruct('FileVersion', '{__version__}'),
      StringStruct('InternalName', '{NAME}'),
      StringStruct('LegalCopyright', 'Copyright (c) DrBham. MIT License.'),
      StringStruct('OriginalFilename', '{NAME}.exe'),
      StringStruct('ProductName', 'Hybrid Document to Markdown'),
      StringStruct('ProductVersion', '{__version__}')])]),
    VarFileInfo([VarStruct('Translation', [1033, 1200])])
  ]
)
""", encoding="utf-8")
    return target


def licenses(folder: Path) -> None:
    """The licence texts of everything in the package, one folder for each library."""
    from importlib.metadata import distribution

    shutil.copytree(ROOT / "packaging" / "licenses", folder)
    pins = (ROOT / "requirements.txt").read_text(encoding="utf-8").splitlines()
    for line in [*pins, "pyinstaller"]:  # its start program and hooks are in the .exe
        name = line.partition("==")[0]
        if line.startswith(("#", " ")) or not name or name.lower() in NOT_SHIPPED:
            continue
        for path in distribution(name).files or ():
            if path.name == "LicenseRef-Qt-Commercial.txt":
                continue  # this app uses Qt under the LGPL
            if ".dist-info" in path.parts[0] and ("licenses" in path.parts or path.name.upper().startswith(("LICEN", "COPYING", "NOTICE"))):
                (folder / name).mkdir(exist_ok=True)
                shutil.copy2(path.locate(), folder / name / path.name)
    text = Path(sys.base_prefix) / "LICENSE.txt"  # of Python; some installations lack it
    if text.exists():
        shutil.copy2(text, folder / "Python.txt")
    shutil.copy2(text_recognition().parents[1] / "LICENSE", folder / "onnxruntime.txt")
    shutil.copy2(text_recognition().parents[1] / "ThirdPartyNotices.txt", folder / "onnxruntime-third-party.txt")


def build() -> Path:
    command = [
        sys.executable, "-m", "PyInstaller", str(ROOT / "packaging" / "launcher.py"),
        "--name", NAME, "--onedir", "--windowed", "--noconfirm", "--clean", "--contents-directory", PARTS,
        "--distpath", str(DIST), "--workpath", str(BUILD / "pyinstaller"), "--specpath", str(BUILD),
        "--runtime-hook", str(ROOT / "packaging" / "find_dlls.py"),
        "--paths", str(ROOT / "src"), "--icon", str(icon()), "--version-file", str(version_file()),
        "--add-data", f"{ROOT / 'assets'};assets", "--add-data", f"{character_maps()};assets",
        "--add-binary", f"{text_recognition()};PySide6",  # the C++ library it needs is there; not every Windows has one
        # Data files loaded at runtime by parsers.
        "--collect-data", "pptx",
        "--collect-binaries", "pypdfium2_raw", "--collect-data", "pypdfium2_raw",
        *(part for module in UNUSED_MODULES for part in ("--exclude-module", module)),
    ]
    subprocess.run(command, check=True, cwd=ROOT)
    folder = DIST / NAME
    for relative in UNUSED_FILES:
        target = folder / PARTS / relative
        if target.is_dir():
            shutil.rmtree(target)
        elif target.exists():
            target.unlink()
    # The logo is only a window icon there; decoded at full size it would take 5 MB of memory.
    from PIL import Image

    logo = folder / PARTS / "assets" / "branding" / "app-logo.png"
    with Image.open(logo) as picture:
        small = picture.resize((256, 256), Image.Resampling.LANCZOS)
    small.save(logo, optimize=True)
    licenses(folder / "licenses")
    for name in ("LICENSE", "THIRD_PARTY_NOTICES.md"):
        shutil.copy2(ROOT / name, folder / name)
    names = sorted(path.relative_to(folder).as_posix() for path in folder.rglob("*") if path.is_file())
    (folder / PARTS / "files.txt").write_text("\n".join([*names, f"{PARTS}/files.txt"]), encoding="utf-8")  # an update keeps all other files
    return folder


def package(folder: Path) -> tuple[Path, str]:
    RELEASE.mkdir(exist_ok=True)
    archive = RELEASE / f"{NAME}-{__version__}-windows-x64.zip"
    with ZipFile(archive, "w", ZIP_DEFLATED, compresslevel=9) as target:
        for path in sorted(folder.rglob("*")):
            if path.is_file():
                target.write(path, Path(NAME) / path.relative_to(folder))
    digest = hashlib.sha256(archive.read_bytes()).hexdigest()
    (RELEASE / (archive.name + ".sha256")).write_text(f"{digest}  {archive.name}\n", encoding="ascii", newline="\n")
    return archive, digest


if __name__ == "__main__":
    folder = DIST / NAME if sys.argv[1:] == ["zip"] else build()
    if sys.argv[1:] == ["folder"]:
        sys.exit()
    archive, digest = package(folder)
    size = sum(p.stat().st_size for p in (DIST / NAME).rglob("*") if p.is_file())
    print(f"folder {size / 1e6:.0f} MB, zip {archive.stat().st_size / 1e6:.0f} MB")
    print(f"{digest}  {archive.name}")
