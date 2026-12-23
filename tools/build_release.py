"""Build the portable Windows release: PyInstaller folder, zip, and SHA256.

Run from the repository root with the project virtual environment active:

    python -m pip install pyinstaller
    python tools/build_release.py
"""
import hashlib
import shutil
import subprocess
import sys
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
from document_converter import __version__  # noqa: E402

NAME = "HybridDocToMarkdown"
BUILD, DIST, RELEASE = ROOT / "build", ROOT / "dist", ROOT / "release"


def icon() -> Path:
    from PIL import Image

    target = BUILD / "app.ico"
    target.parent.mkdir(exist_ok=True)
    Image.open(ROOT / "assets" / "branding" / "app-logo.png").save(
        target, sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
    )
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


def build() -> Path:
    command = [
        sys.executable, "-m", "PyInstaller", str(ROOT / "packaging" / "launcher.py"),
        "--name", NAME, "--onedir", "--windowed", "--noconfirm", "--clean",
        "--distpath", str(DIST), "--workpath", str(BUILD / "pyinstaller"), "--specpath", str(BUILD),
        "--paths", str(ROOT / "src"), "--icon", str(icon()), "--version-file", str(version_file()),
        "--add-data", f"{ROOT / 'assets'};assets",
        # Data files loaded at runtime by parsers (CMaps, templates).
        "--collect-data", "pdfminer", "--collect-data", "pptx",
        "--collect-binaries", "pypdfium2_raw", "--collect-data", "pypdfium2_raw",
        # openpyxl and Pillow import numpy only when it happens to be installed.
        "--exclude-module", "tkinter", "--exclude-module", "pytest", "--exclude-module", "numpy",
    ]
    subprocess.run(command, check=True, cwd=ROOT)
    folder = DIST / NAME
    # Not used by an offline, English-only widgets app: software OpenGL, Qt
    # translations, network/TLS/touch plugins, and Pillow's AVIF codec.
    for relative in (
        "PySide6/opengl32sw.dll", "PySide6/translations", "PySide6/plugins/tls",
        "PySide6/plugins/networkinformation", "PySide6/plugins/generic",
        "PIL/_avif.cp313-win_amd64.pyd",
    ):
        target = folder / "_internal" / relative
        if target.is_dir():
            shutil.rmtree(target)
        elif target.exists():
            target.unlink()
    for name in ("LICENSE", "THIRD_PARTY_NOTICES.md"):
        shutil.copy2(ROOT / name, folder / name)
    return folder


def package(folder: Path) -> tuple[Path, str]:
    RELEASE.mkdir(exist_ok=True)
    archive = RELEASE / f"{NAME}-{__version__}-windows-x64.zip"
    with ZipFile(archive, "w", ZIP_DEFLATED, compresslevel=9) as target:
        for path in sorted(folder.rglob("*")):
            if path.is_file():
                target.write(path, Path(NAME) / path.relative_to(folder))
    digest = hashlib.sha256(archive.read_bytes()).hexdigest()
    (RELEASE / (archive.name + ".sha256")).write_text(f"{digest}  {archive.name}\n", encoding="ascii")
    return archive, digest


if __name__ == "__main__":
    archive, digest = package(build())
    size = sum(p.stat().st_size for p in (DIST / NAME).rglob("*") if p.is_file())
    print(f"folder {size / 1e6:.0f} MB, zip {archive.stat().st_size / 1e6:.0f} MB")
    print(f"{digest}  {archive.name}")
