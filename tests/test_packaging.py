"""The packaged app: it re-enters itself as the parser worker, and lacks the libraries that the build leaves out."""
import hashlib
import json
import os
from pathlib import Path
import subprocess
import sys

import pytest

from document_converter.__main__ import run
from document_converter.core.validator import SUPPORTED_FORMATS
from document_converter.services.process_converter import ProcessConverter
import release_samples

ROOT = Path(__file__).resolve().parents[1]
CONVERT = """
import json, sys
from pathlib import Path
jobs = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
sys.path.insert(0, jobs["path"])
class Missing:
    # Importing these fails as it does in the package.
    def find_spec(name, path=None, target=None):
        if any(name == unused or name.startswith(unused + ".") for unused in jobs["unused"]):
            raise ModuleNotFoundError("left out: " + name, name=name)
sys.meta_path.insert(0, Missing)
from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter
failed = {}
for name, (words, password) in jobs["files"].items():
    try:
        router = ConverterRouter(options=ConversionOptions(pdf_mode="images", metadata_mode="omit"), password=password)
        if words not in (markdown := router.convert(Path(name)).markdown):
            failed[Path(name).name] = "not in the Markdown: " + words + " <- " + markdown[:300]
    except Exception as exc:
        failed[Path(name).name] = repr(exc)
if "onnxruntime" in sys.modules:
    failed["onnxruntime"] = "imported"
print(json.dumps(failed))
"""


def test_frozen_build_launches_worker_through_the_app_executable(monkeypatch, tmp_path):
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    command = ProcessConverter()._worker_command(tmp_path / "request.json")
    assert command == [sys.executable, "--conversion-worker", str(tmp_path / "request.json")]


def test_worker_argument_converts_without_starting_the_gui(tmp_path):
    source = tmp_path / "note.txt"
    source.write_text("hello", encoding="utf-8")
    request = tmp_path / "request.json"
    request.write_text(json.dumps({"source": str(source), "options": {}}), encoding="utf-8")
    assert run(["app", "--conversion-worker", str(request)]) == 0
    assert (tmp_path / "document.md").read_text(encoding="utf-8") == "hello"


def test_every_format_converts_without_the_libraries_that_the_package_lacks(tmp_path, monkeypatch):
    monkeypatch.syspath_prepend(ROOT / "tools")
    from build_release import UNUSED_MODULES
    samples = release_samples.build(tmp_path)
    assert {path.suffix for path in samples} == SUPPORTED_FORMATS  # a new format needs a sample
    jobs = tmp_path / "jobs.json"
    jobs.write_text(json.dumps({
        "path": str(ROOT / "src"), "unused": sorted({*UNUSED_MODULES} - {"onnxruntime"}),  # a checkout looks for its library there
        "files": {str(path): (words, release_samples.PASSWORD if path.name == release_samples.LOCKED else None)
                  for path, words in samples.items()}}), encoding="utf-8")
    done = subprocess.run([sys.executable, "-c", CONVERT, str(jobs)], capture_output=True, text=True, timeout=300)
    assert done.returncode == 0, done.stderr
    assert json.loads(done.stdout) == {}


def test_self_test_converts_a_job_like_the_window(tmp_path):
    from PIL import Image

    (tmp_path / "Uji é").mkdir()
    Image.new("RGB", (40, 30), "red").save(tmp_path / "Uji é" / "a.png")
    (tmp_path / "broken.docx").write_bytes(b"PK\3\4")
    job = tmp_path / "job.json"
    job.write_text(json.dumps({"files": {str(tmp_path / "Uji é" / "a.png"): None, str(tmp_path / "broken.docx"): None}}), encoding="utf-8")
    code = subprocess.run([sys.executable, "-m", "document_converter", "--self-test", str(job)], timeout=120,
                          env={**os.environ, "PYTHONPATH": str(ROOT / "src")}).returncode
    assert code == 0
    assert (tmp_path / "a.png_files" / "image1.png").exists() and "a.png_files/image1.png" in (tmp_path / "a.png.md").read_text("utf-8")
    assert list(json.loads((tmp_path / "errors.json").read_text(encoding="utf-8"))) == ["broken.docx"]


def test_notices_name_every_library_of_the_package(monkeypatch):
    monkeypatch.syspath_prepend(ROOT / "tools")
    from build_release import NOT_SHIPPED

    lines = (ROOT / "THIRD_PARTY_NOTICES.md").read_text(encoding="utf-8").lower().splitlines()
    called = {"beautifulsoup4": "beautiful soup", "pyside6_essentials": "pyside6", "shiboken6": "shiboken 6", "onnxruntime": "onnx runtime"}
    for pin in (ROOT / "requirements.txt").read_text(encoding="utf-8").lower().splitlines():
        name, _, version = pin.rstrip(" \\").partition("==")
        if version and name not in NOT_SHIPPED - {"onnxruntime"}:
            assert any(called.get(name, name) in line and version in line for line in lines), pin


def test_the_package_brings_the_licence_of_every_library(tmp_path, monkeypatch):
    pytest.importorskip("PyInstaller")
    monkeypatch.syspath_prepend(ROOT / "tools")
    from build_release import NOT_SHIPPED, copy_licenses

    copy_licenses(tmp_path / "licenses")
    pins = {line.partition("==")[0].lower() for line in (ROOT / "requirements.txt").read_text(encoding="utf-8").splitlines() if "==" in line}
    elsewhere = {"cobble", "pyside6_essentials", "shiboken6"}  # see THIRD_PARTY_NOTICES.md
    folders = {path.name.lower() for path in (tmp_path / "licenses").iterdir() if path.is_dir() and any(path.iterdir())}
    assert folders == pins - NOT_SHIPPED - elsewhere | {"pyinstaller"}  # its start program and hooks are in the .exe
    for name in ("LGPL-3.0.txt", "GPL-3.0.txt", "onnxruntime.txt", "onnxruntime-third-party.txt"):
        assert (tmp_path / "licenses" / name).stat().st_size > 1000


@pytest.mark.skipif(os.name != "nt", reason="DLLs of Windows")
def test_the_start_loads_no_dll_that_stops_the_app(tmp_path, monkeypatch):
    import ctypes
    import runpy

    (tmp_path / "parts").mkdir()
    for name in ("parts/Own.dll", "OWN.DLL", "Version.dll", "winspool.drv", "notes.txt", "EdgeAngle.dll", "ChxReadingStringIME.dll", "dpnet.dll"):
        (tmp_path / name).touch()
    loaded = {}
    monkeypatch.setattr(sys, "_MEIPASS", str(tmp_path / "parts"), raising=False)
    monkeypatch.setattr(sys, "executable", str(tmp_path / "App.exe"))
    monkeypatch.setattr(os, "add_dll_directory", lambda folder: None)
    monkeypatch.setattr(ctypes, "WinDLL", lambda name, winmode: loaded.update({name: winmode}))
    runpy.run_path(str(ROOT / "packaging" / "find_dlls.py"))
    assert loaded == {str(tmp_path / "parts" / "Own.dll"): 0xD00, "version.dll": 0x800, "winspool.drv": 0x800}


def test_sha256sum_can_check_the_zip(tmp_path, monkeypatch):
    monkeypatch.syspath_prepend(ROOT / "tools")
    import build_release

    monkeypatch.setattr(build_release, "RELEASE_FOLDER", tmp_path / "release")
    monkeypatch.setattr(build_release, "PROGRAM_FOLDER", tmp_path / "app")
    (tmp_path / "app").mkdir()
    (tmp_path / "app" / "a.txt").write_text("x")
    archive, _digest = build_release.write_zip()
    line = f"{hashlib.sha256(archive.read_bytes()).hexdigest()}  {archive.name}\n"
    assert archive.with_name(archive.name + ".sha256").read_bytes() == line.encode()  # "\r" would be part of the file name


def test_word_files_do_not_wait_for_the_powerpoint_library():
    code = "import sys, document_converter.converters.office_converter; assert 'pptx' not in sys.modules"
    subprocess.run([sys.executable, "-c", code], check=True, env={**os.environ, "PYTHONPATH": str(ROOT / "src")})
