"""Smoke-test a built release: its window, and one file of every format in both ways the app converts.

    python tools/smoke_release.py release/HybridDocToMarkdown-0.1.0-windows-x64.zip

It also takes the path of the built program. The program runs from a copy in a folder with a space, a semicolon and a letter outside ASCII, without the
PATH and the Python of this computer. The samples come from tests/release_samples.py.
"""
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import time

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "src"), str(ROOT / "tests")]
import release_samples  # noqa: E402

failures = 0


def report(ok, text):
    global failures
    failures += not ok
    print(("ok    " if ok else "FAIL  ") + text, flush=True)


def start(*arguments, timeout, message=None):
    """Run the program; its exit code, or "timeout": an error dialog blocks the windowed bootloader."""
    try:
        return subprocess.run([str(exe), *map(str, arguments)], input=message, timeout=timeout, env=environment, cwd=work).returncode
    except subprocess.TimeoutExpired:
        return "timeout"


with tempfile.TemporaryDirectory(prefix="hdm-smoke-", ignore_cleanup_errors=True) as folder:
    work = Path(folder) / "Uji é; rilis"
    source = Path(sys.argv[1]).resolve()
    if source.suffix == ".zip":
        shutil.unpack_archive(source, work)
        exe = next(work.glob("*/*.exe"))
    else:
        shutil.copytree(source.parent, work / "app")
        exe = work / "app" / source.name
    windows = Path(os.environ["SYSTEMROOT"])
    environment = {name: value for name, value in os.environ.items() if not name.upper().startswith(("PYTHON", "QT_", "VIRTUAL_ENV"))}
    environment = {**{name: value for name, value in environment.items() if name.upper() != "PATH"}, "PATH": str(windows / "System32")}
    (work / "in").mkdir()
    samples = release_samples.build(work / "in")
    passwords = {path: release_samples.PASSWORD if path.name in release_samples.LOCKED else None for path in samples}

    began = time.perf_counter()
    code = start("--self-test", timeout=90)
    report(code == 0, f"{time.perf_counter() - began:5.1f}s  the window starts and ends (exit {code})")

    # As in the window: worker processes that stay, a password, pictures saved in a folder.
    job = work / "out" / "job.json"
    job.parent.mkdir()
    job.write_text(json.dumps({"files": {str(path): password for path, password in passwords.items()}}), encoding="utf-8")
    began = time.perf_counter()
    code = start("--self-test", job, timeout=600)
    errors = job.with_name("errors.json")
    errors = json.loads(errors.read_text(encoding="utf-8")) if errors.exists() else {}
    report(code == 0, f"{time.perf_counter() - began:5.1f}s  {len(samples)} files in the workers of the window (exit {code})")
    for path, words in samples.items():
        saved = job.with_name(path.name + ".md")
        if not saved.exists():
            report(False, f"{path.name}  {errors.get(path.name, 'not saved')}")
        elif words not in saved.read_text(encoding="utf-8"):
            report(False, f"{path.name}  lacks its text")
    pictures = job.with_name("a.docx_files")
    report(pictures.is_dir() and any(pictures.iterdir()), "pictures of a.docx saved in a folder")

    # One process for one file, as the program is asked by its request file; a password comes only over the pipe.
    options = {"pdf_mode": "images", "metadata_mode": "omit", "encoding": "auto"}
    for path, words in samples.items():
        request = work / path.name.replace(".", "-") / "request.json"
        request.parent.mkdir()
        request.write_text(json.dumps({"source": str(path), "options": options}), encoding="utf-8")
        ask = json.dumps({"request": str(request), "password": passwords[path]}).encode() + b"\n" if passwords[path] else None
        began = time.perf_counter()
        code = start("--conversion-worker", "-" if ask else request, timeout=120, message=ask)
        response, markdown = request.with_name("response.json"), request.with_name("document.md")
        answer = json.loads(response.read_text(encoding="utf-8")) if response.exists() else {"error": f"no answer (exit {code})"}
        ok = "error" not in answer and markdown.exists() and words in markdown.read_text(encoding="utf-8")
        report(ok, f"{time.perf_counter() - began:5.1f}s  {path.name}  {answer.get('error', '')}")

print(f"{failures} failures")
sys.exit(1 if failures else 0)
