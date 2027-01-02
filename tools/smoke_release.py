"""Smoke-test a built release: its window, and one file of every format in both ways the app converts.

    python tools/smoke_release.py release/HybridDocToMarkdown-0.1.0-windows-x64.zip

It also takes the path of the built program. The program runs from a copy in a folder with a space, a semicolon and a
letter outside ASCII, without the PATH and the Python of this computer. The samples come from tests/release_samples.py.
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


class SmokeTest:
    def __init__(self, source: Path, work_folder: Path):
        self.failure_count = 0
        self._work_folder = work_folder
        if source.suffix == ".zip":
            shutil.unpack_archive(source, work_folder)
            self._program = next(work_folder.glob("*/*.exe"))
        else:
            shutil.copytree(source.parent, work_folder / "app")
            self._program = work_folder / "app" / source.name
        self._environment = {
            name: value for name, value in os.environ.items()
            if name.upper() != "PATH" and not name.upper().startswith(("PYTHON", "QT_", "VIRTUAL_ENV"))}
        self._environment["PATH"] = str(Path(os.environ["SYSTEMROOT"]) / "System32")
        (work_folder / "in").mkdir()
        self._samples = release_samples.build(work_folder / "in")  # {file: words that its Markdown must hold}
        self._passwords = {path: release_samples.PASSWORD if path.name == release_samples.LOCKED else None
                           for path in self._samples}

    def _report(self, passed: bool, text: str) -> None:
        self.failure_count += not passed
        print(("ok    " if passed else "FAIL  ") + text, flush=True)

    def _run_program(self, *arguments, timeout, message=None) -> tuple[int | str, str]:
        """(exit code, seconds); "timeout" as the code when an error dialog keeps the program open."""
        began = time.perf_counter()
        try:
            code = subprocess.run([str(self._program), *map(str, arguments)], input=message, timeout=timeout,
                                  env=self._environment, cwd=self._work_folder).returncode
        except subprocess.TimeoutExpired:
            code = "timeout"
        return code, f"{time.perf_counter() - began:5.1f}s"

    def check_window(self) -> None:
        code, seconds = self._run_program("--self-test", timeout=90)
        self._report(code == 0, f"{seconds}  the window starts and ends (exit {code})")

    def check_conversions_of_the_window(self) -> None:
        """Worker processes that stay, a password, and pictures saved in a folder."""
        job = self._work_folder / "out" / "job.json"
        job.parent.mkdir()
        passwords = {str(path): password for path, password in self._passwords.items()}
        job.write_text(json.dumps({"files": passwords}), encoding="utf-8")
        code, seconds = self._run_program("--self-test", job, timeout=600)
        self._report(code == 0, f"{seconds}  {len(self._samples)} files in the workers of the window (exit {code})")
        errors_file = job.with_name("errors.json")
        errors = json.loads(errors_file.read_text(encoding="utf-8")) if errors_file.exists() else {}
        for path, words in self._samples.items():
            saved = job.with_name(path.name + ".md")
            if not saved.exists():
                self._report(False, f"{path.name}  {errors.get(path.name, 'not saved')}")
            elif words not in saved.read_text(encoding="utf-8"):
                self._report(False, f"{path.name}  lacks its text")
        pictures = job.with_name("a.docx_files")
        self._report(pictures.is_dir() and any(pictures.iterdir()), "pictures of a.docx saved in a folder")

    def check_single_conversions(self) -> None:
        """One process for one file, asked by a request file; a password comes only over the pipe."""
        for path, words in self._samples.items():
            request = self._work_folder / path.name.replace(".", "-") / "request.json"
            request.parent.mkdir()
            options = {"pdf_mode": "images", "metadata_mode": "omit", "encoding": "auto"}
            request.write_text(json.dumps({"source": str(path), "options": options}), encoding="utf-8")
            password, message = self._passwords[path], None
            if password:
                message = json.dumps({"request": str(request), "password": password}).encode() + b"\n"
            code, seconds = self._run_program(
                "--conversion-worker", "-" if message else request, timeout=120, message=message)
            response, markdown = request.with_name("response.json"), request.with_name("document.md")
            answer = {"error": f"no answer (exit {code})"}
            if response.exists():
                answer = json.loads(response.read_text(encoding="utf-8"))
            passed = "error" not in answer and markdown.exists() and words in markdown.read_text(encoding="utf-8")
            self._report(passed, f"{seconds}  {path.name}  {answer.get('error', '')}")


def main(source: Path) -> int:
    with tempfile.TemporaryDirectory(prefix="hdm-smoke-", ignore_cleanup_errors=True) as folder:
        test = SmokeTest(source, Path(folder) / "Uji é; rilis")
        test.check_window()
        test.check_conversions_of_the_window()
        test.check_single_conversions()
    print(f"{test.failure_count} failures")
    return 1 if test.failure_count else 0


if __name__ == "__main__":
    sys.exit(main(Path(sys.argv[1]).resolve()))
