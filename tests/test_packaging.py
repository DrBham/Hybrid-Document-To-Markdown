"""The packaged app re-enters itself as the parser worker."""
import json
import sys

from document_converter.__main__ import run
from document_converter.services.process_converter import ProcessConverter


def test_frozen_build_launches_worker_through_the_app_executable(monkeypatch, tmp_path):
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    command = ProcessConverter()._command(tmp_path / "request.json")
    assert command == [sys.executable, "--conversion-worker", str(tmp_path / "request.json")]


def test_worker_argument_converts_without_starting_the_gui(tmp_path):
    source = tmp_path / "note.txt"
    source.write_text("hello", encoding="utf-8")
    request = tmp_path / "request.json"
    request.write_text(json.dumps({"source": str(source), "options": {}}), encoding="utf-8")
    assert run(["app", "--conversion-worker", str(request)]) == 0
    assert (tmp_path / "document.md").read_text(encoding="utf-8") == "hello"
