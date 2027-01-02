"""Q5 process lifecycle, source-backed corpus and failure recovery acceptance."""
import json
import os
from pathlib import Path
import subprocess
import sys
import threading
import time

import pytest

from document_converter.core.options import ConversionOptions
from document_converter.core.router import ConverterRouter
from document_converter.services.batch_converter import BatchConverter
from document_converter.services.process_converter import (
    ProcessConverter, ConversionCancelled, ConversionTimedOut, ConversionProcessError,
)

ROOT = Path(__file__).resolve().parents[1]
FORMATS = ("txt", "csv", "json", "xml", "html", "htm", "docx", "pptx", "xlsx", "pdf")


@pytest.mark.parametrize("case", (*FORMATS, "stress-txt", "stress-csv", "stress-xlsx", "stress-pdf"))
def test_source_oracles_under_network_guard(case):
    completed = subprocess.run([sys.executable, str(ROOT / "tools/run_benchmark.py"), "--case", case],
                               capture_output=True, text=True, timeout=120)
    assert completed.returncode == 0, completed.stdout + completed.stderr
    report = json.loads(completed.stdout)
    assert report["checks"] and all(report["checks"].values()), report


@pytest.mark.parametrize("extension", FORMATS)
def test_production_worker_preserves_corpus_results(tmp_path, extension):
    from tools.benchmark_files import build, check
    source, options, oracle = build(tmp_path, extension)
    result = ProcessConverter(options).convert(source)
    checks = check(result, oracle, tmp_path)
    assert checks and all(checks.values()), checks
    assert result.source_path == source and result.source_format == extension


def worker_script(tmp_path, body):
    script = tmp_path / "worker.py"
    script.write_text(body, encoding="utf-8")
    return script


def test_cancel_active_worker_cleans_scratch_and_allows_restart(tmp_path, monkeypatch):
    scratch = tmp_path / "scratch"
    scratch.mkdir()
    ready = tmp_path / "ready"
    script = worker_script(tmp_path, "import pathlib, sys, time\npathlib.Path(sys.argv[1]).write_text('ready')\ntime.sleep(60)\n")
    service = ProcessConverter(scratch_root=scratch, timeout_seconds=30)
    source = tmp_path / "source.txt"
    source.write_bytes(b"original\r\n  end  ")
    real_command = service._worker_command
    monkeypatch.setattr(service, "_worker_command", lambda request: [sys.executable, str(script), str(ready)])
    cancelled, errors = threading.Event(), []
    def convert():
        try:
            service.convert(source, cancelled=cancelled)
        except Exception as exc:
            errors.append(exc)
    thread = threading.Thread(target=convert)
    thread.start()
    try:
        deadline = time.monotonic() + 60
        while not ready.exists() and time.monotonic() < deadline:
            time.sleep(.01)
        assert ready.exists(), "worker did not reach active parsing simulation"
        cancelled.set()
        thread.join(30)
        assert not thread.is_alive()
        assert len(errors) == 1 and isinstance(errors[0], ConversionCancelled)
        assert list(scratch.iterdir()) == []
    finally:
        cancelled.set()
        thread.join(30)
    monkeypatch.setattr(service, "_worker_command", real_command)
    assert service.convert(source).markdown == "original\r\n  end  "
    assert list(scratch.iterdir()) == []


def test_timeout_terminates_child_and_removes_partial_scratch(tmp_path, monkeypatch):
    scratch = tmp_path / "scratch"
    scratch.mkdir()
    script = worker_script(tmp_path, "import pathlib, sys, time\n(pathlib.Path(sys.argv[1]).parent / 'partial.tmp').write_text('partial')\ntime.sleep(60)\n")
    service = ProcessConverter(timeout_seconds=.4, scratch_root=scratch)
    monkeypatch.setattr(service, "_worker_command", lambda request: [sys.executable, str(script), str(request)])
    with pytest.raises(ConversionTimedOut):
        service.convert(tmp_path / "source.txt")
    assert list(scratch.iterdir()) == []


def test_deadline_starts_again_with_every_finished_page(tmp_path, monkeypatch):
    # Five pages of 0.8 s: longer than the 2 s deadline in total, never without news for that long.
    script = worker_script(tmp_path, """
import os, pathlib, sys, time
folder = pathlib.Path(sys.argv[1]).parent
for page in range(1, 6):
    (folder / 'progress.txt').write_text(f'{page} 5 {page} .')
    time.sleep(.8)
os._exit(9)
""")
    service = ProcessConverter(timeout_seconds=2)
    monkeypatch.setattr(service, "_worker_command", lambda request: [sys.executable, str(script), str(request)])
    pages = []
    with pytest.raises(ConversionProcessError):  # the worker's own exit, not ConversionTimedOut
        service.convert(tmp_path / "scan.pdf", on_progress=lambda *page: pages.append(page))
    assert pages == [(page, 5) for page in range(1, 6)]


@pytest.mark.parametrize("body", ["import os; os._exit(9)", "pass"])
def test_crash_or_missing_result_is_file_failure(tmp_path, monkeypatch, body):
    script = worker_script(tmp_path, body)
    scratch = tmp_path / "scratch"
    scratch.mkdir()
    service = ProcessConverter(scratch_root=scratch)
    monkeypatch.setattr(service, "_worker_command", lambda request: [sys.executable, str(script)])
    with pytest.raises(ConversionProcessError):
        service.convert(tmp_path / "source.txt")
    assert list(scratch.iterdir()) == []


def test_failed_file_does_not_break_following_real_process(tmp_path):
    paths = [tmp_path / name for name in ("good.txt", "broken.txt", "after.txt")]
    for path, content in zip(paths, [b"first", b"\xffPRIVATE_CONTENT", b"last"]):
        path.write_bytes(content)
    result = BatchConverter().convert(paths)
    assert [r.result.markdown for r in result.successful] == ["first", "last"]
    assert len(result.failed) == 1
    assert "UnicodeDecodeError" in result.failed[0].error
    assert "PRIVATE_CONTENT" not in result.failed[0].error


@pytest.mark.skipif(os.name != "nt", reason="job-object memory cap is Windows only")
def test_worker_memory_cap_fails_cleanly(tmp_path):
    source = tmp_path / "large.txt"
    source.write_bytes(b"x" * (40 * 1024 * 1024))
    with pytest.raises(ConversionProcessError, match="memory"):
        ProcessConverter(memory_limit_bytes=64 * 1024 * 1024).convert(source)
    assert ProcessConverter().convert(source).markdown.startswith("x")


def test_worker_enforces_output_budget(tmp_path):
    source = tmp_path / "large.txt"
    source.write_text("0123456789")
    with pytest.raises(ConversionProcessError, match="larger than the app allows"):
        ProcessConverter(ConversionOptions(max_output_bytes=5)).convert(source)
    assert source.read_text() == "0123456789"


def test_worker_stays_for_the_next_file_and_is_replaced_after_a_failure(tmp_path):
    scratch = tmp_path / "scratch"
    scratch.mkdir()
    service = ProcessConverter(scratch_root=scratch)
    for name, content in (("one.txt", b"one"), ("two.txt", b"two"), ("broken.txt", b"\xff"), ("three.txt", b"three")):
        (tmp_path / name).write_bytes(content)
    service.prepare(".txt")
    ready = service._idle_workers[0]
    assert service.convert(tmp_path / "one.txt").markdown == "one"
    assert service.convert(tmp_path / "two.txt").markdown == "two"
    assert service._idle_workers == [ready]
    with pytest.raises(ConversionProcessError):
        service.convert(tmp_path / "broken.txt")
    assert service._idle_workers == [] and ready.poll() is not None
    assert service.convert(tmp_path / "three.txt").markdown == "three"
    last = service._idle_workers[0]
    last.terminate()  # an idle worker that died is noticed and replaced
    last.wait()
    assert service.convert(tmp_path / "one.txt").markdown == "one"
    replacement = service._idle_workers[0]
    service.close()
    assert replacement.poll() is not None and list(scratch.iterdir()) == []


def test_large_result_stays_on_disk_until_it_is_dropped(tmp_path):
    scratch = tmp_path / "scratch"
    scratch.mkdir()
    source = tmp_path / "large.txt"
    source.write_bytes(b"0123456789abcdef" * 300_000)
    service = ProcessConverter(scratch_root=scratch)
    result = service.convert(source)
    assert list(scratch.rglob("document.md")) and result.markdown == source.read_text()
    del result
    assert list(scratch.iterdir()) == []
    service.close()


def test_batch_side_by_side_keeps_order_and_reports_from_the_calling_thread(tmp_path):
    paths = [tmp_path / f"{number}.txt" for number in range(6)]
    for path in paths:
        path.write_text(path.stem)
    started, finished, threads = [], [], set()
    batch = BatchConverter(workers=3)
    result = batch.convert(paths, on_start=lambda path: (started.append(path), threads.add(threading.get_ident())),
                           on_outcome=lambda outcome: finished.append(outcome.source_path))
    assert [outcome.result.markdown for outcome in result.outcomes] == [path.stem for path in paths]
    assert sorted(started) == sorted(finished) == paths and threads == {threading.get_ident()}
    assert batch._process_converter._idle_workers == []


def test_old_computer_gets_one_worker_a_small_limit_and_more_time(monkeypatch):
    from document_converter.services import machine
    monkeypatch.setattr(machine, "installed_and_free_memory", lambda: (2048 * machine.MEBIBYTE, 600 * machine.MEBIBYTE))
    assert machine.parallel_conversions() == 1 and machine.worker_memory_limit() == 1024 * machine.MEBIBYTE
    monkeypatch.setattr(machine, "installed_and_free_memory", lambda: (16384 * machine.MEBIBYTE, 9000 * machine.MEBIBYTE))
    monkeypatch.setattr(machine.os, "cpu_count", lambda: 12)
    assert machine.parallel_conversions() == 4 and machine.worker_memory_limit() == 2048 * machine.MEBIBYTE
    assert 1 <= machine.slowness_factor() <= 10


def test_timeout_keeps_batch_running_for_next_file(tmp_path, monkeypatch):
    script = worker_script(tmp_path, "import time\ntime.sleep(60)\n")
    first, second = tmp_path / "slow.txt", tmp_path / "next.txt"
    first.write_text("slow")
    second.write_text("next")
    batch = BatchConverter(timeout_seconds=2)
    original = batch._process_converter._worker_command
    def command(request):
        source = json.loads(request.read_text())["source"]
        return [sys.executable, str(script)] if source.endswith("slow.txt") else original(request)
    monkeypatch.setattr(batch._process_converter, "_worker_command", command)
    outcomes = batch.convert([first, second]).outcomes
    assert "nothing of this file was finished" in outcomes[0].error
    assert outcomes[1].result.markdown == "next"


def test_cancel_batch_keeps_completed_results_and_skips_remaining(tmp_path, monkeypatch):
    ready = tmp_path / "ready"
    script = worker_script(tmp_path, "import pathlib, sys, time\npathlib.Path(sys.argv[1]).write_text('ready')\ntime.sleep(60)\n")
    paths = [tmp_path / name for name in ("first.txt", "slow.txt", "remaining.txt")]
    for path in paths:
        path.write_text(path.stem)
    batch, results = BatchConverter(workers=1), []
    original = batch._process_converter._worker_command
    def command(request):
        source = json.loads(request.read_text())["source"]
        return [sys.executable, str(script), str(ready)] if source.endswith("slow.txt") else original(request)
    monkeypatch.setattr(batch._process_converter, "_worker_command", command)
    monkeypatch.setattr(batch._process_converter, "_hand_over_request", lambda request, *_: (batch._process_converter._start_worker(request), True))
    thread = threading.Thread(target=lambda: results.append(batch.convert(paths)))
    thread.start()
    try:
        deadline = time.monotonic() + 60
        while not ready.exists() and time.monotonic() < deadline:
            time.sleep(.01)
        assert ready.exists()
        batch.cancel()
        thread.join(30)
        assert not thread.is_alive()
        outcomes = results[0].outcomes
        assert outcomes[0].result.markdown == "first"
        assert "Cancelled during" in outcomes[1].error
        assert "Cancelled before" in outcomes[2].error
    finally:
        batch.cancel()
        thread.join(30)


def test_worker_missing_dependency_has_actionable_private_error(tmp_path):
    request = tmp_path / "request.json"
    request.write_text(json.dumps({"source": str(tmp_path / "source.docx"), "options": {}}))
    script = worker_script(tmp_path, '''import importlib.abc, sys
class Block(importlib.abc.MetaPathFinder):
    def find_spec(self, fullname, path=None, target=None):
        if fullname == 'document_converter.core.router':
            raise ModuleNotFoundError('PRIVATE_DEPENDENCY_DETAILS')
sys.meta_path.insert(0, Block())
from document_converter.services.conversion_worker import run_worker
run_worker(sys.argv[1])
''')
    subprocess.run([sys.executable, str(script), str(request)],
                   env=dict(os.environ, PYTHONPATH=str(ROOT / "src")), check=True, timeout=15)
    error = json.loads((tmp_path / "response.json").read_text())["error"]
    assert "reinstall" in error and "PRIVATE_DEPENDENCY_DETAILS" not in error


@pytest.mark.parametrize("extension", ["docx", "pptx", "xlsx", "pdf"])
def test_valid_empty_office_or_pdf_has_no_invented_content(tmp_path, extension):
    source = tmp_path / ("empty." + extension)
    if extension == "docx":
        from docx import Document
        Document().save(source)
    elif extension == "pptx":
        from pptx import Presentation
        Presentation().save(source)
    elif extension == "xlsx":
        from openpyxl import Workbook
        book = Workbook()
        book.save(source)
        book.close()
    else:
        import pypdfium2
        document = pypdfium2.PdfDocument.new()
        page = document.new_page(100, 100)
        document.save(str(source))
        page.close()
        document.close()
    result = ConverterRouter(options=ConversionOptions(pdf_mode="text")).convert(source)
    assert result.source_format == extension
    assert "00123" not in result.markdown and "base64" not in result.markdown
    if extension == "pdf":
        assert any("No text was found" in warning for warning in result.warnings)


def test_malformed_structured_source_is_preserved(tmp_path):
    source = tmp_path / "bad.csv"
    source.write_text('id,note\n00123,"unclosed')
    result = ConverterRouter().convert(source)
    assert '00123,"unclosed' in result.markdown
    assert any("malformed" in warning for warning in result.warnings)
    deep = tmp_path / "deep.json"
    deep.write_text("[" * 100_000 + "]" * 100_000)
    assert any("too deeply" in warning for warning in ConverterRouter().convert(deep).warnings)
    for extension, content in [("json", '{"broken":'), ("xml", "<unclosed>")]:
        path = source.with_suffix("." + extension)
        path.write_text(content)
        assert content in ConverterRouter().convert(path).markdown


def test_missing_office_dependency_does_not_disable_text(tmp_path):
    script = worker_script(tmp_path, '''import importlib.abc, sys
class Block(importlib.abc.MetaPathFinder):
    def find_spec(self, fullname, path=None, target=None):
        if fullname.split('.')[0] in {'pypdfium2', 'openpyxl', 'mammoth'}:
            raise ModuleNotFoundError('dependency deliberately unavailable')
sys.meta_path.insert(0, Block())
from pathlib import Path
from document_converter.core.router import ConverterRouter
assert ConverterRouter().convert(Path(sys.argv[1])).markdown == 'exact'
assert 'mammoth' not in sys.modules
''')
    source = tmp_path / "source.txt"
    source.write_text("exact")
    env = dict(os.environ, PYTHONPATH=str(ROOT / "src"))
    subprocess.run([sys.executable, str(script), str(source)], env=env, check=True, timeout=15)


def test_network_guard_denies_dns_connect_and_udp_without_leaking_address(tmp_path):
    script = worker_script(tmp_path, '''import socket
from document_converter.services.network_guard import install_network_guard, NetworkAccessBlocked
attempts = install_network_guard()
for operation in [lambda: socket.getaddrinfo('invalid.example', 443),
                  lambda: socket.socket().connect(('127.0.0.1', 9)),
                  lambda: socket.socket(socket.AF_INET, socket.SOCK_DGRAM).sendto(b'x', ('127.0.0.1', 9))]:
    try:
        operation()
    except NetworkAccessBlocked as exc:
        assert 'invalid.example' not in str(exc)
    else:
        raise AssertionError('network operation was not blocked')
assert len(attempts) == 3
''')
    subprocess.run([sys.executable, str(script)], env=dict(os.environ, PYTHONPATH=str(ROOT / "src")), check=True, timeout=15)


@pytest.mark.parametrize("extension", ["docx", "pptx", "xlsx", "pdf"])
def test_malformed_binary_files_fail_explicitly(tmp_path, extension):
    source = tmp_path / ("broken." + extension)
    source.write_bytes(b"invalid document")
    with pytest.raises(Exception):
        ConverterRouter().convert(source)


@pytest.mark.parametrize("extension", ["txt", "csv", "json", "xml", "html", "htm"])
def test_empty_text_documents_have_explicit_output_policy(tmp_path, extension):
    source = tmp_path / ("empty." + extension)
    source.write_bytes(b"")
    result = ConverterRouter().convert(source)
    assert result.source_format == extension
    if extension in {"txt", "html", "htm"}:
        assert result.markdown == ""
    elif extension in {"json", "xml"}:
        assert result.markdown == f"```{extension}\n\n```\n"
    else:
        assert "## Original CSV" in result.markdown


@pytest.mark.parametrize("seconds", [0, -1, float("nan"), float("inf")])
def test_deadline_configuration_is_bounded(seconds):
    with pytest.raises(ValueError):
        ProcessConverter(timeout_seconds=seconds)
