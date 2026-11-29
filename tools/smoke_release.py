"""Smoke-test a built release: start the GUI offscreen and convert one file per format.

    python tools/smoke_release.py dist/HybridDocToMarkdown/HybridDocToMarkdown.exe SAMPLE_DIR
"""
import json
import os
import subprocess
import sys
import tempfile
import time
from pathlib import Path

exe, samples = Path(sys.argv[1]).resolve(), Path(sys.argv[2])
failures = 0

try:
    code = subprocess.run([str(exe), "--self-test"], timeout=60).returncode
except subprocess.TimeoutExpired:  # an error dialog blocks the windowed bootloader
    code = "timeout"
print(f"{'ok' if code == 0 else 'FAIL'}  GUI window builds with its assets (exit {code})")
failures += code != 0

options = {"pdf_mode": "images", "metadata_mode": "omit", "encoding": "auto"}
for source in sorted(samples.iterdir()):
    with tempfile.TemporaryDirectory() as folder:
        request = Path(folder) / "request.json"
        request.write_text(json.dumps({"source": str(source.resolve()), "options": options}), encoding="utf-8")
        started = time.perf_counter()
        subprocess.run([str(exe), "--conversion-worker", str(request)], timeout=120)
        response = json.loads((Path(folder) / "response.json").read_text(encoding="utf-8"))
        markdown = Path(folder) / "document.md"
        ok = "error" not in response and markdown.exists() and markdown.stat().st_size > 0
        failures += not ok
        detail = response.get("error", f"{markdown.stat().st_size if markdown.exists() else 0} bytes")
        print(f"{'ok' if ok else 'FAIL'}  {time.perf_counter() - started:5.1f}s  {source.name}  {detail}")

sys.exit(1 if failures else 0)
