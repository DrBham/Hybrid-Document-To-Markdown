"""Smoke-test a built release: start the GUI offscreen and convert one file per format.

    python tools/smoke_release.py dist/HybridDocToMarkdown/HybridDocToMarkdown.exe [SAMPLE_DIR]

Without SAMPLE_DIR it generates one fixture per format from tools/q5_corpus.py.
"""
import json
import subprocess
import sys
import tempfile
import time
from pathlib import Path

exe = Path(sys.argv[1]).resolve()
failures = 0
if len(sys.argv) > 2:
    samples = Path(sys.argv[2])
else:
    sys.path[:0] = [str(Path(__file__).resolve().parents[1] / "src"), str(Path(__file__).resolve().parents[1])]
    from tools.q5_corpus import FORMATS, build

    samples = Path(tempfile.mkdtemp(prefix="hdm-smoke-"))
    for case in FORMATS:
        made = Path(tempfile.mkdtemp(prefix=case + "-"))
        source = build(made, case)[0]
        (samples / source.name.replace("fixture", case)).write_bytes(source.read_bytes())
    from PIL import Image, ImageDraw, ImageFont

    scan = Image.new("RGB", (900, 300), "white")
    ImageDraw.Draw(scan).text((60, 100), "Undangan rapat anggota", fill="black", font=ImageFont.load_default(40))
    scan.save(samples / "scan.png")
    scan.save(samples / "scan.pdf", resolution=100)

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
        if ok and source.stem == "scan":
            ok = "Undangan rapat anggota" in markdown.read_text(encoding="utf-8")
        failures += not ok
        detail = response.get("error", f"{markdown.stat().st_size if markdown.exists() else 0} bytes")
        print(f"{'ok' if ok else 'FAIL'}  {time.perf_counter() - started:5.1f}s  {source.name}  {detail}")

sys.exit(1 if failures else 0)
