"""Write the SHA-256 hashes of the pinned packages into the requirement files; needs the internet.

pip then refuses a package file with other content. Run it after a version in one of the files changed:

    python tools/pin_hashes.py
"""
from concurrent.futures import ThreadPoolExecutor
import json
from pathlib import Path
import re
from urllib.request import urlopen

ROOT = Path(__file__).resolve().parents[1]
FILES = ("requirements.txt", "requirements-build.txt")


def hashes(pin):
    """The wheels of one version that run on Windows."""
    name, _, version = pin.partition("==")
    with urlopen(f"https://pypi.org/pypi/{name}/{version}/json", timeout=30) as answer:
        files = json.load(answer)["urls"]
    found = sorted({file["digests"]["sha256"] for file in files if re.search(r"-(any|win_amd64)\.whl$", file["filename"])})
    if not found:
        raise SystemExit(f"{pin} has no wheel for Windows")
    return found


def main():
    for file in (ROOT / name for name in FILES):
        lines = [line.rstrip("\\ ") for line in file.read_text(encoding="utf-8").splitlines() if not line.startswith("    --hash")]
        with ThreadPoolExecutor(8) as pool:
            found = dict(zip(pins := [line for line in lines if "==" in line], pool.map(hashes, pins)))
        file.write_text("\n".join(" \\\n    --hash=sha256:".join([line, *found.get(line, ())]) for line in lines) + "\n", encoding="utf-8", newline="\n")


if __name__ == "__main__":
    main()
