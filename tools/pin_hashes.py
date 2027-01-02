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
REQUIREMENT_FILES = ("requirements.txt", "requirements-build.txt")


def wheel_hashes(pin):
    """The hashes of the files of one version, such as "lxml==6.0", that run on Windows."""
    name, _, version = pin.partition("==")
    with urlopen(f"https://pypi.org/pypi/{name}/{version}/json", timeout=30) as answer:
        files = json.load(answer)["urls"]
    hashes = sorted({file["digests"]["sha256"] for file in files
                     if re.search(r"-(any|win_amd64)\.whl$", file["filename"])})
    if not hashes:
        raise SystemExit(f"{pin} has no wheel for Windows")
    return hashes


def main():
    for name in REQUIREMENT_FILES:
        file = ROOT / name
        lines = [line.rstrip("\\ ") for line in file.read_text(encoding="utf-8").splitlines()
                 if not line.startswith("    --hash")]
        pins = [line for line in lines if "==" in line]
        with ThreadPoolExecutor(8) as pool:
            hashes_by_pin = dict(zip(pins, pool.map(wheel_hashes, pins)))
        with_hashes = [" \\\n    --hash=sha256:".join([line, *hashes_by_pin.get(line, ())]) for line in lines]
        file.write_text("\n".join(with_hashes) + "\n", encoding="utf-8", newline="\n")


if __name__ == "__main__":
    main()
