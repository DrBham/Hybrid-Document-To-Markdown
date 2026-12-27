"""Find a newer release on GitHub, check its zip, and put it in the place of this app."""

from __future__ import annotations

import hashlib
import os
import re
import shutil
import stat
import subprocess
import sys
import tempfile
import time
from contextlib import suppress
from dataclasses import dataclass
from pathlib import Path

from . import machine

REPOSITORY = "DrBham/Hybrid-Document-To-Markdown"
RELEASES = f"https://api.github.com/repos/{REPOSITORY}/releases?per_page=20"
EXE = "HybridDocToMarkdown.exe"
PREFIX = "hybrid-update-"
FILES = "files.txt"  # in _internal: the names of all files of the package


@dataclass(frozen=True)
class Release:
    version: str
    url: str
    size: int
    sha256: str
    changes: tuple[str, ...] = ()


def order(version: str):
    """Sorts versions as SemVer does: beta.7 < beta.10 < the final version. None for another text."""
    found = re.fullmatch(r"(\d+)\.(\d+)\.(\d+)(?:-([0-9A-Za-z.-]+))?", version)
    if not found:
        return None
    steps = tuple((0, int(step), "") if step.isdecimal() else (1, 0, step) for step in (found[4] or "").split("."))
    return *map(int, found.group(1, 2, 3)), found[4] is None, steps


def changes(notes: str, most: int = 3, letters: int = 85) -> tuple[str, ...]:
    """The first points of the list in the release notes, as plain text."""
    points = re.findall(r"^[-*] +(.+)$", notes.replace("\r", ""), re.M)
    plain = [re.sub(r"\[([^\]]*)\]\([^)]*\)", r"\1", point).replace("**", "").replace("`", "") for point in points]
    short = [point if len(point) <= letters else point[:letters].rsplit(" ", 1)[0].rstrip(",.:;") + " ..." for point in plain]
    return (*short[:most], *([f"and {len(short) - most} more"] if len(short) > most else ()))


def newest(releases: list, current: str) -> Release | None:
    """The newest release above ``current`` with a zip that can be checked. Only a beta is offered another beta."""
    best = None
    for entry in releases:
        version = str(entry.get("tag_name", "")).removeprefix("v")
        if order(version) is None or order(version) <= order(best.version if best else current):
            continue
        if entry.get("draft") or "-" in version and "-" not in current:
            continue
        for asset in entry.get("assets", ()):
            digest = re.fullmatch(r"sha256:([0-9a-f]{64})", asset.get("digest") or "")
            url = asset.get("browser_download_url", "")
            if (digest and asset.get("name") == f"HybridDocToMarkdown-{version}-windows-x64.zip"
                    and url.startswith(f"https://github.com/{REPOSITORY}/releases/download/")):
                best = Release(version, url, int(asset["size"]), digest[1], changes(str(entry.get("body") or "")))
    return best


def is_intact(archive: Path, release: Release) -> bool:
    with archive.open("rb") as file:
        return hashlib.file_digest(file, "sha256").hexdigest() == release.sha256


def system_tool(name: str) -> str:
    """curl and tar come with Windows since version 1803; their own TLS saves this app 8 MB."""
    return os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", name)


def new_folder() -> Path:
    return Path(tempfile.mkdtemp(prefix=PREFIX))


def clean(own: str = "") -> None:
    """Remove from TEMP the folder of this update and what older ones left; another copy of the app may be updating now."""
    for folder in Path(tempfile.gettempdir()).glob(PREFIX + "*"):
        with suppress(OSError):
            if folder.name == Path(own).name or folder.stat().st_mtime < time.time() - 24 * 3600:
                shutil.rmtree(folder, ignore_errors=True)


def can_replace(folder: Path) -> bool:
    try:
        with tempfile.TemporaryFile(dir=folder):
            return True
    except OSError:
        return False


def start(exe: Path, *arguments: str) -> None:
    # The variable tells the program that it is an app of its own, not a worker of this one.
    subprocess.Popen([str(exe), *arguments], cwd=exe.parent, env={**os.environ, "PYINSTALLER_RESET_ENVIRONMENT": "1"})


def _remove(path: Path) -> None:
    """Also what is read-only."""
    def again(function, name, _error):
        os.chmod(name, stat.S_IWRITE)
        function(name)

    if path.is_dir():
        shutil.rmtree(path, onexc=again)
    elif path.exists():
        path.chmod(stat.S_IWRITE)
        path.unlink()


def _rename(source: Path, target: Path, deadline: float) -> None:
    """A virus scanner may hold a file for a moment."""
    while True:
        try:
            return source.rename(target)
        except OSError:
            if time.monotonic() > deadline:
                raise
            time.sleep(0.25)


def _bring_back(old: Path, going: dict[str, Path]) -> None:
    """Files that somebody else put into the folders of the old app; its list names those that came with it."""
    try:
        ours = set((going["_internal"] / FILES).read_text(encoding="utf-8").splitlines())
    except (OSError, KeyError):  # version 0.1.0-beta.8 had no list
        return
    for name, folder in going.items():
        for file in [file for file in folder.rglob("*") if file.is_file()]:
            place = Path(name) / file.relative_to(folder)
            if place.as_posix() not in ours and not (old / place).exists():
                (old / place).parent.mkdir(parents=True, exist_ok=True)
                file.rename(old / place)


def replace(new: Path, old: Path, patience: float = 30.0, exe: str = EXE) -> bool:
    """Put the content of ``new`` into the folder ``old``. Other files there stay; after a failure the old app is back.

    ``exe`` is the name that the user gave the program. The folder _internal comes first because another window
    holds it, and the program last: what breaks off before that can be started and updated again.
    """
    names = sorted((entry.name for entry in new.iterdir()), key=lambda name: (name == EXE, name != "_internal"))
    if exe != EXE and (old / exe).exists():
        shutil.copy2(new / EXE, new / exe)
        names[names.index(EXE)] = exe
    coming, going = ({name: old / (name + ending) for name in names} for ending in (".update", ".outdated"))
    moved: list[str] = []
    try:
        for name in names:
            _remove(coming[name])
            _remove(going[name])
            source = new / name
            shutil.copytree(source, coming[name]) if source.is_dir() else shutil.copy2(source, coming[name])
        deadline = time.monotonic() + patience
        for name in names:  # only names change from here on
            if (old / name).exists():
                _rename(old / name, going[name], deadline)
            moved.append(name)
            _rename(coming[name], old / name, deadline)
        done = True
    except OSError:
        done = False
        for name in moved:
            if going[name].exists():
                if (old / name).exists():
                    _rename(old / name, coming[name], time.monotonic() + patience)
                _rename(going[name], old / name, time.monotonic() + patience)
    if done:
        with suppress(OSError):
            _bring_back(old, going)
    for path in (*coming.values(), *going.values()):
        with suppress(OSError):  # something reads the file: the next update removes it
            _remove(path)
    return done


def finish(old: str, pid: str, exe: str = EXE) -> int:
    """Runs in the new app, from its folder in TEMP: wait for the old one to end, replace it, and start it."""
    folder, deadline = Path(old), time.monotonic() + 60
    if not machine.only_one(f"HybridDocToMarkdown update {os.path.normcase(folder)}"):
        return 0  # the update of another window is at work in this folder, and starts the app
    while machine.is_running(int(pid)) and time.monotonic() < deadline:
        time.sleep(0.1)
    new = Path(sys.executable).parent
    try:
        done = replace(new, folder, exe=exe)
    except OSError:
        done = False
    start(folder / (exe if (folder / exe).exists() else EXE), "--updated" if done else "--update-failed", str(new.parent))
    return 0
