"""Find a newer release on GitHub, check its zip, and put it in the place of this app."""

from __future__ import annotations

import filecmp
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
PARTS = re.compile(r"_internal|_\d+\.\d+\.\d+(?:(?:a|b|rc)\d*)?")  # the folder that the program takes its parts from
FILES = "files.txt"  # there: the names of all files of the package
LOGO = "assets/branding/app-logo.png"  # there, too: tells an _internal of this app from that of another one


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


def _copy(source: str, target: str) -> None:
    """A copy that is on the disk when this returns, and not only in the memory of Windows."""
    shutil.copyfile(source, target)
    with open(target, "r+b") as file:
        os.fsync(file.fileno())


def parts_name(version: str) -> str:
    """A name of its own for each version, _0.1.0b9, and no longer than _internal before it: Windows limits the length of paths."""
    return "_" + re.sub(r"-(a|b|rc)[a-z]*\.?", r"\1", version)


def _names(parts: Path) -> set[str]:
    """The files that came with an app, by the list among its parts."""
    try:
        return set((parts / FILES).read_text(encoding="utf-8").splitlines())
    except (OSError, ValueError):
        return set()


def _put_beside(new: Path, old: Path, source: Path) -> None:
    """The licences and other texts, all but ``source``; a file LICENSE of a project of the user stays."""
    for file in [file for file in new.rglob("*") if file.is_file()]:
        place = old / file.relative_to(new)
        if file.name == EXE or file.relative_to(new).parts[0] == source.name:
            continue
        if place.exists():
            if place.name == "LICENSE" and place.parent == old and b"DrBham" not in place.read_bytes():
                continue
            place.chmod(stat.S_IWRITE)
        place.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(file, place)


def _remove_empty(folder: Path) -> None:
    """Folders without a file, but nothing behind a link: os.walk would enter a junction."""
    for inner in list(folder.iterdir()):
        if inner.is_dir() and not inner.is_symlink() and not inner.is_junction():
            _remove_empty(inner)
    with suppress(OSError):
        folder.rmdir()


def _remove_old_parts(folder: Path, parts: Path) -> None:
    """Remove the parts of older versions. What somebody else put among them stays."""
    here = _names(parts)
    for other in list(folder.iterdir()):
        if other == parts or not PARTS.fullmatch(other.name) or other.is_symlink() or other.is_junction() or not other.is_dir():
            continue
        ours = _names(other)
        if not ours and (other / LOGO).exists():
            # Version 0.1.0-beta.8 had no list; its parts have the names of the new ones, and it brought DLLs of Windows.
            ours = {name.replace(parts.name, other.name, 1) for name in here} | {
                f"{other.name}/{file.name}" for file in other.glob("*.dll") if file.name.startswith(("api-ms-win-", "ucrtbase"))}
        # What tells that the folder is ours goes last: if this breaks off, the next update goes on.
        for name in sorted(ours - here, key=lambda name: name.endswith((FILES, LOGO))):
            file = folder / name
            if name.startswith((other.name + "/", "licenses/")) and ".." not in file.parts and file.is_file():
                with suppress(OSError):  # something reads the file: the next update removes it
                    _remove(file)
        if ours or not any(other.iterdir()):
            _remove_empty(other)


def replace(new: Path, old: Path, patience: float = 30.0, exe: str = EXE) -> bool:
    """Put the app in ``new`` into the folder ``old``. Other files there stay; after a failure the old app is as it was.

    The parts of each version are in a folder with a name of its own. So only one step, the exchange of the program,
    makes the old app the new one: whatever breaks off before or after it, even the power, leaves an app that starts.
    ``exe`` is the name that the user gave the program.
    """
    source = next(path for path in new.iterdir() if PARTS.fullmatch(path.name))
    parts, target = old / source.name, old / (exe if (old / exe).exists() else EXE)
    coming, deadline = target.with_name(target.name + ".update"), time.monotonic() + patience
    try:
        # The update of another window may have been faster: its parts are in use by now and must stay.
        if not (parts.is_dir() and target.exists() and filecmp.cmp(new / EXE, target, shallow=False)):
            _remove(coming)
            _remove(parts)  # of an update that broke off
            shutil.copytree(source, parts, copy_function=_copy)
            _copy(new / EXE, coming)
            if target.exists():
                target.chmod(stat.S_IWRITE)
            while True:
                try:
                    coming.replace(target)
                    break
                except OSError:  # another window has it open, or a virus scanner for a moment
                    if time.monotonic() > deadline:
                        raise
                    time.sleep(0.25)
    except OSError:
        for path in (coming, parts):
            with suppress(OSError):
                _remove(path)
        return False
    for tidy in (lambda: _put_beside(new, old, source), lambda: _remove_old_parts(old, parts)):
        with suppress(Exception):  # the new app is complete without this
            tidy()
    return True


def finish(old: str, pid: str, exe: str = EXE) -> int:
    """Runs in the new app, from its folder in TEMP: wait for the old one to end, replace it, and start it."""
    folder, deadline = Path(old), time.monotonic() + 60
    if not machine.only_one(f"HybridDocToMarkdown update {os.path.normcase(folder)}"):
        return 0  # the update of another window is at work in this folder, and starts the app
    while machine.is_running(int(pid)) and time.monotonic() < deadline:
        time.sleep(0.1)
    new = Path(sys.executable).parent
    try:
        if not (folder / exe).exists():  # version 0.1.0-beta.8 did not tell that the user had renamed it
            mark = Path(EXE).stem.encode("utf-16-le")  # among its properties
            exe = next((file.name for file in folder.glob("*.exe") if file.stat().st_size < 50_000_000 and mark in file.read_bytes()), exe)
        done = replace(new, folder, exe=exe)
    except Exception:  # the window is closed: whatever happened, the app must open again
        done = False
    start(folder / (exe if (folder / exe).exists() else EXE), "--updated" if done else "--update-failed", str(new.parent))
    return 0
