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
RELEASES_URL = f"https://api.github.com/repos/{REPOSITORY}/releases?per_page=20"
PROGRAM_FILE_NAME = "HybridDocToMarkdown.exe"
UPDATE_FOLDER_PREFIX = "hybrid-update-"
# The folder beside the program with its libraries, fonts and pictures: "_internal" in old versions, now "_0.1.0b9".
PROGRAM_FILES_FOLDER_PATTERN = re.compile(r"_internal|_\d+\.\d+\.\d+(?:(?:a|b|rc)\d*)?")
PROGRAM_FILE_LIST = "files.txt"  # in that folder: the names of all files of the package
LOGO_FILE = "assets/branding/app-logo.png"  # in that folder: tells an _internal of this app from that of another one
DOWNLOAD_ADDRESS = f"https://github.com/{REPOSITORY}/releases/download/"
SECONDS_TO_WAIT_FOR_OLD_APP = 60


@dataclass(frozen=True)
class Release:
    """A newer version: its zip with size in bytes and checksum, and the first points of its release notes."""

    version: str
    url: str
    size: int
    sha256: str
    highlights: tuple[str, ...] = ()


def version_sort_key(version: str):
    """Sorts versions as SemVer does: beta.7 < beta.10 < the final version. None for another text."""
    match = re.fullmatch(r"(\d+)\.(\d+)\.(\d+)(?:-([0-9A-Za-z.-]+))?", version)
    if not match:
        return None
    major, minor, patch, pre_release = match.groups()
    # Numbers sort before words, and by their value: "beta.10" is newer than "beta.7".
    pre_release_key = tuple((0, int(part), "") if part.isdecimal() else (1, 0, part)
                            for part in (pre_release or "").split("."))
    return int(major), int(minor), int(patch), pre_release is None, pre_release_key


def release_highlights(notes: str, max_points: int = 3, max_letters: int = 85) -> tuple[str, ...]:
    """The first points of the list in the release notes, as plain text."""
    highlights = []
    for point in re.findall(r"^[-*] +(.+)$", notes.replace("\r", ""), re.M):
        text = re.sub(r"\[([^\]]*)\]\([^)]*\)", r"\1", point).replace("**", "").replace("`", "")
        if len(text) > max_letters:
            text = text[:max_letters].rsplit(" ", 1)[0].rstrip(",.:;") + " ..."
        highlights.append(text)
    if len(highlights) > max_points:
        return *highlights[:max_points], f"and {len(highlights) - max_points} more"
    return tuple(highlights)


def find_newer_release(releases: list, current: str) -> Release | None:
    """The newest release above ``current`` with a zip that can be checked. Only a beta is offered another beta."""
    newest = None
    for entry in releases:
        version = str(entry.get("tag_name", "")).removeprefix("v")
        sort_key = version_sort_key(version)
        if sort_key is None or sort_key <= version_sort_key(newest.version if newest else current):
            continue
        is_beta_for_final_version = "-" in version and "-" not in current
        if entry.get("draft") or is_beta_for_final_version:
            continue
        for asset in entry.get("assets", ()):
            checksum = re.fullmatch(r"sha256:([0-9a-f]{64})", asset.get("digest") or "")
            url = asset.get("browser_download_url", "")
            has_expected_name = asset.get("name") == f"HybridDocToMarkdown-{version}-windows-x64.zip"
            if checksum and has_expected_name and url.startswith(DOWNLOAD_ADDRESS):
                highlights = release_highlights(str(entry.get("body") or ""))
                newest = Release(version, url, int(asset["size"]), checksum[1], highlights)
    return newest


def is_intact(archive: Path, release: Release) -> bool:
    """Whether the downloaded zip has the checksum that GitHub names."""
    with archive.open("rb") as file:
        return hashlib.file_digest(file, "sha256").hexdigest() == release.sha256


def system_tool(name: str) -> str:
    """curl and tar come with Windows since version 1803; their own TLS saves this app 8 MB."""
    return os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", name)


def new_update_folder() -> Path:
    """A new folder in TEMP for the download."""
    return Path(tempfile.mkdtemp(prefix=UPDATE_FOLDER_PREFIX))


def remove_update_folders(finished_folder: str = "") -> None:
    """Delete the folder of the update that just ended, and those older than a day.

    Younger ones stay: another copy of the app may be updating now.
    """
    yesterday = time.time() - 24 * 3600
    for folder in Path(tempfile.gettempdir()).glob(UPDATE_FOLDER_PREFIX + "*"):
        with suppress(OSError):
            if folder.name == Path(finished_folder).name or folder.stat().st_mtime < yesterday:
                shutil.rmtree(folder, ignore_errors=True)


def can_replace_files_in(folder: Path) -> bool:
    """Whether the user may write in this folder; tried with a temporary file."""
    try:
        with tempfile.TemporaryFile(dir=folder):
            return True
    except OSError:
        return False


def start_program(exe: Path, *arguments: str) -> None:
    # The variable tells the program that it is an app of its own, not a worker of this one.
    subprocess.Popen([str(exe), *arguments], cwd=exe.parent, env={**os.environ, "PYINSTALLER_RESET_ENVIRONMENT": "1"})


def _delete_even_if_read_only(path: Path) -> None:
    """Delete a file or folder; the mark "read-only" does not stop it."""
    def make_writable_and_retry(function, name, _error):
        os.chmod(name, stat.S_IWRITE)
        function(name)

    if path.is_dir():
        shutil.rmtree(path, onexc=make_writable_and_retry)
    elif path.exists():
        path.chmod(stat.S_IWRITE)
        path.unlink()


def _copy_to_disk(source: str, target: str) -> None:
    """A copy that is on the disk when this returns, and not only in the memory of Windows."""
    shutil.copyfile(source, target)
    with open(target, "r+b") as file:
        os.fsync(file.fileno())


def program_files_folder_name(version: str) -> str:
    """A name of its own for each version, such as _0.1.0b9.

    It is no longer than "_internal", the name in old versions, because Windows limits the length of paths.
    """
    return "_" + re.sub(r"-(a|b|rc)[a-z]*\.?", r"\1", version)


def _listed_file_names(program_files: Path) -> set[str]:
    """The files that came with a version, by the list in its folder; empty when there is none."""
    try:
        return set((program_files / PROGRAM_FILE_LIST).read_text(encoding="utf-8").splitlines())
    except (OSError, ValueError):
        return set()


def _copy_other_files(new_app: Path, old_app: Path, program_files_name: str) -> None:
    """Copy the licences and other texts of the new version, which stand beside the program.

    A LICENSE that belongs to a project of the user, who unpacked the app there, stays.
    """
    for file in [path for path in new_app.rglob("*") if path.is_file()]:
        relative_path = file.relative_to(new_app)
        target = old_app / relative_path
        if file.name == PROGRAM_FILE_NAME or relative_path.parts[0] == program_files_name:
            continue
        if target.exists():
            is_main_license = target.name == "LICENSE" and target.parent == old_app
            if is_main_license and b"DrBham" not in target.read_bytes():
                continue
            target.chmod(stat.S_IWRITE)
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(file, target)


def _is_link(folder: Path) -> bool:
    return folder.is_symlink() or folder.is_junction()


def _delete_empty_folders(folder: Path) -> None:
    """Delete folders without a file, but nothing behind a link: os.walk would enter a junction."""
    for inner in list(folder.iterdir()):
        if inner.is_dir() and not _is_link(inner):
            _delete_empty_folders(inner)
    with suppress(OSError):
        folder.rmdir()


def _files_of_old_version(program_files: Path, new_program_files: Path) -> set[str]:
    """The names of the files that an older version brought; empty when the folder is not of this app."""
    names = _listed_file_names(program_files)
    if not names and (program_files / LOGO_FILE).exists():
        # Version 0.1.0-beta.8 had no list. Its files have the names of the new ones, and it brought DLLs of Windows.
        names = {name.replace(new_program_files.name, program_files.name, 1)
                 for name in _listed_file_names(new_program_files)}
        names |= {f"{program_files.name}/{file.name}" for file in program_files.glob("*.dll")
                  if file.name.startswith(("api-ms-win-", "ucrtbase"))}
    return names


def _delete_old_program_files(app_folder: Path, new_program_files: Path) -> None:
    """Delete the program files of older versions. What somebody else put among them stays."""
    new_names = _listed_file_names(new_program_files)
    for folder in list(app_folder.iterdir()):
        is_old_version = (folder != new_program_files and PROGRAM_FILES_FOLDER_PATTERN.fullmatch(folder.name)
                          and not _is_link(folder) and folder.is_dir())
        if not is_old_version:
            continue
        old_names = _files_of_old_version(folder, new_program_files)
        # The two files that show whose folder it is go last: if this breaks off, the next update can go on.
        for name in sorted(old_names - new_names, key=lambda name: name.endswith((PROGRAM_FILE_LIST, LOGO_FILE))):
            file = app_folder / name
            is_inside_app = name.startswith((folder.name + "/", "licenses/")) and ".." not in file.parts
            if is_inside_app and file.is_file():
                with suppress(OSError):  # something reads the file: the next update deletes it
                    _delete_even_if_read_only(file)
        if old_names or not any(folder.iterdir()):
            _delete_empty_folders(folder)


def _replace_when_free(source: Path, target: Path, deadline: float) -> None:
    """Put ``source`` in the place of ``target``; wait while another window or a virus scanner has it open."""
    while True:
        try:
            source.replace(target)
            return
        except OSError:
            if time.monotonic() > deadline:
                raise
            time.sleep(0.25)


def replace_app(new_app: Path, old_app: Path, max_wait_seconds: float = 30.0,
                program_name: str = PROGRAM_FILE_NAME) -> bool:
    """Put the app in the folder ``new_app`` into the folder ``old_app``; False when that failed.

    Other files there stay; after a failure the old app is as it was. The program files of each version are in a
    folder with a name of its own. So only one step, the exchange of the program, makes the old app the new one:
    whatever breaks off before or after it, even the power, leaves an app that starts.
    ``program_name`` is the name that the user gave the program.
    """
    new_program_files = next(path for path in new_app.iterdir() if PROGRAM_FILES_FOLDER_PATTERN.fullmatch(path.name))
    program_files = old_app / new_program_files.name
    program = old_app / (program_name if (old_app / program_name).exists() else PROGRAM_FILE_NAME)
    copied_program = program.with_name(program.name + ".update")
    deadline = time.monotonic() + max_wait_seconds
    try:
        # The update of another window may have been faster: its files are in use by now and must stay.
        is_replaced_already = (program_files.is_dir() and program.exists()
                               and filecmp.cmp(new_app / PROGRAM_FILE_NAME, program, shallow=False))
        if not is_replaced_already:
            _delete_even_if_read_only(copied_program)
            _delete_even_if_read_only(program_files)  # of an update that broke off
            shutil.copytree(new_program_files, program_files, copy_function=_copy_to_disk)
            _copy_to_disk(new_app / PROGRAM_FILE_NAME, copied_program)
            if program.exists():
                program.chmod(stat.S_IWRITE)
            _replace_when_free(copied_program, program, deadline)
    except OSError:
        for path in (copied_program, program_files):
            with suppress(OSError):
                _delete_even_if_read_only(path)
        return False
    with suppress(Exception):  # the new app is complete without these two steps
        _copy_other_files(new_app, old_app, new_program_files.name)
    with suppress(Exception):
        _delete_old_program_files(old_app, program_files)
    return True


def _find_renamed_program(folder: Path, program_name: str) -> str:
    """The name that the user gave the program: version 0.1.0-beta.8 did not tell the update about it."""
    original_name = Path(PROGRAM_FILE_NAME).stem.encode("utf-16-le")  # stands among the properties of the file
    for file in folder.glob("*.exe"):
        if file.stat().st_size < 50_000_000 and original_name in file.read_bytes():
            return file.name
    return program_name


def finish_update(old_app: str, old_process_id: str, program_name: str = PROGRAM_FILE_NAME) -> int:
    """Runs in the new app, from its folder in TEMP: wait for the old one to end, replace it, and start it."""
    folder = Path(old_app)
    if not machine.claim_single_instance(f"HybridDocToMarkdown update {os.path.normcase(folder)}"):
        return 0  # the update of another window is at work in this folder, and starts the app
    deadline = time.monotonic() + SECONDS_TO_WAIT_FOR_OLD_APP
    while machine.is_running(int(old_process_id)) and time.monotonic() < deadline:
        time.sleep(0.1)
    new_app = Path(sys.executable).parent
    try:
        if not (folder / program_name).exists():
            program_name = _find_renamed_program(folder, program_name)
        is_updated = replace_app(new_app, folder, program_name=program_name)
    except Exception:  # the window is closed: whatever happened, the app must open again
        is_updated = False
    program = folder / (program_name if (folder / program_name).exists() else PROGRAM_FILE_NAME)
    start_program(program, "--updated" if is_updated else "--update-failed", str(new_app.parent))
    return 0
