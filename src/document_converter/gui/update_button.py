"""The key Update: ask GitHub, download, and hand over to the new version. Nothing here runs before a click."""

from __future__ import annotations

import json
import os
import shutil
import sys
from pathlib import Path

from PySide6.QtCore import QObject, QProcess, QTimer, Signal

from .. import __version__
from ..services import update

MB = 1_000_000
CURL = ("--disable", "--silent", "--fail", "--location", "--proto", "=https", "--proto-redir", "=https",
        "--connect-timeout", "20", "--user-agent", "HybridDocToMarkdown")


class UpdateController(QObject):
    said = Signal(str, str, bool)  # headline, sentence, bad news
    busy_changed = Signal(bool)
    ready = Signal()

    def __init__(self, window, ask) -> None:
        super().__init__(window)
        self._ask = ask
        self._process: QProcess | None = None
        self._release: update.Release | None = None
        self._folder: Path | None = None
        self._new_app: Path | None = None
        self._watch = QTimer(self, interval=500, timeout=self._show_progress)

    def check(self) -> None:
        if self._new_app is not None:
            self.ready.emit()
        elif self._process is None:
            self.said.emit("Checking for updates", "Asking GitHub for the newest version.", False)
            self._run("curl.exe", (*CURL, "--max-time", "30", "--max-filesize", str(10 * MB),
                                   "--header", "Accept: application/vnd.github+json", update.RELEASES_URL), self._checked)

    def _run(self, tool: str, arguments, then) -> None:
        """Start a tool of Windows in the folder of the update; ``then`` gets whether it worked."""
        self._process = process = QProcess(self)
        process.setWorkingDirectory(str(self._folder or Path.home()))  # relative names: tar cannot read every path

        def ended(ok: bool) -> None:
            if self._process is process:
                self._process = None
                self.busy_changed.emit(False)
                process.deleteLater()
                then(ok, process)

        process.finished.connect(lambda code, status: ended(code == 0 and status == QProcess.ExitStatus.NormalExit))
        process.errorOccurred.connect(lambda error: error == QProcess.ProcessError.FailedToStart and ended(False))
        self.busy_changed.emit(True)
        process.start(update.system_tool(tool), list(arguments))

    def _checked(self, ok: bool, process: QProcess) -> None:
        try:
            release = update.find_newer_release(json.loads(bytes(process.readAllStandardOutput())), __version__) if ok else None
        except Exception:  # foreign data: whatever is wrong with it means the same
            ok = False
        if not ok:
            self.said.emit("Update check failed", "GitHub did not answer. Check the internet connection and try again.", True)
        elif release is None:
            self.said.emit("No update available", f"You have the newest version, {__version__}.", False)
        elif not getattr(sys, "frozen", False):
            self.said.emit(f"Version {release.version} is out", "This copy runs from source. Update it with git pull.", False)
        elif not update.can_replace_files_in(Path(sys.executable).parent):
            self.said.emit(f"Version {release.version} is out", "Windows does not let the app change its own folder. "
                           "Move the folder to Documents, or download the new version from GitHub.", True)
        elif self._agreed(release):
            self._release, self._folder = release, update.new_update_folder()
            self._watch.start()
            self._show_progress()
            self._run("curl.exe", (*CURL, "--speed-limit", "1000", "--speed-time", "60", "--max-filesize", str(release.size),
                                   "--output", "update.zip", release.url), self._downloaded)
        else:
            self.said.emit("Not updated", f"Version {release.version} is there when you want it.", False)

    def _agreed(self, release: update.Release) -> bool:
        """Say what is new and what will happen; nothing is downloaded before the answer."""
        news = "".join(f"\n- {change}" for change in release.highlights)
        return self._ask(f"Update to {release.version}?",
                         (f"What is new:{news}\n\n" if news else "")
                         + f"The app downloads {release.size / MB:.0f} MB from GitHub, closes, and opens again as {release.version}. "
                         f"You have {__version__} now. Your documents and Markdown files stay as they are.",
                         "Update", "Not now") == 0

    def _show_progress(self) -> None:
        archive = self._folder / "update.zip"
        done = archive.stat().st_size if archive.exists() else 0
        self.said.emit("Downloading the update", f"{done / MB:.0f} of {self._release.size / MB:.0f} MB from GitHub.", False)

    def _downloaded(self, ok: bool, _process: QProcess) -> None:
        self._watch.stop()
        if not ok:
            self._give_up("The download stopped. Check the internet connection and try again.")
        elif not update.is_intact(self._folder / "update.zip", self._release):
            self._give_up("The download is damaged and was deleted. Try again.")
        else:
            self.said.emit("Unpacking the update", "This takes a few seconds.", False)
            self._run("tar.exe", ("-x", "-f", "update.zip"), self._unpacked)

    def _unpacked(self, ok: bool, _process: QProcess) -> None:
        app = self._folder / "HybridDocToMarkdown" / update.PROGRAM_FILE_NAME
        if not ok or not app.exists():
            self._give_up("The update could not be unpacked. Is the disk full?")
            return
        self._new_app = app
        self.said.emit("The update is ready", "It is installed as soon as this window closes.", False)
        self.ready.emit()

    def _give_up(self, why: str) -> None:
        shutil.rmtree(self._folder, ignore_errors=True)
        self._folder = None
        self.said.emit("Update failed", f"{why} The app is unchanged.", True)

    def window_closed(self) -> None:
        """Install what is ready; stop what is not."""
        self._watch.stop()
        if self._new_app is not None:
            new_app, self._new_app = self._new_app, None
            program = Path(sys.executable)
            try:
                update.start_program(new_app, "--finish-update", str(program.parent), str(os.getpid()), program.name)
            except OSError:  # a virus scanner took it away; the app stays as it is, and must be able to close
                shutil.rmtree(self._folder, ignore_errors=True)
        elif self._folder is not None:
            process, self._process = self._process, None
            if process is not None:
                process.kill()
                process.waitForFinished(2000)
            shutil.rmtree(self._folder, ignore_errors=True)
            self._folder = None
