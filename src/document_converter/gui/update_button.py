"""What the Update button does: ask GitHub, download, unpack, and start the new version. Nothing runs before a click."""

from __future__ import annotations

import json
import os
import shutil
import sys
from pathlib import Path

from PySide6.QtCore import QObject, QProcess, QTimer, Signal

from .. import __version__
from ..services import update

BYTES_PER_MB = 1_000_000
ARCHIVE_NAME = "update.zip"
CURL_OPTIONS = ("--disable", "--silent", "--fail", "--location", "--proto", "=https", "--proto-redir", "=https",
                "--connect-timeout", "20", "--user-agent", "HybridDocToMarkdown")


class UpdateController(QObject):
    """Goes through the steps of an update, one tool of Windows after the other: curl.exe twice, then tar.exe."""

    message_changed = Signal(str, str, bool)  # headline, sentence, whether it is bad news
    busy_changed = Signal(bool)
    ready = Signal()  # the new version is unpacked and is installed when the window closes

    def __init__(self, window, ask) -> None:
        """``ask`` gets a title, a text and the answers, and returns the index of the chosen answer."""
        super().__init__(window)
        self._ask = ask
        self._process: QProcess | None = None
        self._release: update.Release | None = None
        self._update_folder: Path | None = None
        self._new_app: Path | None = None
        self._progress_timer = QTimer(self, interval=500, timeout=self._show_progress)

    def check(self) -> None:
        """The button was pressed: look for a newer version, or install the one that is ready."""
        if self._new_app is not None:
            self.ready.emit()
        elif self._process is None:
            self.message_changed.emit("Checking for updates", "Asking GitHub for the newest version.", False)
            self._run("curl.exe",
                      (*CURL_OPTIONS, "--max-time", "30", "--max-filesize", str(10 * BYTES_PER_MB),
                       "--header", "Accept: application/vnd.github+json", update.RELEASES_URL),
                      self._handle_release_list)

    def _run(self, tool: str, arguments, on_finished) -> None:
        """Start a tool of Windows in the folder of the update.

        ``on_finished`` gets whether it worked, and the process.
        """
        self._process = process = QProcess(self)
        # The tools get file names without a folder: tar cannot read every path.
        process.setWorkingDirectory(str(self._update_folder or Path.home()))

        def finish(succeeded: bool) -> None:
            if self._process is process:
                self._process = None
                self.busy_changed.emit(False)
                process.deleteLater()
                on_finished(succeeded, process)

        def handle_exit(code: int, status: QProcess.ExitStatus) -> None:
            finish(code == 0 and status == QProcess.ExitStatus.NormalExit)

        def handle_error(error: QProcess.ProcessError) -> None:
            if error == QProcess.ProcessError.FailedToStart:  # a tool that did start ends with the signal "finished"
                finish(False)

        process.finished.connect(handle_exit)
        process.errorOccurred.connect(handle_error)
        self.busy_changed.emit(True)
        process.start(update.system_tool(tool), list(arguments))

    def _handle_release_list(self, succeeded: bool, process: QProcess) -> None:
        """GitHub answered with its list of releases, or did not answer."""
        release = None
        if succeeded:
            try:
                releases = json.loads(bytes(process.readAllStandardOutput()))
                release = update.find_newer_release(releases, __version__)
            except Exception:  # data from outside: whatever is wrong with it means the same
                succeeded = False
        if not succeeded:
            self.message_changed.emit(
                "Update check failed", "GitHub did not answer. Check the internet connection and try again.", True)
        elif release is None:
            self.message_changed.emit("No update available", f"You have the newest version, {__version__}.", False)
        elif not getattr(sys, "frozen", False):
            self.message_changed.emit(
                f"Version {release.version} is out", "This copy runs from source. Update it with git pull.", False)
        elif not update.can_replace_files_in(Path(sys.executable).parent):
            self.message_changed.emit(
                f"Version {release.version} is out",
                "Windows does not let the app change its own folder. "
                "Move the folder to Documents, or download the new version from GitHub.", True)
        elif self._user_agrees_to(release):
            self._start_download(release)
        else:
            self.message_changed.emit("Not updated", f"Version {release.version} is there when you want it.", False)

    def _user_agrees_to(self, release: update.Release) -> bool:
        """Say what is new and what will happen; nothing is downloaded before the answer."""
        changes = "".join(f"\n- {change}" for change in release.highlights)
        news = f"What is new:{changes}\n\n" if changes else ""
        answer = self._ask(
            f"Update to {release.version}?",
            f"{news}The app downloads {release.size / BYTES_PER_MB:.0f} MB from GitHub, closes, and opens again as "
            f"{release.version}. You have {__version__} now. Your documents and Markdown files stay as they are.",
            "Update", "Not now")
        return answer == 0

    def _start_download(self, release: update.Release) -> None:
        self._release, self._update_folder = release, update.new_update_folder()
        self._progress_timer.start()
        self._show_progress()
        self._run("curl.exe",
                  (*CURL_OPTIONS, "--speed-limit", "1000", "--speed-time", "60", "--max-filesize", str(release.size),
                   "--output", ARCHIVE_NAME, release.url),
                  self._check_and_unpack)

    def _show_progress(self) -> None:
        archive = self._update_folder / ARCHIVE_NAME
        size = archive.stat().st_size if archive.exists() else 0
        self.message_changed.emit(
            "Downloading the update",
            f"{size / BYTES_PER_MB:.0f} of {self._release.size / BYTES_PER_MB:.0f} MB from GitHub.", False)

    def _check_and_unpack(self, succeeded: bool, _process: QProcess) -> None:
        """The download has ended."""
        self._progress_timer.stop()
        if not succeeded:
            self._give_up("The download stopped. Check the internet connection and try again.")
        elif not update.is_intact(self._update_folder / ARCHIVE_NAME, self._release):
            self._give_up("The download is damaged and was deleted. Try again.")
        else:
            self.message_changed.emit("Unpacking the update", "This takes a few seconds.", False)
            self._run("tar.exe", ("-x", "-f", ARCHIVE_NAME), self._offer_installation)

    def _offer_installation(self, succeeded: bool, _process: QProcess) -> None:
        """The archive is unpacked."""
        new_app = self._update_folder / "HybridDocToMarkdown" / update.PROGRAM_FILE_NAME
        if not succeeded or not new_app.exists():
            self._give_up("The update could not be unpacked. Is the disk full?")
            return
        self._new_app = new_app
        self.message_changed.emit("The update is ready", "It is installed as soon as this window closes.", False)
        self.ready.emit()

    def _give_up(self, reason: str) -> None:
        shutil.rmtree(self._update_folder, ignore_errors=True)
        self._update_folder = None
        self.message_changed.emit("Update failed", f"{reason} The app is unchanged.", True)

    def window_closed(self) -> None:
        """Install an update that is ready; stop and delete one that is not."""
        self._progress_timer.stop()
        if self._new_app is not None:
            new_app, self._new_app = self._new_app, None
            program = Path(sys.executable)
            try:
                update.start_program(new_app, "--finish-update", str(program.parent), str(os.getpid()), program.name)
            except OSError:  # a virus scanner removed the new program; this one stays, and must be able to close
                shutil.rmtree(self._update_folder, ignore_errors=True)
        elif self._update_folder is not None:
            process, self._process = self._process, None
            if process is not None:
                process.kill()
                process.waitForFinished(2000)
            shutil.rmtree(self._update_folder, ignore_errors=True)
            self._update_folder = None
