"""Start of the desktop app: makes the Qt application and its window, and says how an update ended."""

import gc
import sys

from PySide6.QtCore import QTimer
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import QApplication

from .. import __version__
from ..services import update
from .main_window import PREFERRED_SIZE, MainWindow
from .theme import APP_LOGO_PATH


def collect_garbage_in_this_thread(app: QApplication) -> None:
    """Let only this thread, the one of the window, delete unused objects.

    By itself, Python does that in whichever thread is running, and Qt crashes when another thread deletes a part of the
    window.
    """
    def collect_when_due() -> None:
        if gc.get_count()[0] > gc.get_threshold()[0]:
            gc.collect()

    gc.disable()
    QTimer(app, interval=2000, timeout=collect_when_due).start()


def show_update_result(window: MainWindow) -> None:
    """Say how an update ended, and delete its folder.

    The program that installs an update starts the app again with one of two options and the folder of the update.
    """
    was_updated, has_failed = "--updated" in sys.argv, "--update-failed" in sys.argv
    if was_updated or has_failed:
        update_folder = sys.argv[-1]
        # Five seconds later, for the program in that folder may still be ending.
        QTimer.singleShot(5000, lambda: update.remove_update_folders(update_folder))
    if was_updated:
        window.show_message(("Updated", f"This is version {__version__} now."))
    elif has_failed:
        window.show_message(
            ("Update failed",
             "The app is unchanged. Close its other windows, make sure that the disk has space, and try again."),
            is_bad=True)


def main() -> int:
    """Create and run the desktop application."""
    app = QApplication.instance() or QApplication(sys.argv)
    app.setApplicationName("Hybrid Document to Markdown")
    app.setOrganizationName("DrBham")
    app.setApplicationVersion(__version__)
    if APP_LOGO_PATH.exists():
        app.setWindowIcon(QIcon(str(APP_LOGO_PATH)))

    collect_garbage_in_this_thread(app)
    window = MainWindow()
    if window.size() == PREFERRED_SIZE:
        window.show()
    else:
        window.showMaximized()  # a small screen has no room to spare
    show_update_result(window)
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
