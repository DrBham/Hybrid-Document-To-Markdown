"""Application entry point for the PySide6 desktop interface."""

import gc
import sys

from PySide6.QtCore import QTimer
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import QApplication

from .. import __version__
from ..services import update
from .main_window import PREFERRED_SIZE, MainWindow
from .theme import APP_LOGO_PATH


def collect_here(app: QApplication) -> None:
    """Let only this thread, the one of the window, clear away unused objects.

    By itself, Python does that in whichever thread runs just then, and Qt crashes when it takes a part of the window along.
    """
    gc.disable()
    QTimer(app, interval=2000, timeout=lambda: gc.get_count()[0] > gc.get_threshold()[0] and gc.collect()).start()


def main() -> int:
    """Create and run the desktop application."""

    app = QApplication.instance() or QApplication(sys.argv)
    app.setApplicationName("Hybrid Document to Markdown")
    app.setOrganizationName("DrBham")
    app.setApplicationVersion(__version__)
    if APP_LOGO_PATH.exists():
        app.setWindowIcon(QIcon(str(APP_LOGO_PATH)))

    collect_here(app)
    window = MainWindow()
    if window.size() == PREFERRED_SIZE:
        window.show()
    else:
        window.showMaximized()  # a small screen has no room to spare
    if {"--updated", "--update-failed"} & set(sys.argv):
        QTimer.singleShot(5000, lambda: update.remove_update_folders(sys.argv[-1]))  # the program in that folder may still be ending
    if "--updated" in sys.argv:
        window._say(("Updated", f"This is version {__version__} now."))
    elif "--update-failed" in sys.argv:
        window._say(("Update failed", "The app is unchanged. Close its other windows, make sure that the disk has space, and try again."), bad=True)
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
