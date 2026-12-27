"""PyInstaller entry point: the GUI, or the parser worker when asked."""
import sys

if ";" in getattr(sys, "_MEIPASS", ""):  # Qt too takes it for the end of the folder
    from PySide6.QtCore import QCoreApplication

    QCoreApplication.setLibraryPaths([sys._MEIPASS + "/PySide6/plugins"])

from document_converter.__main__ import run  # noqa: E402

raise SystemExit(run())
