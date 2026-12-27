"""PyInstaller entry point: the GUI, or the parser worker when asked."""
import sys

if ";" in getattr(sys, "_MEIPASS", ""):  # Windows takes it for the end of the folder, and finds no DLL there
    raise RuntimeError("Windows cannot start this app from a folder with a semicolon (;) in its name. "
                       "Rename the folder or move the app, then start it again.")

from document_converter.__main__ import run  # noqa: E402

raise SystemExit(run())
