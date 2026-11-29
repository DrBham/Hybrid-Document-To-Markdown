"""PyInstaller entry point: the GUI, or the parser worker when asked."""
from document_converter.__main__ import run

raise SystemExit(run())
