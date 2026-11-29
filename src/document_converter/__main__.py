"""Run the desktop application with ``python -m document_converter``."""

import sys


def run(argv: list[str] | None = None) -> int:
    argv = sys.argv if argv is None else argv
    if len(argv) > 2 and argv[1] == "--conversion-worker":
        # A packaged build has no ``python -m``; the parser process re-enters here.
        from .services.conversion_worker import main as convert_in_worker

        convert_in_worker(argv[2])
        return 0
    if len(argv) > 1 and argv[1] == "--self-test":
        # Release smoke test: build the window off screen, then exit with a status code.
        import os

        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PySide6.QtWidgets import QApplication

        from .gui.main_window import MainWindow

        app = QApplication([argv[0]])
        window = MainWindow()
        ok = not window.logo_label.pixmap().isNull()
        window.close()
        app.quit()
        return 0 if ok else 3
    from .gui.app import main

    return main()


if __name__ == "__main__":
    raise SystemExit(run())
