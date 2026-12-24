"""Run the desktop application with ``python -m document_converter``."""

import sys


def _convert_job(converter, job_path):
    """Convert {"files": {path: password or null}} and save beside the job, pictures in folders; errors.json has what failed."""
    import json
    from pathlib import Path

    from .services.asset_package import export_with_folder

    job, errors = Path(job_path), {}
    files = {Path(name): password for name, password in json.loads(job.read_text(encoding="utf-8"))["files"].items()}
    for path, password in files.items():
        if password:
            converter.unlock(path, password)
    for outcome in converter.convert(files).outcomes:
        if outcome.result is None:
            errors[outcome.source_path.name] = outcome.error
        else:
            export_with_folder(outcome.result.markdown, job.with_name(outcome.source_path.name + ".md"))
    job.with_name("errors.json").write_text(json.dumps(errors), encoding="utf-8")


def run(argv: list[str] | None = None) -> int:
    argv = sys.argv if argv is None else argv
    if len(argv) > 2 and argv[1] == "--conversion-worker":
        # A packaged build has no ``python -m``; the parser process re-enters here.
        from .services.conversion_worker import main as convert_in_worker

        convert_in_worker(argv[2])
        return 0
    if len(argv) > 3 and argv[1] == "--finish-update":
        # Older versions start the new one like this: keep the words.
        from .services.update import finish

        return finish(argv[2], argv[3])
    if len(argv) > 1 and argv[1] == "--self-test":
        # Release smoke test: show the window off screen, convert the files of a job as the window does, end by itself.
        import os

        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PySide6.QtCore import QTimer
        from PySide6.QtWidgets import QApplication

        from .gui.main_window import MainWindow

        app = QApplication([argv[0]])
        window = MainWindow()
        ok = not window.windowIcon().isNull()
        window.show()
        QTimer.singleShot(200, app.quit)
        app.exec()
        if len(argv) > 2:
            _convert_job(window._batch_converter, argv[2])
        window.close()
        return 0 if ok else 3
    from .gui.app import main

    return main()


if __name__ == "__main__":
    raise SystemExit(run())
