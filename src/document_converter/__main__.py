"""Run the desktop application with ``python -m document_converter``."""

import sys


def _run_self_test_job(converter, job_path):
    """Convert the files of a job, {"files": {path: password or null}}, and save the results beside it.

    Pictures go into folders; errors.json gets the message of every file that failed.
    """
    import json
    from pathlib import Path

    from .services.picture_export import export_with_pictures

    job, errors = Path(job_path), {}
    files = {Path(name): password for name, password in json.loads(job.read_text(encoding="utf-8"))["files"].items()}
    for path, password in files.items():
        if password:
            converter.unlock(path, password)
    for outcome in converter.convert(files).outcomes:
        if outcome.result is None:
            errors[outcome.source_path.name] = outcome.error
        else:
            export_with_pictures(outcome.result.markdown, job.with_name(outcome.source_path.name + ".md"))
    job.with_name("errors.json").write_text(json.dumps(errors), encoding="utf-8")


def _run_self_test(program, job_path=None) -> int:
    """Test a finished package: show the window off screen, convert the files of a job as the window does, and end."""
    import os

    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtCore import QTimer
    from PySide6.QtWidgets import QApplication

    from .gui.main_window import MainWindow

    app = QApplication([program])
    window = MainWindow()
    has_icon = not window.windowIcon().isNull()
    window.show()
    QTimer.singleShot(200, app.quit)
    app.exec()
    if job_path is not None:
        _run_self_test_job(window._batch_converter, job_path)
    window.close()
    return 0 if has_icon else 3


def run(argv: list[str] | None = None) -> int:
    """Start the window, or what the first argument asks for; returns the exit code."""
    argv = sys.argv if argv is None else argv
    if len(argv) > 2 and argv[1] == "--conversion-worker":
        # A packaged build has no ``python -m``; the parser process re-enters here.
        from .services.conversion_worker import run_worker as convert_in_worker

        convert_in_worker(argv[2])
        return 0
    if len(argv) > 3 and argv[1] == "--finish-update":
        # Older versions start the new one with this argument: it must keep its name.
        from .services.update import finish_update

        return finish_update(*argv[2:5])
    if len(argv) > 1 and argv[1] == "--self-test":
        return _run_self_test(argv[0], job_path=argv[2] if len(argv) > 2 else None)
    from .gui.app import main

    return main()


if __name__ == "__main__":
    raise SystemExit(run())
