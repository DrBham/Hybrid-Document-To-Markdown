"""How far the running conversion is. Parsers report here; only a worker process listens and passes it on to the app."""
from collections import Counter
from collections.abc import Callable
from contextlib import contextmanager

_listener: Callable[[int, int], None] | None = None
_last_report = (0, 1)
_is_inside_embedded_file = False
# What the files inside the running document have used so far of the limits that they all share.
shared_usage = Counter()


def listen(callback: Callable[[int, int], None] | None) -> None:
    """Send every later report to ``callback(done, total)``; None stops that."""
    global _listener, _last_report
    _listener, _last_report = callback, (0, 1)


def report(done: int, total: int) -> None:
    """Say that ``done`` of ``total`` parts (pages, slides, sheets, chapters) are finished.

    A conversion that keeps reporting is never timed out, so report real steps only.
    """
    global _last_report
    if not _is_inside_embedded_file:
        _last_report = done, total
    if _listener is not None:
        _listener(*_last_report)


def still_working() -> None:
    """Repeat the last report from inside one long step, so that it is not taken for a hung parser.

    Call it only where the work has moved on.
    """
    if _listener is not None:
        _listener(*_last_report)


def start_document() -> None:
    """Forget what the last document used; a file inside another document goes on with the numbers of that one."""
    if not _is_inside_embedded_file:
        shared_usage.clear()


@contextmanager
def inside_embedded_file():
    """While a file inside the document converts, its steps show that the work goes on, but do not change the count."""
    global _is_inside_embedded_file
    was_inside, _is_inside_embedded_file = _is_inside_embedded_file, True
    try:
        yield
    finally:
        _is_inside_embedded_file = was_inside
