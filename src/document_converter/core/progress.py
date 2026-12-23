"""How far the running conversion is: the worker process passes it on, elsewhere nobody listens."""
from collections.abc import Callable
from contextlib import contextmanager

_listener: Callable[[int, int], None] | None = None
_latest = (0, 1)
_inner = False


def listen(callback: Callable[[int, int], None] | None) -> None:
    """Send every later report to ``callback(done, total)``; None stops that."""
    global _listener, _latest
    _listener, _latest = callback, (0, 1)


def report(done: int, total: int) -> None:
    """Say that ``done`` of ``total`` parts (pages, slides, sheets, chapters) are finished.

    A conversion that keeps reporting is never timed out, so report real steps only.
    """
    global _latest
    if not _inner:
        _latest = done, total
    if _listener is not None:
        _listener(*_latest)


def alive() -> None:
    """Repeat the last report from inside one long step; call it only where the work has moved on."""
    if _listener is not None:
        _listener(*_latest)


@contextmanager
def inside_a_part():
    """While a file inside the file converts, its steps keep the conversion alive but not the count moving."""
    global _inner
    before, _inner = _inner, True
    try:
        yield
    finally:
        _inner = before
