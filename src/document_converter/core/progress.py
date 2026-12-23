"""How far the running conversion is: the worker process passes it on, elsewhere nobody listens."""
from collections.abc import Callable

_listener: Callable[[int, int], None] | None = None


def listen(callback: Callable[[int, int], None] | None) -> None:
    """Send every later report to ``callback(done, total)``; None stops that."""
    global _listener
    _listener = callback


def report(done: int, total: int) -> None:
    """Say that ``done`` of ``total`` parts (pages, slides, sheets, chapters) are finished.

    A conversion that keeps reporting is never timed out, so report real steps only.
    """
    if _listener is not None:
        _listener(done, total)
