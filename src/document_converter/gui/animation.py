"""One clock for every animation: eight pictures a second, and only while something moves."""

from __future__ import annotations

import sys
from collections.abc import Callable

from PySide6.QtCore import QCoreApplication, QEvent, QObject, QTimer
from PySide6.QtWidgets import QWidget
from shiboken6 import isValid

FRAME_MILLISECONDS = 125
SPI_GETCLIENTAREAANIMATION = 0x1042  # name of the Windows API


def are_windows_animations_on() -> bool:
    """Whether "Animation effects" is on in the settings of Windows."""
    if sys.platform != "win32":
        return True
    import ctypes

    is_on = ctypes.c_int(1)
    ctypes.windll.user32.SystemParametersInfoW(SPI_GETCLIENTAREAANIMATION, 0, ctypes.byref(is_on), 0)
    return bool(is_on.value)


class AnimationClock(QObject):
    """Calls the next step of every animation that runs.

    It stands still when none is left and while the window is out of sight. With reduced motion it never starts.
    """

    def __init__(self) -> None:
        super().__init__(QCoreApplication.instance())
        self._is_motion_reduced = not are_windows_animations_on()
        self._widget_by_step: dict[Callable[[], bool], QWidget] = {}
        self._timer = QTimer(self, interval=FRAME_MILLISECONDS)
        self._timer.timeout.connect(self._tick)

    @property
    def is_motion_reduced(self) -> bool:
        """Whether the user has switched the animations of Windows off: every picture shows the end at once."""
        return self._is_motion_reduced

    @property
    def is_running(self) -> bool:
        return self._timer.isActive()

    def run(self, widget: QWidget, step: Callable[[], bool]) -> None:
        """Call step eight times a second until it returns False; with reduced motion, never."""
        if self._is_motion_reduced or step in self._widget_by_step:
            return
        self._widget_by_step[step] = widget
        widget.window().installEventFilter(self)
        self._start_or_stop()

    def eventFilter(self, watched: QObject, event: QEvent) -> bool:
        if event.type() in (QEvent.Type.Show, QEvent.Type.Hide, QEvent.Type.WindowStateChange):
            QTimer.singleShot(0, self._start_or_stop)
        return False

    def _start_or_stop(self) -> None:
        """Let the timer run only while a part that moves is in sight."""
        self._widget_by_step = {step: widget for step, widget in self._widget_by_step.items() if isValid(widget)}
        is_in_sight = any(
            widget.isVisible() and not widget.window().isMinimized() for widget in self._widget_by_step.values())
        if is_in_sight and not self._timer.isActive():
            self._timer.start()
        elif not is_in_sight:
            self._timer.stop()

    def _tick(self) -> None:
        for step, widget in list(self._widget_by_step.items()):
            if not isValid(widget) or not step():
                self._widget_by_step.pop(step, None)
        self._start_or_stop()


_clock: AnimationClock | None = None


def animation_clock() -> AnimationClock:
    """The only clock of the app."""
    global _clock
    if _clock is None:
        _clock = AnimationClock()
    return _clock
