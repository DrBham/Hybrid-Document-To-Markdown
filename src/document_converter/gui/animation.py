"""One clock for every effect: eight pictures a second, and only while something moves."""

from __future__ import annotations

import sys
from collections.abc import Callable

from PySide6.QtCore import QCoreApplication, QEvent, QObject, QTimer
from PySide6.QtWidgets import QWidget
from shiboken6 import isValid

FRAME_MILLISECONDS = 125


def windows_animations_on() -> bool:
    """Whether "Animation effects" is on in the settings of Windows."""
    if sys.platform != "win32":
        return True
    import ctypes

    on = ctypes.c_int(1)
    ctypes.windll.user32.SystemParametersInfoW(0x1042, 0, ctypes.byref(on), 0)  # SPI_GETCLIENTAREAANIMATION
    return bool(on.value)


class AnimationClock(QObject):
    """Moves every part that asked for it; stops with the last one, in calm, and while the window is out of sight."""

    def __init__(self) -> None:
        super().__init__(QCoreApplication.instance())
        self._calm = not windows_animations_on()
        self._steps: dict[Callable[[], bool], QWidget] = {}
        self._timer = QTimer(self, interval=FRAME_MILLISECONDS)
        self._timer.timeout.connect(self._tick)

    @property
    def calm(self) -> bool:
        return self._calm

    @property
    def running(self) -> bool:
        return self._timer.isActive()

    def run(self, widget: QWidget, step: Callable[[], bool]) -> None:
        """Call step eight times a second until it returns False. In calm nothing is called."""
        if self._calm or step in self._steps:
            return
        self._steps[step] = widget
        widget.window().installEventFilter(self)
        self._wind()

    def eventFilter(self, watched: QObject, event: QEvent) -> bool:
        if event.type() in (QEvent.Type.Show, QEvent.Type.Hide, QEvent.Type.WindowStateChange):
            QTimer.singleShot(0, self._wind)
        return False

    def _wind(self) -> None:
        self._steps = {step: widget for step, widget in self._steps.items() if isValid(widget)}
        seen = any(widget.isVisible() and not widget.window().isMinimized() for widget in self._steps.values())
        if seen != self._timer.isActive():
            self._timer.start() if seen else self._timer.stop()

    def _tick(self) -> None:
        for step, widget in list(self._steps.items()):
            if not isValid(widget) or not step():
                self._steps.pop(step, None)
        self._wind()


_clock: AnimationClock | None = None


def animation_clock() -> AnimationClock:
    """The only clock of the app."""
    global _clock
    if _clock is None:
        _clock = AnimationClock()
    return _clock
