"""One clock for every effect: eight pictures a second, and only while something moves."""

from __future__ import annotations

import sys
from collections.abc import Callable

from PySide6.QtCore import QCoreApplication, QEvent, QObject, QSettings, QTimer, Signal
from PySide6.QtWidgets import QWidget
from shiboken6 import isValid

PICTURE_MS = 125


def windows_animates() -> bool:
    """Whether "Animation effects" is on in the settings of Windows."""
    if sys.platform != "win32":
        return True
    import ctypes

    on = ctypes.c_int(1)
    ctypes.windll.user32.SystemParametersInfoW(0x1042, 0, ctypes.byref(on), 0)  # SPI_GETCLIENTAREAANIMATION
    return bool(on.value)


class Clock(QObject):
    """Moves every part that asked for it; stops with the last one, in calm, and while the window is out of sight."""

    calm_changed = Signal(bool)

    def __init__(self) -> None:
        super().__init__(QCoreApplication.instance())
        saved = QSettings().value("window/calm")
        self._calm = not windows_animates() if saved is None else str(saved).lower() in ("true", "1")
        self._steps: dict[Callable[[], bool], QWidget] = {}
        self._timer = QTimer(self, interval=PICTURE_MS)
        self._timer.timeout.connect(self._tick)

    @property
    def calm(self) -> bool:
        return self._calm

    def set_calm(self, calm: bool) -> None:
        if calm == self._calm:
            return
        self._calm = calm
        QSettings().setValue("window/calm", calm)
        if calm:
            self._steps.clear()
        self._wind()
        self.calm_changed.emit(calm)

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


_clock: Clock | None = None


def clock() -> Clock:
    """The only clock of the app."""
    global _clock
    if _clock is None:
        _clock = Clock()
    return _clock
