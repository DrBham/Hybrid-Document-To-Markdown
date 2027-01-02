"""Pixel theme tokens, font loading, and Qt stylesheet."""

import sys
from pathlib import Path

from PySide6.QtGui import QFontDatabase


# A PyInstaller build unpacks bundled assets under sys._MEIPASS.
PROJECT_ROOT = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parents[3]))
APP_LOGO_PATH = PROJECT_ROOT / "assets" / "branding" / "app-logo.png"


COLORS = {
    "ink": "#0E0D0B", "shadow": "#0A0908", "bg": "#171614", "well": "#141311", "surface": "#211F1C",
    "raised": "#2E2A25", "hover": "#3C372F", "row_hover": "#26231E", "key_off": "#26231F",
    "line": "#4D4840", "line_light": "#6B624F",
    "text": "#D8D2C5", "strong": "#F0EADC", "muted": "#AAA294", "off": "#8F877A",
    "gold": "#F2BC4B", "gold_light": "#FDE3A2", "gold_deep": "#A8691F", "on_gold": "#171512",
    "green": "#A9CF88", "orange": "#F5B06C", "red": "#F09A86", "blue": "#86AAB8",
}

# For Windows' high-contrast mode: pure tones, every text at least 7:1 on every surface.
HIGH_CONTRAST = {
    **dict.fromkeys(("ink", "shadow", "bg", "well", "surface", "raised", "row_hover", "key_off", "on_gold"), "#000000"),
    **dict.fromkeys(("line", "line_light", "text", "strong", "muted", "off"), "#FFFFFF"),
    **dict.fromkeys(("gold", "gold_light", "gold_deep", "orange"), "#FFE14D"),
    "hover": "#003A75", "green": "#7DFF9B", "red": "#FFA08C", "blue": "#9ADCF5",
}


def high_contrast_on() -> bool:
    """Whether the user has switched on a contrast theme in Windows."""
    if sys.platform != "win32":
        return False
    import ctypes

    class HighContrast(ctypes.Structure):
        _fields_ = [("size", ctypes.c_uint32), ("flags", ctypes.c_uint32), ("scheme", ctypes.c_wchar_p)]

    state = HighContrast(size=ctypes.sizeof(HighContrast))
    return bool(ctypes.windll.user32.SystemParametersInfoW(0x42, state.size, ctypes.byref(state), 0) and state.flags & 1)


if high_contrast_on():
    COLORS.update(HIGH_CONTRAST)

FONT_FILES = ("PressStart2P-Regular.ttf", "VT323-Regular.ttf")


def load_theme_fonts() -> None:
    """Load the bundled OFL pixel fonts: Press Start 2P for titles, VT323 for text."""
    for name in FONT_FILES:
        font_path = PROJECT_ROOT / "assets" / "fonts" / name
        if font_path.exists():
            QFontDatabase.addApplicationFont(str(font_path))


C = COLORS

# Only what does not paint itself: the parts of the window do that in widgets.py, file_list.py, status_strip.py and result_panel.py.
APP_STYLESHEET = f"""
QMainWindow, QWidget#appRoot {{ background-color: {C["bg"]}; }}
QDialog, QMessageBox {{ background-color: {C["surface"]}; color: {C["text"]}; }}
QLabel {{ color: {C["text"]}; }}

QMenu {{ background-color: {C["surface"]}; border: 2px solid {C["line"]}; color: {C["text"]}; }}
QMenu::item {{ padding: 5px 20px; }}
QMenu::item:selected {{ background-color: {C["hover"]}; color: {C["strong"]}; }}
QMenu::item:disabled {{ color: {C["off"]}; }}

QScrollBar:vertical {{ background: #1C1A17; border: 0; width: 14px; margin: 0; }}
QScrollBar:horizontal {{ background: #1C1A17; border: 0; height: 14px; margin: 0; }}
QScrollBar::handle {{ background: {C["line_light"]}; margin: 2px; min-height: 32px; min-width: 32px; }}
QScrollBar::handle:hover {{ background: #8F8676; }}
QScrollBar::add-line, QScrollBar::sub-line {{ background: transparent; border: 0; height: 0; width: 0; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}
QAbstractScrollArea::corner {{ background: #1C1A17; }}

QToolTip {{ background-color: {C["text"]}; border: 2px solid {C["ink"]}; color: {C["on_gold"]}; padding: 4px 8px; }}
"""
