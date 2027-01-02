"""The look of the whole app: folder of the assets, colours, fonts and the Qt stylesheet.

artwork.py gives the colours the names that the widgets use.
"""

import sys
from pathlib import Path

from PySide6.QtGui import QFontDatabase

# A PyInstaller build unpacks bundled assets under sys._MEIPASS.
PROJECT_ROOT = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parents[3]))
APP_LOGO_PATH = PROJECT_ROOT / "assets" / "branding" / "app-logo.png"

COLORS = {
    # outlines, shadows of panels, the window, sunken areas for lists and text, panels
    "ink": "#0E0D0B", "shadow": "#0A0908", "bg": "#171614", "well": "#141311", "surface": "#211F1C",
    # backgrounds of buttons, of what the mouse is over, and of buttons that are off
    "raised": "#2E2A25", "hover": "#3C372F", "row_hover": "#26231E", "key_off": "#26231F",
    # borders
    "line": "#4D4840", "line_light": "#6B624F",
    # text: usual, emphasized, less important, switched off
    "text": "#D8D2C5", "strong": "#F0EADC", "muted": "#AAA294", "off": "#8F877A",
    # titles and the main button: its background, light edge, dark edge and text
    "gold": "#F2BC4B", "gold_light": "#FDE3A2", "gold_deep": "#A8691F", "on_gold": "#171512",
    # states of files: converted, to check, failed; blue is for code
    "green": "#A9CF88", "orange": "#F5B06C", "red": "#F09A86", "blue": "#86AAB8",
}

# For a contrast theme of Windows: pure tones, every text has a contrast of at least 7:1 on every surface.
HIGH_CONTRAST = {
    **dict.fromkeys(("ink", "shadow", "bg", "well", "surface", "raised", "row_hover", "key_off", "on_gold"), "#000000"),
    **dict.fromkeys(("line", "line_light", "text", "strong", "muted", "off"), "#FFFFFF"),
    **dict.fromkeys(("gold", "gold_light", "gold_deep", "orange"), "#FFE14D"),
    "hover": "#003A75", "green": "#7DFF9B", "red": "#FFA08C", "blue": "#9ADCF5",
}

SPI_GETHIGHCONTRAST, HCF_HIGHCONTRASTON = 0x42, 1  # names of the Windows API


def is_high_contrast_on() -> bool:
    """Whether the user has switched on a contrast theme in Windows."""
    if sys.platform != "win32":
        return False
    import ctypes

    class HighContrast(ctypes.Structure):
        _fields_ = [("size", ctypes.c_uint32), ("flags", ctypes.c_uint32), ("scheme", ctypes.c_wchar_p)]

    state = HighContrast(size=ctypes.sizeof(HighContrast))
    is_known = ctypes.windll.user32.SystemParametersInfoW(SPI_GETHIGHCONTRAST, state.size, ctypes.byref(state), 0)
    return bool(is_known and state.flags & HCF_HIGHCONTRASTON)


if is_high_contrast_on():
    COLORS.update(HIGH_CONTRAST)

FONT_FILES = ("PressStart2P-Regular.ttf", "VT323-Regular.ttf")


def load_theme_fonts() -> None:
    """Load the bundled pixel fonts (Open Font License): Press Start 2P for titles, VT323 for text."""
    for name in FONT_FILES:
        font_path = PROJECT_ROOT / "assets" / "fonts" / name
        if font_path.exists():
            QFontDatabase.addApplicationFont(str(font_path))


# Only for what Qt paints. The widgets of the other modules in this folder paint themselves.
APP_STYLESHEET = f"""
QMainWindow, QWidget#appRoot {{ background-color: {COLORS["bg"]}; }}
QDialog, QMessageBox {{ background-color: {COLORS["surface"]}; color: {COLORS["text"]}; }}
QLabel {{ color: {COLORS["text"]}; }}

QMenu {{ background-color: {COLORS["surface"]}; border: 2px solid {COLORS["line"]}; color: {COLORS["text"]}; }}
QMenu::item {{ padding: 5px 20px; }}
QMenu::item:selected {{ background-color: {COLORS["hover"]}; color: {COLORS["strong"]}; }}
QMenu::item:disabled {{ color: {COLORS["off"]}; }}

QScrollBar:vertical {{ background: #1C1A17; border: 0; width: 14px; margin: 0; }}
QScrollBar:horizontal {{ background: #1C1A17; border: 0; height: 14px; margin: 0; }}
QScrollBar::handle {{ background: {COLORS["line_light"]}; margin: 2px; min-height: 32px; min-width: 32px; }}
QScrollBar::handle:hover {{ background: #8F8676; }}
QScrollBar::add-line, QScrollBar::sub-line {{ background: transparent; border: 0; height: 0; width: 0; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}
QAbstractScrollArea::corner {{ background: #1C1A17; }}

QToolTip {{
    background-color: {COLORS["text"]}; border: 2px solid {COLORS["ink"]}; color: {COLORS["on_gold"]}; padding: 4px 8px;
}}
"""
