"""Pixel theme tokens, font loading, and Qt stylesheet."""

import sys
from pathlib import Path

from PySide6.QtGui import QFontDatabase


# A PyInstaller build unpacks bundled assets under sys._MEIPASS.
PROJECT_ROOT = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parents[3]))
APP_LOGO_PATH = PROJECT_ROOT / "assets" / "branding" / "app-logo.png"


COLORS = {
    "primary": "#B59A68",
    "primary_hover": "#C5AC7B",
    "primary_pressed": "#9C8457",
    "primary_light": "#D4BF91",
    "primary_dark": "#5E4F33",
    "accent": "#879285",
    "accent_hover": "#9AA497",
    "accent_pressed": "#747E72",
    "accent_light": "#B5BDB1",
    "accent_dark": "#4A5248",
    "background": "#171614",
    "dither": "#1F1D1A",
    "surface": "#211F1C",
    "surface_alt": "#2C2924",
    "surface_hover": "#39342C",
    "input": "#141311",
    "foreground": "#D8D2C5",
    "muted_foreground": "#AAA294",
    "dim_text": "#918979",
    "strong_text": "#F0EADC",
    "table_text": "#C8C1B3",
    "math_text": "#D7B98A",
    "border": "#4D4840",
    "border_hover": "#6B624F",
    "bevel_light": "#5A5348",
    "outline": "#0E0D0B",
    "shadow": "#0A0908",
    "danger": "#B07F6E",
    "success": "#87967D",
    "success_text": "#B9C2B5",
    "warning_chip": "#C9A54E",
    "ink": "#171512",
    "selection": "#413D36",
    "row_hover": "#342F27",
    "scroll": "#665F54",
    "scroll_hover": "#7A7163",
    "scroll_track": "#1C1A17",
    "drop_hover": "#29261F",
    "drop_active": "#302D24",
    "drop_idle": "#1A1816",
}


# For Windows' high-contrast mode: pure tones, every text at least 7:1 on every surface.
HIGH_CONTRAST = {
    **dict.fromkeys(("background", "dither", "surface", "surface_alt", "input", "ink", "outline", "shadow",
                     "scroll_track", "drop_hover", "drop_active", "drop_idle", "row_hover", "surface_hover"), "#000000"),
    **dict.fromkeys(("foreground", "muted_foreground", "dim_text", "strong_text", "table_text", "border",
                     "border_hover", "bevel_light", "accent_dark", "primary_dark", "scroll", "scroll_hover"), "#FFFFFF"),
    **dict.fromkeys(("primary", "primary_hover", "primary_pressed", "primary_light", "math_text", "warning_chip"), "#FFE14D"),
    **dict.fromkeys(("accent", "accent_hover", "accent_pressed", "accent_light", "success", "success_text"), "#7DFF9B"),
    "danger": "#FFA08C", "selection": "#003A75",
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

# Qt has no box-shadow, so pixel depth comes from two-tone 3 px bevels: light
# top/left and dark bottom/right. Pressing swaps them and nudges the label.
APP_STYLESHEET = f"""
QMainWindow {{
    background-color: {C["background"]};
}}

QDialog {{
    background-color: {C["surface"]};
}}

QMenu {{
    background-color: {C["surface_alt"]};
    border: 3px solid {C["outline"]};
}}

QMenu::item {{
    padding: 4px 20px;
}}

QMenu::item:selected {{
    background-color: {C["selection"]};
    color: {C["strong_text"]};
}}

QMenu::item:disabled {{
    color: {C["dim_text"]};
}}

QWidget {{
    color: {C["foreground"]};
    font-family: "VT323", "Consolas";
    font-size: 20px;
}}

QLabel#appTitle {{
    color: {C["primary"]};
    font-family: "Press Start 2P";
    font-size: 16px;
}}

QLabel#sectionTitle {{
    color: {C["primary"]};
    font-family: "Press Start 2P";
    font-size: 12px;
}}

QLabel#mutedText, QLabel#previewFile, QLabel#summaryLabel {{
    color: {C["muted_foreground"]};
}}

QLabel#statNumber {{
    font-family: "Press Start 2P";
    font-size: 16px;
}}

QWidget#statBlock {{
    border-left: 3px solid {C["surface_alt"]};
}}

QPushButton#formatButton {{
    background-color: transparent;
    border: 0;
    color: {C["muted_foreground"]};
    font-size: 8px;
    min-height: 26px;
    padding: 0 8px;
    text-align: left;
}}

QPushButton#formatButton:hover {{
    background-color: {C["row_hover"]};
    color: {C["strong_text"]};
}}

QPushButton#formatButton:checked {{
    background-color: {C["selection"]};
    color: {C["strong_text"]};
}}

QPushButton#formatButton:focus {{
    border-left: 3px solid {C["primary"]};
    padding-left: 5px;
}}

QTabWidget::pane {{
    border: 0;
}}

QTabBar {{
    qproperty-drawBase: 0;
}}

QTabBar::tab {{
    background-color: {C["surface"]};
    border: 3px solid {C["border"]};
    border-bottom: 0;
    color: {C["muted_foreground"]};
    font-family: "Press Start 2P";
    font-size: 8px;
    margin-right: 4px;
    padding: 10px 12px;
}}

QTabBar::tab:hover {{
    color: {C["strong_text"]};
}}

QTabBar::tab:selected {{
    background-color: {C["input"]};
    color: {C["primary"]};
}}

QTabBar::tab:selected:focus {{
    border-color: {C["primary"]};
}}

QFrame#errorBar {{
    background-color: {C["surface"]};
    border: 3px solid {C["danger"]};
}}

QLabel#errorBanner {{
    color: {C["strong_text"]};
}}

QLabel#toast {{
    background-color: {C["surface"]};
    border: 3px solid {C["accent"]};
    border-bottom-width: 6px;
    border-right-width: 6px;
    border-bottom-color: {C["shadow"]};
    border-right-color: {C["shadow"]};
    color: {C["foreground"]};
    font-size: 21px;
    padding: 8px 16px;
}}

QLabel#dropHint {{
    color: {C["muted_foreground"]};
    font-size: 18px;
}}

QLabel#mediaHelper {{
    color: {C["muted_foreground"]};
    font-size: 18px;
    padding-bottom: 2px;
}}

QPushButton {{
    background-color: {C["surface_alt"]};
    border-style: solid;
    border-width: 3px;
    border-color: {C["bevel_light"]} {C["outline"]} {C["outline"]} {C["bevel_light"]};
    border-radius: 0;
    color: {C["foreground"]};
    font-family: "Press Start 2P";
    font-size: 9px;
    min-height: 40px;
    padding: 0 16px;
}}

QPushButton:hover {{
    background-color: {C["surface_hover"]};
    color: {C["strong_text"]};
}}

QPushButton:pressed {{
    background-color: {C["selection"]};
    border-color: {C["outline"]} {C["bevel_light"]} {C["bevel_light"]} {C["outline"]};
    padding: 3px 13px 0 19px;
}}

QPushButton:focus {{
    outline: none;
    border-color: {C["strong_text"]};
}}

QPushButton:disabled {{
    background-color: #25231F;
    border-color: #39352F;
    color: #918979;
}}

QPushButton#primaryButton {{
    background-color: {C["primary"]};
    border-color: {C["primary_light"]} {C["primary_dark"]} {C["primary_dark"]} {C["primary_light"]};
    color: {C["ink"]};
}}

QPushButton#primaryButton:hover {{
    background-color: {C["primary_hover"]};
}}

QPushButton#primaryButton:pressed {{
    background-color: {C["primary_pressed"]};
    border-color: {C["primary_dark"]} {C["primary_light"]} {C["primary_light"]} {C["primary_dark"]};
}}

QPushButton#accentButton {{
    background-color: {C["accent"]};
    border-color: {C["accent_light"]} {C["accent_dark"]} {C["accent_dark"]} {C["accent_light"]};
    color: {C["ink"]};
}}

QPushButton#accentButton:hover {{
    background-color: {C["accent_hover"]};
}}

QPushButton#accentButton:pressed {{
    background-color: {C["accent_pressed"]};
    border-color: {C["accent_dark"]} {C["accent_light"]} {C["accent_light"]} {C["accent_dark"]};
}}

QPushButton#primaryButton:focus, QPushButton#accentButton:focus,
QPushButton#warningChip:focus, QPushButton#copiedButton:focus {{
    border-color: {C["strong_text"]};
}}

QPushButton#primaryButton:disabled, QPushButton#accentButton:disabled {{
    background-color: #25231F;
    border-color: #39352F;
    color: #918979;
}}

QPushButton#warningChip {{
    background-color: {C["warning_chip"]};
    border-color: #E2C77C #6E5A26 #6E5A26 #E2C77C;
    color: {C["ink"]};
    font-size: 8px;
    min-height: 30px;
    padding: 0 10px;
}}

QPushButton#warningChip:hover {{
    background-color: #D6B562;
}}

QPushButton#copiedButton {{
    background-color: {C["accent"]};
    border-color: {C["accent_light"]} {C["accent_dark"]} {C["accent_dark"]} {C["accent_light"]};
    color: {C["ink"]};
}}

QLineEdit, QPlainTextEdit, QTreeWidget, QComboBox {{
    background-color: {C["input"]};
    border: 3px solid {C["border"]};
    border-radius: 0;
    color: {C["foreground"]};
    selection-background-color: {C["primary"]};
    selection-color: {C["ink"]};
}}

QLineEdit {{
    min-height: 36px;
    padding: 0 10px;
}}

QComboBox {{
    min-height: 36px;
    padding: 0 10px;
}}

QLineEdit:hover, QComboBox:hover, QTreeWidget:hover, QPlainTextEdit:hover {{
    border-color: {C["border_hover"]};
}}

QComboBox::drop-down {{
    border: 0;
    width: 28px;
}}

QComboBox::down-arrow {{
    border-left: 5px solid {C["input"]};
    border-right: 5px solid {C["input"]};
    border-top: 6px solid {C["primary"]};
    height: 0;
    width: 0;
}}

QComboBox QAbstractItemView {{
    background-color: {C["surface_alt"]};
    border: 3px solid {C["outline"]};
    color: {C["foreground"]};
    selection-background-color: {C["selection"]};
    selection-color: {C["foreground"]};
    outline: 0;
}}

QLineEdit:focus, QPlainTextEdit:focus, QTreeWidget:focus, QComboBox:focus {{
    border-color: {C["primary"]};
}}

QPlainTextEdit {{
    font-family: "VT323", "Consolas";
    font-size: 21px;
    padding: 10px;
    placeholder-text-color: {C["muted_foreground"]};
}}

QTreeWidget {{
    alternate-background-color: #1C1A17;
    outline: 0;
}}

QTreeWidget::item {{
    min-height: 40px;
    padding: 2px 8px;
}}

QTreeWidget::item:focus {{
    border-bottom: 2px solid {C["primary"]};
}}

QTreeWidget::item:hover {{
    background-color: {C["row_hover"]};
}}

QTreeWidget::item:selected {{
    background-color: {C["selection"]};
    color: {C["strong_text"]};
}}

QHeaderView::section {{
    background-color: {C["surface_alt"]};
    border: 0;
    border-right: 3px solid {C["input"]};
    border-bottom: 3px solid {C["border"]};
    color: {C["primary"]};
    font-family: "Press Start 2P";
    font-size: 8px;
    padding: 8px 10px;
}}

QScrollBar:vertical {{
    background: {C["scroll_track"]};
    border: 0;
    width: 14px;
    margin: 0;
}}

QScrollBar:horizontal {{
    background: {C["scroll_track"]};
    border: 0;
    height: 14px;
    margin: 0;
}}

QScrollBar::handle:vertical, QScrollBar::handle:horizontal {{
    background: {C["scroll"]};
    border: 3px solid {C["scroll_track"]};
    border-radius: 0;
    min-height: 36px;
    min-width: 36px;
}}

QScrollBar::handle:vertical:hover, QScrollBar::handle:horizontal:hover {{
    background: {C["scroll_hover"]};
}}

QScrollBar::handle:vertical:pressed, QScrollBar::handle:horizontal:pressed {{
    background: {C["primary"]};
}}

QScrollBar::add-line, QScrollBar::sub-line {{
    background: transparent;
    border: 0;
    height: 0;
    width: 0;
}}

QScrollBar::add-page, QScrollBar::sub-page {{
    background: transparent;
}}

QAbstractScrollArea::corner {{
    background: {C["scroll_track"]};
}}

QProgressBar {{
    background-color: {C["input"]};
    border: 3px solid {C["outline"]};
    border-radius: 0;
    max-height: 20px;
    min-height: 20px;
    padding: 2px;
}}

QProgressBar::chunk {{
    background-color: {C["primary"]};
    width: 10px;
    margin-right: 3px;
}}

QSplitter::handle {{
    background-color: transparent;
    width: 8px;
}}

QSplitter::handle:hover {{
    background-color: {C["border"]};
}}

QStatusBar {{
    background-color: {C["input"]};
    border-top: 3px solid {C["border"]};
    color: {C["muted_foreground"]};
}}

QToolTip {{
    background-color: {C["foreground"]};
    border: 3px solid {C["outline"]};
    color: {C["ink"]};
    font-family: "VT323", "Consolas";
    font-size: 19px;
    padding: 4px 8px;
}}
"""
