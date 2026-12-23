"""Pixel-styled widgets that Qt style sheets cannot express on their own."""

from __future__ import annotations

import re

from PySide6.QtCore import QPointF, QRect, QSize, Qt, QTimer
from PySide6.QtGui import (
    QBrush,
    QColor,
    QFont,
    QIcon,
    QPainter,
    QPixmap,
    QSyntaxHighlighter,
    QTextCharFormat,
)
from PySide6.QtWidgets import (
    QAbstractButton,
    QFrame,
    QGraphicsDropShadowEffect,
    QLabel,
    QStyle,
    QStyledItemDelegate,
    QTreeWidget,
    QTreeWidgetItem,
    QWidget,
)

from ..converters.office_package import VARIANTS
from .theme import COLORS


# 16x16 pixel icons as (x, y, w, h) fills and cut-outs, one family for every button.
PIXEL_ICONS = {
    "folder": ([(1, 3, 5, 11), (6, 4, 1, 10), (7, 5, 8, 9)], []),
    "trash": ([(5, 1, 6, 2), (1, 3, 14, 2), (2, 6, 12, 9)], [(4, 8, 2, 5), (7, 8, 2, 5), (10, 8, 2, 5)]),
    "clear": ([(2, 2, 2, 2), (4, 4, 2, 2), (6, 6, 4, 4), (10, 4, 2, 2), (12, 2, 2, 2),
               (4, 10, 2, 2), (2, 12, 2, 2), (10, 10, 2, 2), (12, 12, 2, 2)], []),
    "convert": ([(1, 7, 9, 2), (8, 4, 2, 8), (10, 5, 2, 6), (12, 6, 2, 4), (14, 7, 1, 2)], []),
    "save": ([(1, 1, 12, 14), (13, 2, 1, 13), (14, 3, 1, 12)], [(4, 2, 7, 4), (4, 9, 8, 5)]),
    "copy": ([(2, 1, 9, 2), (2, 3, 2, 9), (5, 5, 9, 10)], [(7, 7, 5, 6)]),
    "drop": ([(7, 1, 2, 9), (4, 6, 8, 2), (5, 8, 6, 2), (6, 10, 4, 2), (2, 13, 12, 2)], []),
}


def pixel_icon(name: str, color: str) -> QIcon:
    """Draw a crisp 16 px pixel icon at 2x so it stays sharp on HiDPI screens."""
    fills, holes = PIXEL_ICONS[name]
    pixmap = QPixmap(32, 32)
    pixmap.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pixmap)
    painter.scale(2, 2)
    for x, y, w, h in fills:
        painter.fillRect(x, y, w, h, QColor(color))
    painter.setCompositionMode(QPainter.CompositionMode.CompositionMode_Clear)
    for x, y, w, h in holes:
        painter.fillRect(x, y, w, h, Qt.GlobalColor.transparent)
    painter.end()
    pixmap.setDevicePixelRatio(2)
    return QIcon(pixmap)


# 12x12 glyphs per document type, as (x, y, w, h, light) fills; dark fills use the tile colour.
_PAGE = [(2, 1, 7, 10, 1), (9, 3, 1, 8, 1), (3, 3, 5, 1, 0), (3, 5, 5, 1, 0), (3, 7, 4, 1, 0), (3, 9, 5, 1, 0)]
_ANGLES = [(3, 3, 1, 1, 1), (2, 4, 1, 1, 1), (1, 5, 1, 2, 1), (2, 7, 1, 1, 1), (3, 8, 1, 1, 1),
           (8, 3, 1, 1, 1), (9, 4, 1, 1, 1), (10, 5, 1, 2, 1), (9, 7, 1, 1, 1), (8, 8, 1, 1, 1)]
_HTML = _ANGLES + [(7, 2, 1, 2, 1), (6, 4, 1, 2, 1), (5, 6, 1, 2, 1), (4, 8, 1, 2, 1)]
FILE_TYPES = {
    # extension: (tile colour, light colour, glyph)
    ".txt": ("#6B624F", "#F0EADC", [(2, 1, 8, 10, 1), (3, 3, 6, 1, 0), (3, 5, 6, 1, 0), (3, 7, 4, 1, 0), (3, 9, 5, 1, 0)]),
    ".docx": ("#2F5C9E", "#E6EEF8", _PAGE),
    ".pdf": ("#9E2F2F", "#F6E4E0", [(2, 1, 7, 10, 1), (9, 3, 1, 8, 1), (3, 3, 4, 1, 0), (3, 5, 5, 1, 0),
                                    (1, 7, 10, 3, 0), (2, 8, 2, 1, 1), (5, 8, 2, 1, 1), (8, 8, 2, 1, 1)]),
    ".pptx": ("#B5612A", "#FBEBDD", [(1, 1, 10, 7, 1), (3, 5, 1, 2, 0), (5, 3, 1, 4, 0), (7, 4, 1, 3, 0),
                                     (5, 8, 2, 1, 1), (3, 9, 1, 2, 1), (8, 9, 1, 2, 1)]),
    ".xlsx": ("#2F7A4A", "#E2F3E7", [(1, 2, 10, 8, 1), (1, 4, 10, 1, 0), (1, 7, 10, 1, 0), (4, 2, 1, 8, 0), (7, 2, 1, 8, 0)]),
    ".csv": ("#2D7C78", "#E0F4F2", [(x, y, 3, 1, 1) for y in (2, 5, 8) for x in (1, 6)]
             + [(x, y + 1, 1, 1, 1) for y in (2, 5, 8) for x in (4, 9)]),
    ".html": ("#B5862A", "#FBF0D8", _HTML),
    ".htm": ("#8F6A22", "#FBF0D8", _HTML),
    ".odt": ("#3E7FA8", "#E4F1F8", _PAGE),
    ".epub": ("#7A3E5E", "#F6E6EE", [(1, 2, 4, 8, 1), (7, 2, 4, 8, 1), (5, 3, 2, 8, 1), (2, 4, 2, 1, 0), (2, 6, 2, 1, 0),
                                     (8, 4, 2, 1, 0), (8, 6, 2, 1, 0)]),
    ".json": ("#6A4A9E", "#EEE6F8", [(3, 1, 2, 1, 1), (2, 2, 1, 3, 1), (1, 5, 1, 2, 1), (2, 7, 1, 3, 1), (3, 10, 2, 1, 1),
                                     (7, 1, 2, 1, 1), (9, 2, 1, 3, 1), (10, 5, 1, 2, 1), (9, 7, 1, 3, 1), (7, 10, 2, 1, 1),
                                     (5, 4, 2, 1, 1), (5, 7, 2, 1, 1)]),
    ".xml": ("#4A5A6B", "#E4EAF0", _ANGLES + [(4, 4, 1, 1, 1), (6, 4, 1, 1, 1), (5, 5, 1, 2, 1), (4, 7, 1, 1, 1), (6, 7, 1, 1, 1)]),
    ".rtf": ("#7D5A44", "#F6EAE0", [(2, 1, 8, 10, 1), (5, 2, 2, 1, 0), (4, 3, 1, 5, 0), (7, 3, 1, 5, 0), (5, 5, 2, 1, 0),
                                    (3, 9, 6, 1, 0)]),
    ".eml": ("#5A5F9E", "#E9EAF8", [(1, 2, 10, 8, 1), (2, 3, 1, 1, 0), (3, 4, 1, 1, 0), (4, 5, 1, 1, 0), (5, 6, 2, 1, 0),
                                    (7, 5, 1, 1, 0), (8, 4, 1, 1, 0), (9, 3, 1, 1, 0)]),
    ".ipynb": ("#4F463C", "#F2B27A", [(3, 1, 8, 10, 1), (1, 2, 2, 1, 1), (1, 5, 2, 1, 1), (1, 8, 2, 1, 1), (5, 3, 1, 1, 0),
                                      (6, 4, 1, 1, 0), (5, 5, 1, 1, 0), (7, 5, 3, 1, 0), (5, 8, 5, 1, 0)]),
    ".png": ("#A2487A", "#FBE8F1", [(1, 1, 10, 10, 1), (2, 2, 8, 8, 0), (7, 3, 2, 2, 1), (4, 5, 1, 1, 1), (3, 6, 3, 1, 1),
                                    (2, 7, 5, 1, 1), (8, 7, 1, 1, 1), (2, 8, 8, 2, 1)]),
}
FILE_TYPES[".ods"] = ("#5E8F3A", "#ECF5E2", FILE_TYPES[".xlsx"][2])
FILE_TYPES[".odp"] = ("#A8703E", "#F8EBDD", FILE_TYPES[".pptx"][2])
FILE_TYPES.update({variant: FILE_TYPES[base] for variant, base in VARIANTS.items()})
FILE_TYPES.update({variant: FILE_TYPES[base] for base, variants in {
    ".docx": (".doc", ".dot"), ".pptx": (".ppt", ".pps", ".pot"), ".xlsx": (".xls", ".xlt", ".xlsb"),
    ".csv": (".tsv",), ".html": (".xhtml", ".mht", ".mhtml"), ".epub": (".fb2",), ".eml": (".msg",),
    ".png": (".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp", ".gif"),
}.items() for variant in variants})


def file_type_icon(extension: str) -> QIcon:
    """A 14 px bevelled tile with the document type glyph, drawn at 4x for HiDPI."""
    tile, light, glyph = FILE_TYPES.get(extension.lower(), FILE_TYPES[".txt"])
    pixmap = QPixmap(56, 56)
    pixmap.fill(QColor(COLORS["outline"]))
    painter = QPainter(pixmap)
    painter.scale(4, 4)
    painter.fillRect(1, 1, 12, 12, QColor(tile))
    painter.translate(1, 1)
    for x, y, w, h, is_light in glyph:
        painter.fillRect(x, y, w, h, QColor(light if is_light else tile))
    painter.end()
    pixmap.setDevicePixelRatio(2)
    return QIcon(pixmap)


class ProgressDelegate(QStyledItemDelegate):
    """Segmented pixel progress bar drawn from the row's status column."""

    STATUS_COLUMN = 3

    def __init__(self, parent=None):
        super().__init__(parent)
        self.phase = 0

    def paint(self, painter: QPainter, option, index) -> None:  # noqa: D401 - Qt override
        status = index.siblingAtColumn(self.STATUS_COLUMN).data() or ""
        bar = option.rect.adjusted(8, 0, -8, 0)
        bar.setTop(option.rect.center().y() - 6)
        bar.setHeight(12)
        painter.save()
        if option.state & QStyle.StateFlag.State_Selected:
            painter.fillRect(option.rect, QColor(COLORS["selection"]))
        painter.fillRect(bar, QColor(COLORS["outline"]))
        inner = bar.adjusted(2, 2, -2, -2)
        painter.fillRect(inner, QColor(COLORS["input"]))
        color = QColor(STATUS_COLORS.get(status, COLORS["muted_foreground"]))
        done = index.data(Qt.ItemDataRole.UserRole)
        if status == "Converting" and done:
            # The finished pages stay lit and the next segment blinks.
            filled = QRect(inner.topLeft(), QSize(int(inner.width() * done), inner.height()))
            filled.setRight(min(inner.right(), filled.right() + 8 * (self.phase % 8 < 4)))
        elif status == "Converting":
            # A short run of segments marches across until the first page is done.
            span = inner.width() // 3
            start = inner.left() + (self.phase * 4) % max(1, inner.width() + span) - span
            segment = QRect(max(start, inner.left()), inner.top(), 0, inner.height())
            segment.setRight(min(start + span, inner.right()))
            filled = segment if segment.width() > 0 else QRect()
        elif status in ("Pending", "Cancelled"):
            filled = QRect()
        else:
            filled = inner
        if not filled.isNull():
            for x in range(filled.left(), filled.right() + 1, 8):
                painter.fillRect(QRect(x, filled.top(), min(6, filled.right() - x + 1), filled.height()), color)
        painter.restore()

    def sizeHint(self, option, index) -> QSize:  # noqa: N802 - Qt override
        return QSize(96, 40)


class QueueTree(QTreeWidget):
    """File list that says what to do while it is still empty."""

    EMPTY_HINT = "No files yet.\nDrop documents or folders into the box above,\nor choose them there."

    def paintEvent(self, event) -> None:  # noqa: N802 - Qt override
        super().paintEvent(event)
        if self.topLevelItemCount():
            return
        painter = QPainter(self.viewport())
        painter.setPen(QColor(COLORS["dim_text"]))
        painter.drawText(self.viewport().rect(), Qt.AlignmentFlag.AlignCenter, self.EMPTY_HINT)
        painter.end()


class PixelBackground(QWidget):
    """Window background with a subtle 8 px checker dither."""

    def __init__(self, parent: QWidget | None = None):
        super().__init__(parent)
        tile = QPixmap(8, 8)
        tile.fill(QColor(COLORS["background"]))
        painter = QPainter(tile)
        painter.fillRect(0, 0, 4, 4, QColor(COLORS["dither"]))
        painter.fillRect(4, 4, 4, 4, QColor(COLORS["dither"]))
        painter.end()
        self._brush = QBrush(tile)

    def heightForWidth(self, width: int) -> int:  # noqa: N802 - Qt override
        """The height it needs; Qt gives the one it would like, and a small window scrolled without a reason."""
        return self.layout().minimumHeightForWidth(width)

    def paintEvent(self, event) -> None:  # noqa: N802 - Qt override
        painter = QPainter(self)
        painter.fillRect(event.rect(), self._brush)
        painter.end()


def add_press_shadow(button: QAbstractButton, offset: int = 4) -> None:
    """Give a button a hard pixel shadow that collapses while it is pressed."""
    shadow = QGraphicsDropShadowEffect(button)
    shadow.setBlurRadius(0)
    shadow.setColor(QColor(COLORS["shadow"]))
    shadow.setOffset(offset, offset)
    button.setGraphicsEffect(shadow)
    button.pressed.connect(lambda: shadow.setOffset(QPointF(1, 1)))
    button.released.connect(lambda: shadow.setOffset(QPointF(offset, offset)))


class PixelCard(QFrame):
    """Square card with a hard offset shadow and corner rivets."""

    SHADOW = 6
    BORDER = 3
    RIVET = 6

    def __init__(self, parent: QWidget | None = None):
        super().__init__(parent)
        self.setObjectName("pixelCard")
        # Reserve the shadow strip so child layouts never paint over it.
        self.setContentsMargins(0, 0, self.SHADOW, self.SHADOW)

    def border_color(self) -> str:
        return COLORS["border"]

    def surface_color(self) -> str:
        return COLORS["surface"]

    def paintEvent(self, event) -> None:  # noqa: N802 - Qt override
        painter = QPainter(self)
        body = self.rect().adjusted(0, 0, -self.SHADOW, -self.SHADOW)
        painter.fillRect(body.translated(self.SHADOW, self.SHADOW), QColor(COLORS["shadow"]))
        painter.fillRect(body, QColor(self.border_color()))
        inset = self.BORDER
        painter.fillRect(body.adjusted(inset, inset, -inset, -inset), QColor(self.surface_color()))
        accent = QColor(COLORS["primary"])
        painter.fillRect(QRect(body.left(), body.top(), self.RIVET, self.RIVET), accent)
        painter.fillRect(QRect(body.right() - self.RIVET + 1, body.top(), self.RIVET, self.RIVET), accent)
        painter.end()


class Toast(QLabel):
    """Short confirmation that pops up at the bottom of the window."""

    def __init__(self, parent: QWidget):
        super().__init__(parent)
        self.setObjectName("toast")
        self.setTextFormat(Qt.TextFormat.PlainText)
        self.setAccessibleName("Notification")
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.timeout.connect(self.hide)
        self.hide()

    def show_message(self, message: str, timeout_ms: int = 2600) -> None:
        self.setText(f"■  {message}")
        self.adjustSize()
        self.reposition()
        self.show()
        self.raise_()
        self._timer.start(timeout_ms)

    def reposition(self) -> None:
        parent = self.parentWidget()
        if parent is None:
            return
        width = min(self.sizeHint().width(), parent.width() - 32)
        self.resize(width, self.sizeHint().height())
        self.move((parent.width() - width) // 2, parent.height() - self.height() - 16)


STATUS_COLORS = {
    "Pending": COLORS["muted_foreground"],
    "Converting": COLORS["primary"],
    "Cancelled": COLORS["muted_foreground"],
    "Converted": COLORS["success_text"],
    "Converted with warnings": COLORS["warning_chip"],
    "Saved": COLORS["success"],
    "Failed": COLORS["danger"],
    "Save failed": COLORS["danger"],
}
FINAL_STATUSES = {"Saved", "Failed", "Save failed", "Converted with warnings"}


def set_status(item: QTreeWidgetItem, status: str, column: int = 3) -> None:
    """Colour a file status in the list; final states are also bold."""
    item.setText(column, status)
    item.setForeground(column, QBrush(QColor(STATUS_COLORS.get(status, COLORS["foreground"]))))
    font = item.font(column)
    font.setBold(status in FINAL_STATUSES)
    item.setFont(column, font)


class MarkdownHighlighter(QSyntaxHighlighter):
    """Light Markdown colouring for the read-only preview."""

    # Embedded data URIs can be tens of kilobytes; skip colouring them.
    MAX_LINE = 4000

    def __init__(self, document):
        super().__init__(document)

        def style(color: str, bold: bool = False, italic: bool = False) -> QTextCharFormat:
            fmt = QTextCharFormat()
            fmt.setForeground(QColor(color))
            if bold:
                fmt.setFontWeight(QFont.Weight.Bold)
            fmt.setFontItalic(italic)
            return fmt

        self.heading = style(COLORS["primary"], bold=True)
        self.rules = [
            (re.compile(r"^\|.*\|\s*$"), style(COLORS["table_text"])),
            (re.compile(r"\*\*[^*\n]+\*\*"), style(COLORS["strong_text"], bold=True)),
            (re.compile(r"(?<![*\w])\*[^*\n]+\*(?!\*)"), style(COLORS["muted_foreground"], italic=True)),
            (re.compile(r"\$\$?[^$\n]+\$\$?"), style(COLORS["math_text"])),
            (re.compile(r"!\[[^\]\n]*\]\[[^\]\n]*\]|!\[[^\]\n]*\]\([^)\n]*\)"), style(COLORS["success_text"])),
            (re.compile(r"`[^`\n]+`"), style(COLORS["math_text"])),
        ]
        self.dim = style(COLORS["dim_text"])
        self.list_item = style(COLORS["success_text"])
        self.label = style(COLORS["primary_hover"], bold=True)

    def highlightBlock(self, text: str) -> None:  # noqa: N802 - Qt override
        if len(text) > self.MAX_LINE or text.startswith("[hybrid-media-"):
            self.setFormat(0, len(text), self.dim)
            return
        if re.match(r"^#{1,6}\s", text):
            self.setFormat(0, len(text), self.heading)
            return
        if re.match(r"^\s*(?:\|\s*:?-{3,}:?\s*)+\|\s*$|^-{3,}\s*$|^<!--", text):
            self.setFormat(0, len(text), self.dim)
            return
        marker = re.match(r"^(\s*(?:[-*+]|\d+[.)]|[a-z][.)]|\[\d+\]|\d+(?:\.\d+)+\.?))\s", text)
        if marker:
            # The whole item reads as one unit; its label stands out.
            self.setFormat(0, len(text), self.list_item)
            self.setFormat(0, len(marker.group(1)), self.label)
        for pattern, fmt in self.rules:
            for match in pattern.finditer(text):
                self.setFormat(match.start(), match.end() - match.start(), fmt)
