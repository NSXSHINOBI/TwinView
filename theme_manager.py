"""
theme_manager.py
================
Detects the Windows 11 system colour scheme (dark / light) in real time and
applies a matching Windows 11-style palette + stylesheet to a Qt application.

It reads the registry key:
    HKCU\\Software\\Microsoft\\Windows\\CurrentVersion\\Themes\\Personalize
        AppsUseLightTheme   (0 = dark, 1 = light)

A QTimer poll re-checks the registry every 2 seconds so the windows flip theme
live when the user toggles the Windows theme.
"""

from __future__ import annotations

import sys

from PyQt6.QtCore import QObject, QTimer, pyqtSignal
from PyQt6.QtGui import QColor, QPalette
from PyQt6.QtWidgets import QApplication


def _read_windows_light_theme() -> bool | None:
    """Return True if Windows apps are in light mode, False if dark,
    None if it cannot be determined (non-Windows / no registry)."""
    if sys.platform != "win32":
        return None
    try:
        import winreg  # type: ignore
    except Exception:
        return None
    try:
        key = winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize",
        )
        value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
        winreg.CloseKey(key)
        return value == 1
    except Exception:
        return None


# Windows 11 Fluent colour tokens (approximate)
DARK_PALETTE = {
    "bg": "#1F1F1F",
    "bg_alt": "#2B2B2B",
    "bg_hover": "#323232",
    "bg_active": "#2C2C2C",
    "border": "#3F3F3F",
    "text": "#FFFFFF",
    "text_dim": "#C7C7C7",
    "accent": "#4CC2FF",
    "accent_text": "#000000",
    "menu": "#2B2B2B",
    "selection": "#3A3A3A",
}

LIGHT_PALETTE = {
    "bg": "#FFFFFF",
    "bg_alt": "#FAFAFA",
    "bg_hover": "#F0F0F0",
    "bg_active": "#EAEAEA",
    "border": "#E5E5E5",
    "text": "#1A1A1A",
    "text_dim": "#5B5B5B",
    "accent": "#005FB8",
    "accent_text": "#FFFFFF",
    "menu": "#F9F9F9",
    "selection": "#CCE4F7",
}


def _stylesheet(p: dict) -> str:
    """Build a Windows 11 Fluent-ish QSS stylesheet from a palette dict."""
    return f"""
    QWidget {{
        background-color: {p['bg']};
        color: {p['text']};
        font-family: "Segoe UI Variable", "Segoe UI", sans-serif;
        font-size: 9pt;
    }}
    QPlainTextEdit, QTextEdit {{
        background-color: {p['bg']};
        color: {p['text']};
        border: none;
        selection-background-color: {p['accent']};
        selection-color: {p['accent_text']};
        padding: 8px;
    }}
    QMenuBar {{
        background-color: {p['bg']};
        color: {p['text']};
        border-bottom: 1px solid {p['border']};
        padding: 2px;
    }}
    QMenuBar::item {{
        background: transparent;
        padding: 4px 10px;
        border-radius: 4px;
    }}
    QMenuBar::item:selected {{
        background-color: {p['bg_hover']};
    }}
    QMenuBar::item:pressed {{
        background-color: {p['bg_active']};
    }}
    QMenu {{
        background-color: {p['menu']};
        color: {p['text']};
        border: 1px solid {p['border']};
        border-radius: 6px;
        padding: 4px;
    }}
    QMenu::item {{
        padding: 6px 28px 6px 12px;
        border-radius: 4px;
    }}
    QMenu::item:selected {{
        background-color: {p['bg_hover']};
    }}
    QMenu::separator {{
        height: 1px;
        background: {p['border']};
        margin: 4px 8px;
    }}
    QStatusBar {{
        background-color: {p['bg']};
        color: {p['text_dim']};
        border-top: 1px solid {p['border']};
    }}
    QStatusBar::item {{ border: none; }}
    QLabel {{ background: transparent; }}
    QPushButton {{
        background-color: {p['bg_alt']};
        color: {p['text']};
        border: 1px solid {p['border']};
        border-radius: 4px;
        padding: 6px 14px;
    }}
    QPushButton:hover {{
        background-color: {p['bg_hover']};
    }}
    QPushButton:pressed {{
        background-color: {p['bg_active']};
    }}
    QPushButton:default {{
        background-color: {p['accent']};
        color: {p['accent_text']};
        border: none;
    }}
    QLineEdit, QComboBox {{
        background-color: {p['bg_alt']};
        color: {p['text']};
        border: 1px solid {p['border']};
        border-radius: 4px;
        padding: 5px 8px;
    }}
    QLineEdit:focus, QComboBox:focus {{
        border: 1px solid {p['accent']};
    }}
    QCheckBox {{ background: transparent; }}
    QCheckBox::indicator {{
        width: 16px; height: 16px;
        border: 1px solid {p['border']};
        border-radius: 3px;
        background: {p['bg_alt']};
    }}
    QCheckBox::indicator:checked {{
        background-color: {p['accent']};
        border: 1px solid {p['accent']};
    }}
    QToolBar {{
        background-color: {p['bg']};
        border-bottom: 1px solid {p['border']};
        spacing: 4px;
        padding: 4px;
    }}
    QToolButton {{
        background: transparent;
        border: none;
        border-radius: 4px;
        padding: 5px 8px;
        color: {p['text']};
    }}
    QToolButton:hover {{ background-color: {p['bg_hover']}; }}
    QToolButton:pressed {{ background-color: {p['bg_active']}; }}
    QToolButton:checked {{ background-color: {p['bg_active']}; }}
    QScrollBar:vertical {{
        background: transparent; width: 12px; margin: 0;
    }}
    QScrollBar::handle:vertical {{
        background: {p['border']}; border-radius: 5px; min-height: 24px; margin: 2px;
    }}
    QScrollBar::handle:vertical:hover {{ background: {p['text_dim']}; }}
    QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0; }}
    QScrollBar:horizontal {{
        background: transparent; height: 12px; margin: 0;
    }}
    QScrollBar::handle:horizontal {{
        background: {p['border']}; border-radius: 5px; min-width: 24px; margin: 2px;
    }}
    QScrollBar::handle:horizontal:hover {{ background: {p['text_dim']}; }}
    QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{ width: 0; }}
    QInputDialog, QDialog {{
        background-color: {p['bg']};
    }}
    QGroupBox {{
        border: 1px solid {p['border']};
        border-radius: 6px;
        margin-top: 10px;
        padding-top: 8px;
    }}
    QGroupBox::title {{
        subcontrol-origin: margin;
        left: 10px;
        padding: 0 4px;
    }}
    """


class ThemeManager(QObject):
    """Watches the Windows theme and applies it app-wide."""

    theme_changed = pyqtSignal(bool)  # True = light, False = dark

    def __init__(self, app: QApplication) -> None:
        super().__init__()
        self.app = app
        self._is_light: bool | None = None
        # Poll the registry every 2s (cheap; only on Windows).
        self._timer = QTimer(self)
        self._timer.timeout.connect(self._refresh)
        self._timer.start(2000)
        self._refresh()

    def is_light(self) -> bool:
        if self._is_light is None:
            return True
        return self._is_light

    def palette(self) -> dict:
        return LIGHT_PALETTE if self.is_light() else DARK_PALETTE

    def _refresh(self) -> None:
        light = _read_windows_light_theme()
        if light is None:
            light = True  # default to light on non-Windows
        if light != self._is_light:
            self._is_light = light
            self.apply()
            self.theme_changed.emit(light)

    def apply(self) -> None:
        p = self.palette()
        # Set palette (for native widgets that ignore QSS)
        pal = QPalette()
        pal.setColor(QPalette.ColorRole.Window, QColor(p["bg"]))
        pal.setColor(QPalette.ColorRole.Base, QColor(p["bg"]))
        pal.setColor(QPalette.ColorRole.Text, QColor(p["text"]))
        pal.setColor(QPalette.ColorRole.WindowText, QColor(p["text"]))
        pal.setColor(QPalette.ColorRole.Highlight, QColor(p["accent"]))
        pal.setColor(QPalette.ColorRole.HighlightedText, QColor(p["accent_text"]))
        pal.setColor(QPalette.ColorRole.Button, QColor(p["bg_alt"]))
        pal.setColor(QPalette.ColorRole.ButtonText, QColor(p["text"]))
        pal.setColor(QPalette.ColorRole.ToolTipBase, QColor(p["bg_alt"]))
        pal.setColor(QPalette.ColorRole.ToolTipText, QColor(p["text"]))
        self.app.setPalette(pal)
        self.app.setStyleSheet(_stylesheet(p))
