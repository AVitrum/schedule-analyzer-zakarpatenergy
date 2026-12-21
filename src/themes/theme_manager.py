"""
Theme management module for system theme detection and color schemes.

Provides automatic detection of system theme (dark/light) across different
operating systems and returns appropriate color schemes for the UI.
"""

import sys
import subprocess
from typing import Dict


class ModernTheme:
    """Theme manager for automatic system theme detection and color schemes."""

    @staticmethod
    def detect_system_theme() -> bool:
        """
        Detect if the system is using dark theme.

        Supports macOS, Windows, and Linux (GNOME) theme detection.

        Returns:
            True if dark theme is detected, False otherwise
        """
        try:
            if sys.platform == "darwin":
                return ModernTheme._detect_macos_theme()
            elif sys.platform == "win32":
                return ModernTheme._detect_windows_theme()
            elif sys.platform.startswith("linux"):
                return ModernTheme._detect_linux_theme()
        except Exception:
            pass

        return False

    @staticmethod
    def _detect_macos_theme() -> bool:
        """
        Detect dark theme on macOS.

        Returns:
            True if dark mode is enabled
        """
        try:
            result = subprocess.run(
                ['defaults', 'read', '-g', 'AppleInterfaceStyle'],
                capture_output=True,
                text=True,
                timeout=1
            )
            return result.returncode == 0 and 'Dark' in result.stdout
        except (subprocess.TimeoutExpired, FileNotFoundError):
            return False

    @staticmethod
    def _detect_windows_theme() -> bool:
        """
        Detect dark theme on Windows.

        Returns:
            True if dark mode is enabled
        """
        try:
            import winreg
            registry = winreg.ConnectRegistry(None, winreg.HKEY_CURRENT_USER)
            key = winreg.OpenKey(
                registry,
                r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"
            )
            value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
            winreg.CloseKey(key)
            return value == 0
        except Exception:
            return False

    @staticmethod
    def _detect_linux_theme() -> bool:
        """
        Detect dark theme on Linux (GNOME).

        Returns:
            True if dark theme is enabled
        """
        try:
            result = subprocess.run(
                ['gsettings', 'get', 'org.gnome.desktop.interface', 'gtk-theme'],
                capture_output=True,
                text=True,
                timeout=1
            )
            if result.returncode == 0:
                theme = result.stdout.lower()
                return 'dark' in theme
        except (subprocess.TimeoutExpired, FileNotFoundError):
            pass
        return False
    
    @staticmethod
    def get_theme_colors(dark_mode: bool = False) -> Dict[str, str]:
        """
        Get color scheme based on theme mode.

        Args:
            dark_mode: Whether to return dark mode colors

        Returns:
            Dictionary with color scheme keys and hex color values
        """
        if dark_mode:
            return {
                'bg': '#1e1e1e',
                'fg': '#e0e0e0',
                'secondary_bg': '#2d2d2d',
                'input_bg': '#3c3c3c',
                'input_fg': '#ffffff',
                'button_bg': '#0e639c',
                'button_hover': '#1177bb',
                'button_fg': '#ffffff',
                'secondary_button_bg': '#2d2d2d',
                'secondary_button_hover': '#3d3d3d',
                'secondary_button_border': '#6a6a6a',
                'accent': '#0e639c',
                'border': '#3c3c3c',
                'grid': '#5c5c5c',
                'text_secondary': '#a0a0a0',
                'success': '#4ec9b0',
                'error': '#f48771',
                'warning': '#ce9178'
            }
        else:
            return {
                'bg': '#f5f5f5',
                'fg': '#2c2c2c',
                'secondary_bg': '#ffffff',
                'input_bg': '#ffffff',
                'input_fg': '#000000',
                'button_bg': '#0078d4',
                'button_hover': '#106ebe',
                'button_fg': '#ffffff',
                'secondary_button_bg': '#ffffff',
                'secondary_button_hover': '#e5eef8',
                'secondary_button_border': '#a0a0a0',
                'accent': '#0078d4',
                'border': '#d0d0d0',
                'grid': '#c4c4c4',
                'text_secondary': '#707070',
                'success': '#107c10',
                'error': '#d13438',
                'warning': '#ca5010'
            }


def build_stylesheet(colors: Dict[str, str]) -> str:
    """
    Build a Qt stylesheet from a colour scheme.

    Args:
        colors: Dictionary returned by ModernTheme.get_theme_colors

    Returns:
        Stylesheet text applied to the whole application
    """
    return f"""
QWidget {{ background-color: {colors['bg']}; color: {colors['fg']}; font-size: 10pt; }}
QLabel#hint {{ color: {colors['text_secondary']}; }}
QLabel#result {{ background-color: {colors['secondary_bg']}; border: 1px solid {colors['border']};
    border-radius: 6px; padding: 12px; font-size: 13pt; }}
QLineEdit, QDateEdit, QComboBox, QTableWidget {{ background-color: {colors['input_bg']};
    color: {colors['input_fg']}; border: 1px solid {colors['border']}; border-radius: 4px; padding: 4px; }}
QComboBox QAbstractItemView {{ background-color: {colors['input_bg']}; color: {colors['input_fg']};
    selection-background-color: {colors['accent']}; }}
QCalendarWidget QWidget {{ background-color: {colors['input_bg']}; color: {colors['input_fg']}; }}
QHeaderView::section {{ background-color: {colors['secondary_bg']}; color: {colors['fg']};
    border: 1px solid {colors['border']}; padding: 4px; }}
QTableWidget::item:selected {{ background-color: {colors['accent']}; color: {colors['button_fg']}; }}
QPushButton {{ background-color: {colors['secondary_button_bg']}; color: {colors['fg']};
    border: 1px solid {colors['secondary_button_border']}; border-radius: 4px; padding: 5px 13px; }}
QPushButton:hover {{ background-color: {colors['secondary_button_hover']}; }}
QPushButton:focus {{ border: 2px solid {colors['accent']}; padding: 4px 12px; }}
QPushButton:disabled {{ background-color: {colors['bg']}; color: {colors['text_secondary']};
    border: 1px solid {colors['border']}; }}
QPushButton#primary {{ background-color: {colors['button_bg']}; color: {colors['button_fg']};
    border: 1px solid {colors['button_bg']}; }}
QPushButton#primary:hover {{ background-color: {colors['button_hover']}; }}
QPushButton#primary:focus {{ border: 2px solid {colors['fg']}; padding: 4px 12px; }}
QPushButton#primary:disabled {{ background-color: {colors['border']}; color: {colors['text_secondary']};
    border: 1px solid {colors['border']}; }}
QTabWidget::pane {{ border: 1px solid {colors['border']}; }}
QTabBar::tab {{ background-color: {colors['secondary_bg']}; color: {colors['fg']}; padding: 6px 14px; }}
QTabBar::tab:selected {{ background-color: {colors['accent']}; color: {colors['button_fg']}; }}
QStatusBar {{ color: {colors['text_secondary']}; }}
"""
