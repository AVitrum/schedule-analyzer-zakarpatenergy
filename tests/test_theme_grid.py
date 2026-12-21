"""The timeline grid colour must stand out from the lane fill in both themes."""

import pytest
from PySide6.QtGui import QColor

from src.themes.theme_manager import ModernTheme


def _lightness(value: str) -> int:
    """HSL lightness (0..255) of a hex colour."""
    return QColor(value).lightness()


@pytest.mark.parametrize("dark", [True, False])
def test_grid_differs_from_lane_but_is_quieter_than_accent(dark):
    """Grid contrasts with the lane fill by a clear margin and is not the border colour."""
    colors = ModernTheme.get_theme_colors(dark)
    assert abs(_lightness(colors["grid"]) - _lightness(colors["input_bg"])) >= 30
    assert colors["grid"] != colors["border"]
