"""Checks of the committed application icon."""

import struct
from pathlib import Path

from PySide6.QtGui import QImage


ICON = Path(__file__).resolve().parent.parent / "assets" / "app.ico"


def test_icon_holds_expected_sizes_with_transparent_corners():
    """The .ico has exactly the nine sizes, each with a transparent corner."""
    data = ICON.read_bytes()
    count = struct.unpack_from("<H", data, 4)[0]
    sizes = []
    for index in range(count):
        entry = struct.unpack_from("<BBBBHHII", data, 6 + 16 * index)
        width, height, length, offset = entry[0] or 256, entry[1] or 256, entry[6], entry[7]
        image = QImage.fromData(data[offset:offset + length])
        assert (image.width(), image.height()) == (width, height)
        assert image.pixelColor(0, 0).alpha() == 0
        sizes.append(width)
    assert sorted(sizes) == [16, 20, 24, 32, 40, 48, 64, 128, 256]
