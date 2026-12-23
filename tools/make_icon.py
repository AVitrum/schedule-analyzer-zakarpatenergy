"""Render assets/app.ico from the SVG sources."""

import struct
from pathlib import Path

from PySide6.QtCore import QBuffer, QByteArray, QIODevice, Qt
from PySide6.QtGui import QImage, QPainter
from PySide6.QtSvg import QSvgRenderer


ASSETS = Path(__file__).resolve().parent.parent / "assets"
SOURCES = {
    "icon-small.svg": (16, 20, 24),
    "icon.svg": (32, 40, 48, 64, 128, 256),
}


def render_png(renderer: QSvgRenderer, size: int) -> bytes:
    """Render the SVG directly at the given size onto a transparent PNG."""
    image = QImage(size, size, QImage.Format.Format_ARGB32_Premultiplied)
    image.fill(Qt.GlobalColor.transparent)
    painter = QPainter(image)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    renderer.render(painter)
    painter.end()
    data = QByteArray()
    buffer = QBuffer(data)
    buffer.open(QIODevice.OpenModeFlag.WriteOnly)
    if not image.save(buffer, "PNG"):
        raise RuntimeError(f"cannot encode the {size} px image")
    return data.data()


def build_ico(images: list) -> bytes:
    """Pack (size, PNG bytes) pairs into an ICO file, keeping each image as is."""
    header = struct.pack("<HHH", 0, 1, len(images))
    offset = len(header) + 16 * len(images)
    entries = []
    for size, png in images:
        # The format stores 256 as 0.
        side = size % 256
        entries.append(struct.pack("<BBBBHHII", side, side, 0, 0, 1, 32, len(png), offset))
        offset += len(png)
    return header + b"".join(entries) + b"".join(png for _, png in images)


def main() -> None:
    """Write assets/app.ico."""
    images = []
    for name, sizes in SOURCES.items():
        renderer = QSvgRenderer(str(ASSETS / name))
        if not renderer.isValid():
            raise RuntimeError(f"cannot read {name}")
        images += [(size, render_png(renderer, size)) for size in sizes]
    (ASSETS / "app.ico").write_bytes(build_ico(images))


if __name__ == "__main__":
    main()
