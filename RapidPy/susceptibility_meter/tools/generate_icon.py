"""Generate the susceptibility meter tile and Windows icon."""
from pathlib import Path
import sys

if sys.platform == "win32":
    import ctypes

    ctypes.windll.kernel32.SetErrorMode(0x8003)

from PySide6 import QtCore, QtGui

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
from rapidpy_common.app_icon import TileStyle, generate_icon_files


def draw_coil(painter: QtGui.QPainter, _size: float, stroke_scale: float) -> None:
    gold = QtGui.QColor("#f9d27a")
    painter.setPen(QtGui.QPen(gold, 34 * stroke_scale))
    painter.setBrush(QtCore.Qt.BrushStyle.NoBrush)
    meter = QtCore.QRectF(178, 247, 668, 524)
    painter.drawRoundedRect(meter, 90, 90)
    painter.setPen(QtGui.QPen(gold, 42 * stroke_scale))
    for top in (392, 465, 538):
        painter.drawEllipse(QtCore.QRectF(305, top, 414, 94))


if __name__ == "__main__":
    assets = Path(__file__).resolve().parents[1] / "assets"
    generate_icon_files(
        output_png=assets / "susceptibility_meter.png",
        output_ico=assets / "susceptibility_meter.ico",
        tile=TileStyle(start_color="#862037", end_color="#3c0d24"),
        glyph_drawer=draw_coil,
    )
