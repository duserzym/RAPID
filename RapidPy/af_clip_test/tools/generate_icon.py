from __future__ import annotations

import sys
from pathlib import Path

from PySide6 import QtCore, QtGui

RAPIDPY_ROOT = Path(__file__).resolve().parents[2]
if str(RAPIDPY_ROOT) not in sys.path:
    sys.path.insert(0, str(RAPIDPY_ROOT))

from rapidpy_common.app_icon import TileStyle, generate_icon_files, generate_icns, run_icon_cli

TILE = TileStyle(start_color="#7A0219", end_color="#41010D")
FILL_RATIO = 0.79
SMALL_FILL_RATIO = 0.84


def draw_glyph(painter: QtGui.QPainter, size: float, stroke_scale: float) -> None:
    pen = QtGui.QPen(QtGui.QColor("#FFF5E1"), 58.0 * stroke_scale)
    pen.setCapStyle(QtCore.Qt.PenCapStyle.RoundCap)
    pen.setJoinStyle(QtCore.Qt.PenJoinStyle.RoundJoin)
    painter.setPen(pen)
    painter.setBrush(QtCore.Qt.BrushStyle.NoBrush)

    path = QtGui.QPainterPath()
    path.moveTo(140, 646)
    path.cubicTo(250, 200, 360, 200, 470, 646)
    path.lineTo(540, 646)
    path.cubicTo(650, 200, 760, 200, 884, 646)
    painter.drawPath(path)

    clip_pen = QtGui.QPen(QtGui.QColor("#FFD166"), 46.0 * stroke_scale)
    clip_pen.setCapStyle(QtCore.Qt.PenCapStyle.RoundCap)
    painter.setPen(clip_pen)
    painter.drawLine(246, 326, 436, 326)
    painter.drawLine(592, 326, 782, 326)
    painter.drawLine(246, 728, 436, 728)
    painter.drawLine(592, 728, 782, 728)

    marker_pen = QtGui.QPen(QtGui.QColor("#FFF5E1"), 24.0 * stroke_scale)
    marker_pen.setCapStyle(QtCore.Qt.PenCapStyle.RoundCap)
    painter.setPen(marker_pen)
    painter.drawLine(510, 180, 510, 844)


def draw_icon(output_png: Path, output_ico: Path) -> None:
    generate_icon_files(
        output_png=output_png,
        output_ico=output_ico,
        tile=TILE,
        glyph_drawer=draw_glyph,
        fill_ratio=FILL_RATIO,
        small_fill_ratio=SMALL_FILL_RATIO,
    )


def main() -> int:
    root = Path(__file__).resolve().parent.parent
    return run_icon_cli(
        output_png=root / "assets" / "af_clip_test_icon.png",
        output_ico=root / "assets" / "af_clip_test_icon.ico",
        output_icns=root / "assets" / "af_clip_test_icon.icns",
        iconset_name="af_clip_test",
        tile=TILE,
        glyph_drawer=draw_glyph,
        fill_ratio=FILL_RATIO,
        small_fill_ratio=SMALL_FILL_RATIO,
    )


if __name__ == "__main__":
    raise SystemExit(main())
