from __future__ import annotations

import math
import sys
from pathlib import Path

from PySide6 import QtCore, QtGui

RAPIDPY_ROOT = Path(__file__).resolve().parents[2]
if str(RAPIDPY_ROOT) not in sys.path:
    sys.path.insert(0, str(RAPIDPY_ROOT))

from rapidpy_common.app_icon import TileStyle, generate_icon_files, generate_icns, run_icon_cli

TILE = TileStyle(start_color="#435766", end_color="#243745")
FILL_RATIO = 0.78
SMALL_FILL_RATIO = 0.83


def _gear_path(center: QtCore.QPointF, inner_r: float, outer_r: float, tooth_count: int) -> QtGui.QPainterPath:
    path = QtGui.QPainterPath()
    angle_step = math.tau / tooth_count
    tooth_half = angle_step * 0.24

    for index in range(tooth_count):
        angle = -math.pi / 2 + index * angle_step
        points = [
            QtCore.QPointF(center.x() + math.cos(angle - tooth_half * 1.45) * inner_r, center.y() + math.sin(angle - tooth_half * 1.45) * inner_r),
            QtCore.QPointF(center.x() + math.cos(angle - tooth_half) * outer_r, center.y() + math.sin(angle - tooth_half) * outer_r),
            QtCore.QPointF(center.x() + math.cos(angle + tooth_half) * outer_r, center.y() + math.sin(angle + tooth_half) * outer_r),
            QtCore.QPointF(center.x() + math.cos(angle + tooth_half * 1.45) * inner_r, center.y() + math.sin(angle + tooth_half * 1.45) * inner_r),
        ]
        if index == 0:
            path.moveTo(points[0])
        for point in points[1:]:
            path.lineTo(point)
    path.closeSubpath()

    inner_hole = QtGui.QPainterPath()
    inner_hole.addEllipse(center, inner_r * 0.42, inner_r * 0.42)
    return path.subtracted(inner_hole)


def draw_glyph(painter: QtGui.QPainter, size: float, stroke_scale: float) -> None:
    title_font = QtGui.QFont("Consolas", 116)
    title_font.setBold(True)
    title_font.setLetterSpacing(QtGui.QFont.SpacingType.PercentageSpacing, 108)
    painter.setFont(title_font)
    painter.setPen(QtGui.QColor("#f4ede0"))
    painter.drawText(
        QtCore.QRectF(0, 96, size, 122),
        QtCore.Qt.AlignmentFlag.AlignHCenter | QtCore.Qt.AlignmentFlag.AlignVCenter,
        "INI",
    )

    # Sheet behind the gear.
    sheet = QtCore.QRectF(170, 236, 474, 592)
    painter.setPen(QtCore.Qt.PenStyle.NoPen)
    painter.setBrush(QtGui.QColor("#050505"))
    painter.drawRoundedRect(sheet, 66, 66)
    border = 27.0 * min(1.15, 0.88 + 0.12 * stroke_scale)
    inner_sheet = sheet.adjusted(border, border, -border, -border)
    painter.setBrush(QtGui.QColor("#f7f1e7"))
    painter.drawRoundedRect(inner_sheet, 46, 46)

    line_pen = QtGui.QPen(QtGui.QColor("#b8aa94"), 19.0 * stroke_scale)
    line_pen.setCapStyle(QtCore.Qt.PenCapStyle.RoundCap)
    painter.setPen(line_pen)
    for y_pos in (362, 452, 542, 632):
        painter.drawLine(268, y_pos, 536, y_pos)

    # Classic metallic gear in matching RapidPy palette.
    center = QtCore.QPointF(674, 638)
    gear = _gear_path(center, 134, 194, 10)
    metal_gradient = QtGui.QLinearGradient(center.x() - 135, center.y() - 135, center.x() + 135, center.y() + 135)
    metal_gradient.setColorAt(0.0, QtGui.QColor("#efede8"))
    metal_gradient.setColorAt(0.5, QtGui.QColor("#d8d7d2"))
    metal_gradient.setColorAt(1.0, QtGui.QColor("#c4c6ca"))
    painter.setPen(QtGui.QPen(QtGui.QColor("#5b6470"), 12.0 * stroke_scale))
    painter.setBrush(metal_gradient)
    painter.drawPath(gear)

    painter.setPen(QtCore.Qt.PenStyle.NoPen)
    painter.setBrush(QtGui.QColor("#7a0219"))
    painter.drawEllipse(center, 50, 50)
    painter.setBrush(QtGui.QColor("#ffca3a"))
    painter.drawEllipse(center, 20, 20)


def draw_icon(output_png: Path, output_ico: Path) -> None:
    generate_icon_files(
        output_png=output_png,
        output_ico=output_ico,
        tile=TILE,
        glyph_drawer=draw_glyph,
        fill_ratio=FILL_RATIO,
        small_fill_ratio=SMALL_FILL_RATIO,
        optical_strength=0.0,
        optical_offset=(0.0, 0.008),
    )


def main() -> int:
    root = Path(__file__).resolve().parent.parent
    return run_icon_cli(
        output_png=root / "assets" / "settings_editor_icon.png",
        output_ico=root / "assets" / "settings_editor_icon.ico",
        output_icns=root / "assets" / "settings_editor_icon.icns",
        iconset_name="settings_editor",
        tile=TILE,
        glyph_drawer=draw_glyph,
        fill_ratio=FILL_RATIO,
        small_fill_ratio=SMALL_FILL_RATIO,
        optical_strength=0.0,
        optical_offset=(0.0, 0.008),
    )


if __name__ == "__main__":
    raise SystemExit(main())
