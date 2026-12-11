from __future__ import annotations

import sys
from pathlib import Path

from PySide6 import QtCore, QtGui

RAPIDPY_ROOT = Path(__file__).resolve().parents[2]
if str(RAPIDPY_ROOT) not in sys.path:
    sys.path.insert(0, str(RAPIDPY_ROOT))

from rapidpy_common.app_icon import TileStyle, generate_icon_files, generate_icns, run_icon_cli

TILE = TileStyle(start_color="#204668", end_color="#112c44")
FILL_RATIO = 0.78
SMALL_FILL_RATIO = 0.83


def draw_glyph(painter: QtGui.QPainter, size: float, stroke_scale: float) -> None:
    title_font = QtGui.QFont("Avenir Next", 112)
    title_font.setBold(True)
    title_font.setLetterSpacing(QtGui.QFont.SpacingType.PercentageSpacing, 104)
    painter.setFont(title_font)
    painter.setPen(QtGui.QColor("#f4ede0"))
    painter.drawText(
        QtCore.QRectF(0, 96, size, 120),
        QtCore.Qt.AlignmentFlag.AlignHCenter | QtCore.Qt.AlignmentFlag.AlignVCenter,
        "SAM",
    )

    border = 25.0 * min(1.15, 0.88 + 0.12 * stroke_scale)

    # Left tray / sample-prep card.
    tray = QtCore.QRectF(108, 240, 380, 600)
    painter.setPen(QtCore.Qt.PenStyle.NoPen)
    painter.setBrush(QtGui.QColor("#050505"))
    painter.drawRoundedRect(tray, 62, 62)
    painter.setBrush(QtGui.QColor("#f7f1e7"))
    painter.drawRoundedRect(tray.adjusted(border, border, -border, -border), 44, 44)

    cup_positions = [
        QtCore.QPointF(228, 382),
        QtCore.QPointF(368, 382),
        QtCore.QPointF(228, 540),
        QtCore.QPointF(368, 540),
        QtCore.QPointF(228, 698),
        QtCore.QPointF(368, 698),
    ]
    cup_r = 43.0 * min(1.15, 0.90 + 0.10 * stroke_scale)
    for point in cup_positions:
        painter.setBrush(QtGui.QColor("#2c2c2f"))
        painter.drawEllipse(point, cup_r, cup_r)
        painter.setBrush(QtGui.QColor("#6b6b70"))
        painter.drawEllipse(point + QtCore.QPointF(-10, -10), 14, 14)

    painter.setPen(QtGui.QPen(QtGui.QColor("#ffb14d"), 19.0 * stroke_scale))
    painter.setBrush(QtCore.Qt.BrushStyle.NoBrush)
    painter.drawEllipse(cup_positions[3], 64, 64)
    painter.setPen(QtGui.QPen(QtGui.QColor("#7a0219"), 13.0 * stroke_scale))
    painter.drawLine(int(cup_positions[3].x() - 22), int(cup_positions[3].y()), int(cup_positions[3].x() + 22), int(cup_positions[3].y()))
    painter.drawLine(int(cup_positions[3].x()), int(cup_positions[3].y() - 22), int(cup_positions[3].x()), int(cup_positions[3].y() + 22))

    # Right queue list card.
    queue_card = QtCore.QRectF(536, 240, 380, 600)
    painter.setPen(QtCore.Qt.PenStyle.NoPen)
    painter.setBrush(QtGui.QColor("#050505"))
    painter.drawRoundedRect(queue_card, 62, 62)
    painter.setBrush(QtGui.QColor("#f7f1e7"))
    painter.drawRoundedRect(queue_card.adjusted(border, border, -border, -border), 44, 44)

    line_pen = QtGui.QPen(QtGui.QColor("#31566d"), 20.0 * stroke_scale)
    line_pen.setCapStyle(QtCore.Qt.PenCapStyle.RoundCap)
    painter.setPen(line_pen)
    rows_y = [358, 462, 566, 670]
    for y_pos in rows_y:
        painter.drawLine(642, y_pos, 826, y_pos)

    painter.setPen(QtCore.Qt.PenStyle.NoPen)
    painter.setBrush(QtGui.QColor("#ffca3a"))
    bullet_r = 21.0 * min(1.2, 0.88 + 0.12 * stroke_scale)
    for y_pos in rows_y[:3]:
        painter.drawEllipse(QtCore.QPointF(598, y_pos), bullet_r, bullet_r)

    arrow_pen = QtGui.QPen(QtGui.QColor("#7a0219"), 25.0 * stroke_scale)
    arrow_pen.setCapStyle(QtCore.Qt.PenCapStyle.RoundCap)
    arrow_pen.setJoinStyle(QtCore.Qt.PenJoinStyle.RoundJoin)
    painter.setPen(arrow_pen)
    painter.drawLine(580, 752, 798, 752)
    arrow = QtGui.QPainterPath(QtCore.QPointF(738, 692))
    arrow.lineTo(814, 752)
    arrow.lineTo(738, 812)
    painter.drawPath(arrow)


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
        output_png=root / "assets" / "sample_prep_queue_builder_icon.png",
        output_ico=root / "assets" / "sample_prep_queue_builder_icon.ico",
        output_icns=root / "assets" / "sample_prep_queue_builder_icon.icns",
        iconset_name="sample_prep_queue_builder",
        tile=TILE,
        glyph_drawer=draw_glyph,
        fill_ratio=FILL_RATIO,
        small_fill_ratio=SMALL_FILL_RATIO,
        optical_strength=0.0,
        optical_offset=(0.0, 0.008),
    )


if __name__ == "__main__":
    raise SystemExit(main())
