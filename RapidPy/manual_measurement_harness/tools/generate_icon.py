from __future__ import annotations

import sys
from pathlib import Path

from PySide6 import QtCore, QtGui

RAPIDPY_ROOT = Path(__file__).resolve().parents[2]
if str(RAPIDPY_ROOT) not in sys.path:
    sys.path.insert(0, str(RAPIDPY_ROOT))

from rapidpy_common.app_icon import TileStyle, generate_icon_files, generate_icns, run_icon_cli

TILE = TileStyle(start_color="#7a0219", end_color="#4d0a16")
FILL_RATIO = 0.78
SMALL_FILL_RATIO = 0.83


def draw_glyph(painter: QtGui.QPainter, size: float, stroke_scale: float) -> None:
    title_font = QtGui.QFont("Avenir Next", 120)
    title_font.setBold(True)
    title_font.setLetterSpacing(QtGui.QFont.SpacingType.PercentageSpacing, 104)
    painter.setFont(title_font)
    painter.setPen(QtGui.QColor("#f4ede0"))
    painter.drawText(
        QtCore.QRectF(0, 96, size, 122),
        QtCore.Qt.AlignmentFlag.AlignHCenter | QtCore.Qt.AlignmentFlag.AlignVCenter,
        "MM",
    )

    card = QtCore.QRectF(142, 240, 740, 610)
    painter.setPen(QtCore.Qt.PenStyle.NoPen)
    painter.setBrush(QtGui.QColor("#050505"))
    painter.drawRoundedRect(card, 72, 72)
    border = 28.0 * min(1.15, 0.88 + 0.12 * stroke_scale)
    painter.setBrush(QtGui.QColor("#f7f1e7"))
    painter.drawRoundedRect(card.adjusted(border, border, -border, -border), 50, 50)

    # Core / sample silhouette.
    painter.setBrush(QtGui.QColor("#2a2c31"))
    painter.drawRoundedRect(QtCore.QRectF(252, 342, 142, 332), 56, 56)
    painter.setBrush(QtGui.QColor("#d3a34c"))
    painter.drawEllipse(QtCore.QRectF(252, 312, 142, 104))
    painter.setBrush(QtGui.QColor("#f5c867"))
    painter.drawEllipse(QtCore.QRectF(278, 336, 90, 52))

    # Holder / sensor rings.
    ring_pen = QtGui.QPen(QtGui.QColor("#31566d"), 20.0 * stroke_scale)
    painter.setPen(ring_pen)
    painter.setBrush(QtCore.Qt.BrushStyle.NoBrush)
    painter.drawEllipse(QtCore.QRectF(440, 344, 280, 280))
    painter.drawEllipse(QtCore.QRectF(488, 392, 184, 184))

    # Live trace.
    trace_pen = QtGui.QPen(QtGui.QColor("#ffca3a"), 27.0 * stroke_scale)
    trace_pen.setCapStyle(QtCore.Qt.PenCapStyle.RoundCap)
    trace_pen.setJoinStyle(QtCore.Qt.PenJoinStyle.RoundJoin)
    painter.setPen(trace_pen)
    trace = QtGui.QPainterPath(QtCore.QPointF(226, 754))
    trace.lineTo(326, 754)
    trace.lineTo(370, 686)
    trace.lineTo(438, 810)
    trace.lineTo(532, 636)
    trace.lineTo(608, 754)
    trace.lineTo(796, 754)
    painter.drawPath(trace)

    # Accent crosshair.
    painter.setPen(QtGui.QPen(QtGui.QColor("#7a0219"), 16.0 * stroke_scale))
    painter.drawLine(580, 438, 580, 530)
    painter.drawLine(534, 484, 626, 484)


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
        output_png=root / "assets" / "manual_measurement_harness_icon.png",
        output_ico=root / "assets" / "manual_measurement_harness_icon.ico",
        output_icns=root / "assets" / "manual_measurement_harness_icon.icns",
        iconset_name="manual_measurement_harness",
        tile=TILE,
        glyph_drawer=draw_glyph,
        fill_ratio=FILL_RATIO,
        small_fill_ratio=SMALL_FILL_RATIO,
        optical_strength=0.0,
        optical_offset=(0.0, 0.008),
    )


if __name__ == "__main__":
    raise SystemExit(main())
