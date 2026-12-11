from __future__ import annotations

import math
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

_CREAM = QtGui.QColor("#FFF5E1")
_GOLD = QtGui.QColor("#FFD166")
_GOLD_DEEP = QtGui.QColor("#FDB515")
_CLIP_ORANGE = QtGui.QColor("#FF5C2B")
_CLIP_BRIGHT = QtGui.QColor("#FF995A")
_SHADOW_INK = QtGui.QColor(22, 2, 7, 165)


def _split_waveform(
    xs: list[float],
    ys: list[float],
    y_top: float,
    y_bot: float,
) -> tuple[
    list[tuple[float, float]],
    list[list[tuple[float, float]]],
    list[list[tuple[float, float]]],
]:
    """Split a sampled sine into clamped polyline, clipped plateaus, and ghost excess arcs."""
    clamped: list[tuple[float, float]] = []
    clip_segs: list[list[tuple[float, float]]] = []
    ghost_segs: list[list[tuple[float, float]]] = []

    def is_clipped(y: float) -> bool:
        return y <= y_top + 0.5 or y >= y_bot - 0.5

    def clamp_y(y: float) -> float:
        return max(y_top, min(y_bot, y))

    cur_clip: list[tuple[float, float]] = []
    cur_ghost: list[tuple[float, float]] = []

    for i in range(len(xs)):
        x, y = xs[i], ys[i]
        clipped = is_clipped(y)
        if i > 0:
            px, py = xs[i - 1], ys[i - 1]
            prev_clipped = is_clipped(py)
            if clipped != prev_clipped:
                rail = y_top if (y <= y_top + 0.5 or py <= y_top + 0.5) else y_bot
                denom = y - py
                t = (rail - py) / denom if abs(denom) > 1e-6 else 0.5
                t = max(0.0, min(1.0, t))
                ix = px + t * (x - px)
                clamped.append((ix, rail))
                if prev_clipped:
                    cur_clip.append((ix, rail))
                    clip_segs.append(cur_clip)
                    cur_clip = []
                    cur_ghost.append((ix, rail))
                    ghost_segs.append(cur_ghost)
                    cur_ghost = []
                else:
                    cur_clip = [(ix, rail)]
                    cur_ghost = [(ix, rail)]

        cy = clamp_y(y)
        clamped.append((x, cy))
        if clipped:
            cur_clip.append((x, cy))
            cur_ghost.append((x, y))

    if cur_clip:
        clip_segs.append(cur_clip)
    if cur_ghost:
        ghost_segs.append(cur_ghost)
    return clamped, clip_segs, ghost_segs


def _path_from_pts(pts: list[tuple[float, float]]) -> QtGui.QPainterPath:
    path = QtGui.QPainterPath()
    if not pts:
        return path
    path.moveTo(pts[0][0], pts[0][1])
    for x, y in pts[1:]:
        path.lineTo(x, y)
    return path


def _draw_even_dashed_line(
    painter: QtGui.QPainter,
    x0: float,
    x1: float,
    y: float,
    count: int,
    dash_ratio: float = 0.58,
) -> None:
    """Draw evenly spaced dashes spanning [x0, x1] symmetrically."""
    span = x1 - x0
    unit = span / (count * dash_ratio + (count - 1) * (1.0 - dash_ratio))
    dash_len = unit * dash_ratio
    for i in range(count):
        sx = x0 + i * unit
        painter.drawLine(QtCore.QPointF(sx, y), QtCore.QPointF(sx + dash_len, y))


def draw_glyph(painter: QtGui.QPainter, size: float, stroke_scale: float) -> None:
    is_small = stroke_scale > 1.15      # 32, 24, 16 px
    is_mid_small = stroke_scale > 1.25  # 24, 16 px
    is_tiny = stroke_scale > 1.40       # 16 px

    x0, x1 = (108.0, 916.0) if not is_small else (112.0, 912.0)
    cy = size * 0.5
    rail_half = 236.0 if not is_small else (270.0 if not is_tiny else 276.0)
    y_top = cy - rail_half
    y_bot = cy + rail_half

    # Subtle baseline axis and vertical "max clean" threshold guide (large sizes only).
    if not is_small:
        axis_pen = QtGui.QPen(QtGui.QColor(255, 245, 225, 48), 12.0)
        axis_pen.setCapStyle(QtCore.Qt.PenCapStyle.RoundCap)
        painter.setPen(axis_pen)
        painter.setBrush(QtCore.Qt.BrushStyle.NoBrush)
        painter.drawLine(QtCore.QPointF(x0, cy), QtCore.QPointF(x1, cy))

        tx = x0 + 0.50 * (x1 - x0)
        thresh_pen = QtGui.QPen(QtGui.QColor(253, 181, 21, 155), 14.0)
        thresh_pen.setCapStyle(QtCore.Qt.PenCapStyle.RoundCap)
        thresh_pen.setStyle(QtCore.Qt.PenStyle.CustomDashLine)
        thresh_pen.setDashPattern([1.2, 1.8])
        painter.setPen(thresh_pen)
        painter.drawLine(QtCore.QPointF(tx, y_top + 28.0), QtCore.QPointF(tx, y_bot - 28.0))

    # Escalating AF ramp sine: clean cream cycles on the left -> sheared flat clipped peaks on the right.
    samples = 440
    cycles = 2.0 if not is_small else 1.5
    xs: list[float] = []
    ys: list[float] = []
    for i in range(samples + 1):
        u = i / samples
        x = x0 + u * (x1 - x0)
        if not is_small:
            if u < 0.50:
                env = 92.0 + 114.0 * (u / 0.50) ** 1.1
            else:
                t = min(1.0, (u - 0.50) / 0.11)
                s = 0.5 - 0.5 * math.cos(math.pi * t)
                env = 206.0 + 156.0 * s
        else:
            if u < 0.333:
                env = 128.0 + 36.0 * (u / 0.333)
            else:
                t = min(1.0, (u - 0.333) / 0.14)
                s = 0.5 - 0.5 * math.cos(math.pi * t)
                env = 164.0 + 286.0 * s
        y = cy - env * math.sin(2.0 * math.pi * cycles * u)
        xs.append(x)
        ys.append(y)

    clamped, clip_segs, ghost_segs = _split_waveform(xs, ys, y_top, y_bot)

    # Gold supply-limit rails: dashed at >=48 px, solid bold bars at <=32 px.
    rail_w = 34.0 if not is_small else (52.0 if not is_mid_small else (60.0 if not is_tiny else 68.0))
    if not is_tiny:
        sh_rail = QtGui.QPen(_SHADOW_INK, rail_w + 18.0)
        sh_rail.setCapStyle(QtCore.Qt.PenCapStyle.RoundCap)
        painter.setPen(sh_rail)
        painter.setBrush(QtCore.Qt.BrushStyle.NoBrush)
        if not is_small:
            _draw_even_dashed_line(painter, x0, x1, y_top, count=6)
            _draw_even_dashed_line(painter, x0, x1, y_bot, count=6)
        else:
            painter.drawLine(QtCore.QPointF(x0, y_top), QtCore.QPointF(x1, y_top))
            painter.drawLine(QtCore.QPointF(x0, y_bot), QtCore.QPointF(x1, y_bot))

    rail_pen = QtGui.QPen(_GOLD, rail_w)
    rail_pen.setCapStyle(QtCore.Qt.PenCapStyle.RoundCap)
    painter.setPen(rail_pen)
    painter.setBrush(QtCore.Qt.BrushStyle.NoBrush)
    if not is_small:
        _draw_even_dashed_line(painter, x0, x1, y_top, count=6)
        _draw_even_dashed_line(painter, x0, x1, y_bot, count=6)
    else:
        painter.drawLine(QtCore.QPointF(x0, y_top), QtCore.QPointF(x1, y_top))
        painter.drawLine(QtCore.QPointF(x0, y_bot), QtCore.QPointF(x1, y_bot))

    # Faint dashed ghost caps showing the sheared-off sine peaks (large sizes only).
    if not is_small:
        ghost_pen = QtGui.QPen(QtGui.QColor(255, 138, 76, 132), 22.0)
        ghost_pen.setCapStyle(QtCore.Qt.PenCapStyle.RoundCap)
        ghost_pen.setStyle(QtCore.Qt.PenStyle.CustomDashLine)
        ghost_pen.setDashPattern([1.1, 1.75])
        painter.setPen(ghost_pen)
        for seg in ghost_segs:
            painter.drawPath(_path_from_pts(seg))

    # Continuous clamped waveform (subtle dark ink separation + warm cream body).
    wave_path = _path_from_pts(clamped)
    wave_w = 60.0 if not is_small else (76.0 if not is_mid_small else (86.0 if not is_tiny else 98.0))
    outline_pad = 24.0 if not is_small else (26.0 if not is_tiny else 22.0)

    sh_pen = QtGui.QPen(_SHADOW_INK, wave_w + outline_pad)
    sh_pen.setCapStyle(QtCore.Qt.PenCapStyle.RoundCap)
    sh_pen.setJoinStyle(QtCore.Qt.PenJoinStyle.RoundJoin)
    painter.setPen(sh_pen)
    painter.setBrush(QtCore.Qt.BrushStyle.NoBrush)
    painter.drawPath(wave_path)

    clean_pen = QtGui.QPen(_CREAM, wave_w)
    clean_pen.setCapStyle(QtCore.Qt.PenCapStyle.RoundCap)
    clean_pen.setJoinStyle(QtCore.Qt.PenJoinStyle.RoundJoin)
    painter.setPen(clean_pen)
    painter.drawPath(wave_path)

    # Flat-sheared clipped plateaus highlighted in warm red-orange.
    clip_w = wave_w + (10.0 if not is_small else 12.0)
    clip_pen = QtGui.QPen(_CLIP_ORANGE, clip_w)
    clip_pen.setCapStyle(QtCore.Qt.PenCapStyle.RoundCap)
    clip_pen.setJoinStyle(QtCore.Qt.PenJoinStyle.RoundJoin)
    painter.setPen(clip_pen)
    for seg in clip_segs:
        painter.drawPath(_path_from_pts(seg))

    if not is_small:
        hi_pen = QtGui.QPen(_CLIP_BRIGHT, 18.0)
        hi_pen.setCapStyle(QtCore.Qt.PenCapStyle.RoundCap)
        painter.setPen(hi_pen)
        for seg in clip_segs:
            painter.drawPath(_path_from_pts(seg))

        # Gold diamond "max clean" threshold marker at the clean-to-clipped zero-crossing.
        tx = x0 + 0.50 * (x1 - x0)
        r = 44.0
        diamond = QtGui.QPolygonF([
            QtCore.QPointF(tx, cy - r),
            QtCore.QPointF(tx + r * 0.84, cy),
            QtCore.QPointF(tx, cy + r),
            QtCore.QPointF(tx - r * 0.84, cy),
        ])
        painter.setPen(
            QtGui.QPen(
                _SHADOW_INK,
                16.0,
                QtCore.Qt.PenStyle.SolidLine,
                QtCore.Qt.PenCapStyle.RoundCap,
                QtCore.Qt.PenJoinStyle.RoundJoin,
            )
        )
        painter.setBrush(_GOLD_DEEP)
        painter.drawPolygon(diamond)
        painter.setPen(QtCore.Qt.PenStyle.NoPen)
        painter.setBrush(_CREAM)
        painter.drawEllipse(QtCore.QPointF(tx, cy), 13.0, 13.0)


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
