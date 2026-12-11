from __future__ import annotations

import shutil
import sys
from pathlib import Path

from PySide6 import QtCore, QtGui

RAPIDPY_ROOT = Path(__file__).resolve().parents[2]
if str(RAPIDPY_ROOT) not in sys.path:
    sys.path.insert(0, str(RAPIDPY_ROOT))

from rapidpy_common.app_icon import (
    ICO_SIZES,
    PNG_SIZE,
    TileStyle,
    alpha_bounds_and_centroid,
    compose_glyph_on_tile,
    generate_icon_files,
    trim_glyph,
    write_ico,
)

LEGACY_TILE = TileStyle(start_color="#7e8ba4", end_color="#5e6b86")


def _render_legacy_rapid_icon(plug_glyph: Path, size: int) -> QtGui.QImage:
    loaded = QtGui.QImage(str(plug_glyph))
    if loaded.isNull():
        raise FileNotFoundError(f"Missing plug glyph image: {plug_glyph}")
    pretrimmed = trim_glyph(loaded)
    base = compose_glyph_on_tile(
        pretrimmed[0],
        size,
        LEGACY_TILE,
        fill_ratio=0.77,
        small_fill_ratio=0.82,
        optical_offset=(-0.03, 0.02),
        pretrimmed=pretrimmed,
    )
    painter = QtGui.QPainter(base)
    painter.setRenderHint(QtGui.QPainter.RenderHint.Antialiasing, True)
    badge_r = size * 0.145
    center = QtCore.QPointF(size * 0.785, size * 0.215)
    painter.setBrush(QtGui.QColor("#24b857"))
    if size >= 48:
        painter.setPen(QtGui.QPen(QtGui.QColor("#f5f8fc"), max(1.0, size * 0.011)))
    else:
        painter.setPen(QtCore.Qt.PenStyle.NoPen)
    painter.drawEllipse(center, badge_r, badge_r)
    painter.end()
    return base


def draw_legacy_icon(plug_glyph: Path, output_png: Path, output_ico: Path) -> None:
    master = _render_legacy_rapid_icon(plug_glyph, PNG_SIZE)
    output_png.parent.mkdir(parents=True, exist_ok=True)
    if not master.save(str(output_png), "PNG"):
        raise OSError(f"Could not write icon PNG: {output_png}")
    frames = {s: _render_legacy_rapid_icon(plug_glyph, s) for s in ICO_SIZES}
    write_ico(frames, output_ico)


def draw_icon(source_png: Path, assets_dir: Path) -> None:
    loaded = QtGui.QImage(str(source_png))
    if loaded.isNull():
        raise FileNotFoundError(f"Missing rapid_main icon source: {source_png}")

    main_png = assets_dir / "rapid_main_icon.png"
    main_ico = assets_dir / "rapid_main_icon.ico"
    win_png = assets_dir / "rapid_main_window_icon.png"
    win_ico = assets_dir / "rapid_main_window_icon.ico"

    rect, _ = alpha_bounds_and_centroid(loaded)
    already_fitted = (
        loaded.width() == PNG_SIZE
        and loaded.height() == PNG_SIZE
        and max(rect.width(), rect.height()) >= int(PNG_SIZE * 0.96)
    )
    generate_icon_files(
        output_png=None if already_fitted else main_png,
        output_ico=main_ico,
        tile=None,
        glyph_image=loaded,
        fill_ratio=0.98,
        small_fill_ratio=0.99,
        optical_strength=0.15,
    )
    shutil.copy2(main_png, win_png)
    shutil.copy2(main_ico, win_ico)

    plug_glyph = RAPIDPY_ROOT / "com_port_mapper" / "assets" / "com_port_mapper_icon_glyph.png"
    draw_legacy_icon(
        plug_glyph,
        assets_dir / "rapid_icon.png",
        assets_dir / "rapid_icon.ico",
    )


def main() -> int:
    created_app = QtGui.QGuiApplication.instance() is None
    app = QtGui.QGuiApplication([]) if created_app else QtGui.QGuiApplication.instance()

    root = Path(__file__).resolve().parent.parent
    assets_dir = root / "assets"
    source_png = assets_dir / "rapid_main_icon.png"
    draw_icon(source_png, assets_dir)

    print(f"Generated {assets_dir / 'rapid_main_icon.png'}")
    print(f"Generated {assets_dir / 'rapid_main_icon.ico'}")
    print(f"Generated {assets_dir / 'rapid_main_window_icon.png'}")
    print(f"Generated {assets_dir / 'rapid_main_window_icon.ico'}")
    print(f"Generated {assets_dir / 'rapid_icon.png'}")
    print(f"Generated {assets_dir / 'rapid_icon.ico'}")

    if created_app and app is not None:
        app.quit()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
