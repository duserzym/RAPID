from __future__ import annotations

import importlib.util
import sys
from pathlib import Path

RAPIDPY_ROOT = Path(__file__).resolve().parents[2]
if str(RAPIDPY_ROOT) not in sys.path:
    sys.path.insert(0, str(RAPIDPY_ROOT))

from rapidpy_common.app_icon import TileStyle, generate_icon_files, run_icon_cli


def _load_data_viewer_glyph():
    spec = importlib.util.spec_from_file_location(
        "_data_viewer_generate_icon",
        RAPIDPY_ROOT / "data_viewer" / "tools" / "generate_icon.py",
    )
    assert spec and spec.loader
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod.draw_glyph


TILE = TileStyle(start_color="#CBB15C", end_color="#CBB15C")
FILL_RATIO = 0.76
SMALL_FILL_RATIO = 0.81


def draw_icon(output_png: Path, output_ico: Path) -> None:
    generate_icon_files(
        output_png=output_png,
        output_ico=output_ico,
        tile=TILE,
        glyph_drawer=_load_data_viewer_glyph(),
        fill_ratio=FILL_RATIO,
        small_fill_ratio=SMALL_FILL_RATIO,
    )


def main() -> int:
    root = Path(__file__).resolve().parent.parent
    return run_icon_cli(
        output_png=root / "assets" / "webcam_viewer_icon.png",
        output_ico=root / "assets" / "webcam_viewer_icon.ico",
        output_icns=root / "assets" / "webcam_viewer_icon.icns",
        iconset_name="webcam_viewer",
        tile=TILE,
        glyph_drawer=_load_data_viewer_glyph(),
        fill_ratio=FILL_RATIO,
        small_fill_ratio=SMALL_FILL_RATIO,
    )


if __name__ == "__main__":
    raise SystemExit(main())
