from __future__ import annotations

import importlib.util
import sys
from pathlib import Path

RAPIDPY_ROOT = Path(__file__).resolve().parents[2]
if str(RAPIDPY_ROOT) not in sys.path:
    sys.path.insert(0, str(RAPIDPY_ROOT))

from rapidpy_common.app_icon import TileStyle, generate_icon_files, run_icon_cli


def _load_updown_glyph():
    spec = importlib.util.spec_from_file_location(
        "_updown_generate_icon",
        RAPIDPY_ROOT / "updown_control" / "tools" / "generate_icon.py",
    )
    assert spec and spec.loader
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod.draw_glyph


TILE = TileStyle(start_color="#6b1220", end_color="#430914")
FILL_RATIO = 0.78
SMALL_FILL_RATIO = 0.83


def draw_icon(output_png: Path, output_ico: Path) -> None:
    generate_icon_files(
        output_png=output_png,
        output_ico=output_ico,
        tile=TILE,
        glyph_drawer=_load_updown_glyph(),
        fill_ratio=FILL_RATIO,
        small_fill_ratio=SMALL_FILL_RATIO,
        optical_strength=0.0,
        optical_offset=(0.0, 0.008),
    )


def main() -> int:
    root = Path(__file__).resolve().parent.parent
    return run_icon_cli(
        output_png=root / "assets" / "dc_motor_control_icon.png",
        output_ico=root / "assets" / "dc_motor_control_icon.ico",
        output_icns=root / "assets" / "dc_motor_control_icon.icns",
        iconset_name="dc_motor_control",
        tile=TILE,
        glyph_drawer=_load_updown_glyph(),
        fill_ratio=FILL_RATIO,
        small_fill_ratio=SMALL_FILL_RATIO,
        optical_strength=0.0,
        optical_offset=(0.0, 0.008),
    )


if __name__ == "__main__":
    raise SystemExit(main())
