"""Render offscreen-hidden native UI previews of adwin_comms without hardware."""
from __future__ import annotations

import sys
import tempfile
from pathlib import Path
from unittest.mock import patch

REPO_ROOT = Path(__file__).resolve().parents[1]
RAPIDPY_ROOT = REPO_ROOT / "RapidPy"
for candidate in (REPO_ROOT, RAPIDPY_ROOT, RAPIDPY_ROOT / "adwin_comms"):
    text = str(candidate)
    if text not in sys.path:
        sys.path.insert(0, text)

from PySide6 import QtCore, QtWidgets

from adwin_comms import app as comms
from rapidpy_common.glass import apply_glassmorphism_theme
from rapidpy_common.ui import set_app_icon


OUT_DIR = REPO_ROOT / "build" / "ui_preview" / "adwin_comms"
SIZES: tuple[tuple[str, int, int], ...] = (
    ("1280x800", 1280, 800),
    ("1920x1080", 1920, 1080),
)


def capture_previews() -> list[Path]:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    app = QtWidgets.QApplication.instance() or QtWidgets.QApplication(["adwin_comms_preview"])
    apply_glassmorphism_theme(app)
    assets_dir = RAPIDPY_ROOT / "adwin_comms" / "assets"
    set_app_icon(app, "adwin_icon.png", assets_dir)

    saved: list[Path] = []
    with tempfile.TemporaryDirectory() as tmp:
        cfg_path = Path(tmp) / "adwin_comms_preview.json"
        with (
            patch.object(comms, "CONFIG_PATH", cfg_path),
            patch.object(comms.AdwinCommsApp, "_try_init_dll", new=lambda self: None),
        ):
            win = comms.AdwinCommsApp()
            set_app_icon(win, "adwin_icon.png", assets_dir)
            win._update_hw_enabled()
            win.setAttribute(QtCore.Qt.WidgetAttribute.WA_DontShowOnScreen, True)
            win.setMaximumSize(QtCore.QSize(16777215, 16777215))

            win.show()
            app.processEvents()

            for label, width, height in SIZES:
                win.setMaximumSize(QtCore.QSize(16777215, 16777215))
                win.resize(width, height)
                app.processEvents()
                win.resize(width, height)
                app.processEvents()

                out_path = OUT_DIR / f"adwin_comms_{label}.png"
                pixmap = win.grab()
                if not pixmap.save(str(out_path)):
                    raise RuntimeError(f"Failed to save preview: {out_path}")
                saved.append(out_path)
                print(f"Saved {out_path} ({pixmap.width()}x{pixmap.height()})")

            win.close()
            app.processEvents()

    return saved


if __name__ == "__main__":
    capture_previews()
