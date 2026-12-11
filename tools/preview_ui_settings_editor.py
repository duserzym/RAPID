"""Render offscreen-hidden native UI previews of settings_editor without hardware."""
from __future__ import annotations

import ctypes
import faulthandler

faulthandler.enable()
ctypes.windll.kernel32.SetErrorMode(0x8003)

import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[1]
RAPIDPY_ROOT = REPO_ROOT / "RapidPy"
for candidate in (REPO_ROOT, RAPIDPY_ROOT, RAPIDPY_ROOT / "settings_editor", RAPIDPY_ROOT / "rapid_main"):
    text = str(candidate)
    if text not in sys.path:
        sys.path.insert(0, text)

from PySide6 import QtCore, QtWidgets

from rapidpy_common.glass import apply_glassmorphism_theme
from rapidpy_common.ui import set_app_icon
from settings_editor import app as editor_app


OUT_DIR = REPO_ROOT / "build" / "ui_preview" / "settings_editor"
SIZES: tuple[tuple[str, int, int], ...] = (
    ("1280x800", 1280, 800),
    ("1920x1080", 1920, 1080),
)


def capture_previews() -> list[Path]:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    app = QtWidgets.QApplication.instance() or QtWidgets.QApplication(["settings_editor_preview"])
    apply_glassmorphism_theme(app)

    assets_dir = RAPIDPY_ROOT / "settings_editor" / "assets"
    set_app_icon(app, "settings_editor_icon.png", assets_dir)

    saved: list[Path] = []
    win = editor_app.MainWindow()
    try:
        set_app_icon(win, "settings_editor_icon.png", assets_dir)
        win.setAttribute(QtCore.Qt.WidgetAttribute.WA_DontShowOnScreen, True)
        win.setMaximumSize(QtCore.QSize(16777215, 16777215))

        win.show()
        app.processEvents()
        app.processEvents()

        for label, width, height in SIZES:
            win.setMaximumSize(QtCore.QSize(16777215, 16777215))
            win.resize(width, height)
            app.processEvents()
            win.resize(width, height)
            app.processEvents()

            out_path = OUT_DIR / f"settings_editor_{label}.png"
            pixmap = win.grab()
            if not pixmap.save(str(out_path)):
                raise RuntimeError(f"Failed to save preview: {out_path}")
            saved.append(out_path)
            print(f"Saved {out_path} ({pixmap.width()}x{pixmap.height()})")
    finally:
        win.close()
        app.processEvents()

    return saved


if __name__ == "__main__":
    capture_previews()
