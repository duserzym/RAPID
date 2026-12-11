"""Render offscreen-hidden native UI previews of system_shell without launching apps."""
from __future__ import annotations

import ctypes
import faulthandler

faulthandler.enable()
ctypes.windll.kernel32.SetErrorMode(0x8003)

import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[1]
RAPIDPY_ROOT = REPO_ROOT / "RapidPy"
for candidate in (REPO_ROOT, RAPIDPY_ROOT, RAPIDPY_ROOT / "system_shell"):
    text = str(candidate)
    if text not in sys.path:
        sys.path.insert(0, text)

from PySide6 import QtCore, QtWidgets

from rapidpy_common.glass import apply_glassmorphism_theme
from rapidpy_common.ui import set_app_icon
from system_shell import app as shell_app


OUT_DIR = REPO_ROOT / "build" / "ui_preview" / "system_shell"
SIZES: tuple[tuple[str, int, int], ...] = (
    ("1280x800", 1280, 800),
    ("1920x1080", 1920, 1080),
)


def capture_previews() -> list[Path]:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    app = QtWidgets.QApplication.instance() or QtWidgets.QApplication(["system_shell_preview"])
    apply_glassmorphism_theme(app)
    assets_dir = RAPIDPY_ROOT / "system_shell" / "assets"
    set_app_icon(app, "system_shell_icon.png", assets_dir)

    saved: list[Path] = []
    win = shell_app.MainWindow()
    try:
        set_app_icon(win, "system_shell_icon.png", assets_dir)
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

            out_path = OUT_DIR / f"system_shell_{label}.png"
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
