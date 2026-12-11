"""Render offscreen-hidden native UI previews of sample_prep_queue_builder without hardware."""
from __future__ import annotations

import ctypes
import faulthandler

faulthandler.enable()
ctypes.windll.kernel32.SetErrorMode(0x8003)

import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[1]
RAPIDPY_ROOT = REPO_ROOT / "RapidPy"
for candidate in (
    REPO_ROOT,
    RAPIDPY_ROOT,
    RAPIDPY_ROOT / "sample_prep_queue_builder",
    RAPIDPY_ROOT / "rapid_main",
):
    text = str(candidate)
    if text not in sys.path:
        sys.path.insert(0, text)

from PySide6 import QtCore, QtWidgets

from rapidpy_common.glass import apply_glassmorphism_theme
from rapidpy_common.ui import set_app_icon
from sample_prep_queue_builder import app as queue_builder_app


OUT_DIR = REPO_ROOT / "build" / "ui_preview" / "sample_prep_queue_builder"
SIZES: tuple[tuple[str, int, int], ...] = (
    ("1280x800", 1280, 800),
    ("1920x1080", 1920, 1080),
)

SAMPLE_CIT_SAM = "\n".join(
    [
        "CIT",
        "Twin Cities Basalt Pilot Locality (Preview)",
        " 44.9 266.8  -1.2",
        "TCB01A                  12.40 S1",
        "TCB01B                  12.80 S1",
        "TCB02A                  14.10 S2",
        "TCB02B                  14.55 S2",
        "TCB03A                  16.00 S3",
        "TCB03B                  16.35 S3",
        "TCB04A                  18.20 S4",
        "TCB04B                  18.70 S4",
        "TCB05A                  20.10 S5",
        "TCB05B                  20.45 S5",
    ]
)


def capture_previews() -> list[Path]:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    app = QtWidgets.QApplication.instance() or QtWidgets.QApplication(["sample_prep_queue_builder_preview"])
    apply_glassmorphism_theme(app)

    assets_dir = RAPIDPY_ROOT / "sample_prep_queue_builder" / "assets"
    set_app_icon(app, "sample_prep_queue_builder_icon.png", assets_dir)

    saved: list[Path] = []
    with tempfile.TemporaryDirectory(prefix="rapid_spqb_preview_") as tmp_dir:
        tmp_path = Path(tmp_dir)
        sam_file = tmp_path / "TCB_locality_01.sam"
        sam_file.write_text(SAMPLE_CIT_SAM + "\n", encoding="latin-1")

        win = queue_builder_app.MainWindow()
        try:
            set_app_icon(win, "sample_prep_queue_builder_icon.png", assets_dir)
            win.setAttribute(QtCore.Qt.WidgetAttribute.WA_DontShowOnScreen, True)
            win.setMaximumSize(QtCore.QSize(16777215, 16777215))

            win.sam_path.setText(str(sam_file))
            win.output_dir.setText(str(tmp_path / "sample_prep_output"))
            win._load_sam()
            # Enable Do Both on the first row so InitUp / Flip / second-pass commands appear in preview.
            if win.samples.rowCount() > 0:
                item = win.samples.item(0, 4)
                if item is not None:
                    item.setCheckState(QtCore.Qt.CheckState.Checked)
            win._compile_queue()
            win.samples.selectRow(0)
            win.queue.selectRow(0)

            win.show()
            app.processEvents()
            app.processEvents()

            for label, width, height in SIZES:
                win.setMaximumSize(QtCore.QSize(16777215, 16777215))
                win.resize(width, height)
                app.processEvents()
                win.resize(width, height)
                app.processEvents()

                out_path = OUT_DIR / f"sample_prep_queue_builder_{label}.png"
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
