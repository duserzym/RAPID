"""Render AfHistoryView with synthetic firings to PNGs under build/af_history_preview/.

Uses the native Windows Qt platform with WA_DontShowOnScreen so widgets paint
with real fonts and glass cards without popping a visible window.
"""

from __future__ import annotations

import ctypes
import faulthandler

faulthandler.enable()
if hasattr(ctypes, "windll"):
    ctypes.windll.kernel32.SetErrorMode(0x8003)

from pathlib import Path
import sys
import tempfile

REPO_ROOT = Path(__file__).resolve().parents[1]
for candidate in (
    REPO_ROOT / "RapidPy",
    REPO_ROOT / "RapidPy" / "af_tuner",
    REPO_ROOT / "RapidPy" / "rapid_main",
    REPO_ROOT / "RapidPy" / "rapid_main" / "tests",
):
    text = str(candidate)
    if text not in sys.path:
        sys.path.insert(0, text)

from PySide6 import QtCore, QtGui, QtWidgets

from af_tuner.history_view import AfHistoryView
from rapid_main.glass_theme import GlassBackdrop
from rapidpy_common.af_history import AfHistory
from test_af_history_view import populate_synthetic_history


def _pump(ms: int = 80) -> None:
    timer = QtCore.QElapsedTimer()
    timer.start()
    while timer.elapsed() < ms:
        QtWidgets.QApplication.processEvents(QtCore.QEventLoop.ProcessEventsFlag.AllEvents, 20)
        QtCore.QThread.msleep(10)


def _capture(widget: QtWidgets.QWidget, path: Path) -> None:
    _pump(120)
    pixmap = widget.grab()
    path.parent.mkdir(parents=True, exist_ok=True)
    if not pixmap.save(str(path)):
        raise RuntimeError(f"Failed to save preview PNG: {path}")


def main() -> int:
    app = QtWidgets.QApplication.instance() or QtWidgets.QApplication(sys.argv)
    app.setStyle("Fusion")
    font = QtGui.QFont("Segoe UI", 9)
    app.setFont(font)

    out_dir = REPO_ROOT / "build" / "af_history_preview"
    out_dir.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(prefix="af-history-preview-") as tmp:
        history = AfHistory(Path(tmp) / "history")
        ids = populate_synthetic_history(history)

        host = GlassBackdrop()
        host.setAttribute(QtCore.Qt.WidgetAttribute.WA_DontShowOnScreen, True)
        layout = QtWidgets.QVBoxLayout(host)
        layout.setContentsMargins(10, 10, 10, 10)
        view = AfHistoryView(history=history, parent=host)
        layout.addWidget(view)

        host.show()
        _pump(100)
        host.resize(1560, 900)
        view.wait_for_idle(5000)
        _pump(150)

        # 1. Default view: newest calibrated axial firing with 908A peak + full trends
        view.update_crosshair_readout(38.4, 34.2)
        _capture(host, out_dir / "af_history_default.png")

        # 2. Multi-select overlay view: axial + transverse calibrated firings
        view.select_firing_ids([ids["axial_cal_2"], ids["trans_cal_1"]])
        view.wait_for_idle(5000)
        _capture(host, out_dir / "af_history_overlay.png")

        # 3. Aborted guard firing selected: error alert box + guard trip details
        view.select_firing_ids([ids["aborted_guard"]])
        view.wait_for_idle(5000)
        _capture(host, out_dir / "af_history_aborted_guard.png")

        # 4. Loopback-only filter active: clipped ADwin loopback in Monitor (V)
        view.chk_loopback_only.setChecked(True)
        view.wait_for_idle(5000)
        view.select_firing_ids([ids["loopback_clipped"]])
        view.wait_for_idle(5000)
        _capture(host, out_dir / "af_history_loopback.png")

        view.shutdown()
        host.close()
        _pump(60)

    saved = sorted(p.name for p in out_dir.glob("*.png"))
    print("PREVIEWS=" + ",".join(saved))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
