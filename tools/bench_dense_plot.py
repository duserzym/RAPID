"""Render and benchmark the ADwin tester offscreen with synthetic waveforms."""

from __future__ import annotations

from typing import TYPE_CHECKING
import argparse
import ctypes
import faulthandler
import os
from pathlib import Path
import sys
import tempfile
import time
from unittest.mock import patch
import warnings

if sys.platform == "win32":
    ctypes.windll.kernel32.SetErrorMode(0x8003)
faulthandler.enable()
os.environ["QT_QPA_PLATFORM"] = "offscreen"

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "RapidPy" / "adwin_comms"), str(ROOT / "RapidPy")]

import hardware_guard
import numpy as np
from PySide6 import QtCore, QtGui, QtWidgets

if TYPE_CHECKING:
    from rapidpy_common.adwin_af import AdwinDenseCaptureResult


def synthetic_capture(seconds: int) -> AdwinDenseCaptureResult:
    from rapidpy_common.adwin_af import AdwinDenseCaptureResult

    sample_rate, frequency = 50_000, 37
    count = seconds * sample_rate
    times = np.arange(count, dtype=float) / sample_rate
    phase = 2 * np.pi * frequency * times
    amplitude = 1.8 + 0.55 * np.cos(2 * np.pi * times / seconds)
    drive = amplitude * np.sin(phase)
    adc = amplitude * 0.88 * np.sin(phase - 0.24) + 0.04 * np.sin(phase * 5)
    return AdwinDenseCaptureResult(
        times, drive, adc, count, count, 0, count,
        1 / sample_rate, sample_rate / frequency, 0, count,
    )


def paint_frame(application):
    application.processEvents()
    # Deliver repaint requests queued by the zero-delay data update.
    QtCore.QCoreApplication.sendPostedEvents(None, QtCore.QEvent.Type.UpdateRequest)
    application.processEvents()


def render_capture(application, window, seconds, output):
    capture = synthetic_capture(seconds)
    window._spin_freq.setValue(37)
    window._spin_iorate.setValue(50_000)
    window._spin_dur.setValue(seconds)
    window._log("Synthetic waveform preview")
    start = time.perf_counter()
    window._on_capture_ready(capture)
    deadline = start + 15
    while not window._dense_plot.series:
        if time.perf_counter() > deadline:
            raise RuntimeError("Waveform preparation timed out")
        time.sleep(0.005)
        application.processEvents()
    paint_frame(application)
    filename = output / f"adwin_loopback_{seconds}s.png"
    if not window.grab().save(str(filename)):
        raise RuntimeError(f"Could not save {filename}")
    print(f"Saved {filename}", flush=True)


def benchmark(application, window) -> np.ndarray:
    view = window._dense_plot.view
    plot = window._plot
    full_start, full_end = window._dense_plot.x_bounds()
    full_span = full_end - full_start
    frames = []
    # Sweep from the whole capture down to two sample intervals and back.
    widths = np.geomspace(full_span, 2 * window._capture.timestep_s, 100)
    for step, span in enumerate(np.r_[widths, widths[::-1]]):
        left = full_start + (full_span - span) * (0.15 + 0.7 * (step % 17) / 16)
        start = time.perf_counter_ns()
        if step % 4 == 0:
            window._overview_region.setRegion((left, left + span))
        else:
            view.setXRange(left, left + span, padding=0)
            if step % 4 == 1:
                view.translateBy(x=span * 0.08)
            if step % 4 == 2:
                local = plot.mapFromScene(view.sceneBoundingRect().center())
                wheel = QtGui.QWheelEvent(
                    QtCore.QPointF(local), QtCore.QPointF(plot.viewport().mapToGlobal(local)),
                    QtCore.QPoint(), QtCore.QPoint(0, 120 if step % 8 == 2 else -120),
                    QtCore.Qt.MouseButton.NoButton, QtCore.Qt.KeyboardModifier.NoModifier,
                    QtCore.Qt.ScrollPhase.NoScrollPhase, False,
                )
                QtWidgets.QApplication.sendEvent(plot.viewport(), wheel)
        rect = view.sceneBoundingRect()
        hover = QtCore.QPointF(rect.left() + rect.width() * (0.2 + 0.6 * (step % 11) / 10),
                               rect.center().y())
        plot.scene().sigMouseMoved.emit(hover)
        # Time the readout on every frame without inserting the proxy's idle wait.
        window._mouse_proxy.flush()
        paint_frame(application)
        frames.append((time.perf_counter_ns() - start) / 1e6)
    return np.asarray(frames)


def load_offscreen_fonts(application):
    if sys.platform == "win32" and not QtGui.QFontDatabase.families():
        fonts = Path(os.environ["WINDIR"]) / "Fonts"
        for name in ("segoeui.ttf", "segoeuib.ttf", "seguisb.ttf", "seguisym.ttf", "consola.ttf"):
            QtGui.QFontDatabase.addApplicationFont(str(fonts / name))
        application.setFont(QtGui.QFont("Segoe UI", 9))


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, default=ROOT / "build" / "plot_perf")
    args = parser.parse_args()
    args.output.mkdir(parents=True, exist_ok=True)
    guard = hardware_guard.install()
    from adwin_comms import app as comms
    from rapidpy_common.glass import apply_glassmorphism_theme

    application = QtWidgets.QApplication([])
    load_offscreen_fonts(application)
    apply_glassmorphism_theme(application)
    with tempfile.TemporaryDirectory(prefix="rapid-plot-") as directory, (
        patch.object(comms, "CONFIG_PATH", Path(directory) / "adwin.json")
    ), patch.object(comms.AdwinCommsApp, "_try_init_dll", new=lambda self: None):
        window = comms.AdwinCommsApp()
        window.setAttribute(QtCore.Qt.WidgetAttribute.WA_DontShowOnScreen)
        window.show()
        application.processEvents()
        window.setMaximumSize(16777215, 16777215)
        window.resize(1440, 900)
        application.processEvents()
        render_capture(application, window, 2, args.output)
        render_capture(application, window, 60, args.output)
        frames = benchmark(application, window)
        p50, p95 = np.percentile(frames, [50, 95])
        print(f"{len(frames)} frames at {window.width()}x{window.height()}: "
              f"p50 {p50:.2f} ms, p95 {p95:.2f} ms, max {frames.max():.2f} ms", flush=True)
        with warnings.catch_warnings():
            warnings.filterwarnings("ignore", message="Failed to disconnect", category=RuntimeWarning)
            window.close()
            window.deleteLater()
            QtCore.QCoreApplication.sendPostedEvents(None, QtCore.QEvent.Type.DeferredDelete)
    if guard.attempts:
        print(f"Hardware guard blocked {len(guard.attempts)} attempts.", file=sys.stderr)
    return int(p95 >= 33 or bool(guard.attempts))


if __name__ == "__main__":
    raise SystemExit(main())
