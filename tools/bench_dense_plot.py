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
from PySide6 import QtCore, QtGui, QtTest, QtWidgets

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


def wheel(plot, pos, delta, modifiers):
    viewport = plot.viewport()
    event = QtGui.QWheelEvent(
        QtCore.QPointF(pos), QtCore.QPointF(viewport.mapToGlobal(pos)),
        QtCore.QPoint(), QtCore.QPoint(0, delta), QtCore.Qt.MouseButton.NoButton,
        modifiers, QtCore.Qt.ScrollPhase.NoScrollPhase, False,
    )
    QtWidgets.QApplication.sendEvent(viewport, event)


def benchmark(application, window) -> dict[str, list[float]]:
    renderer = window._dense_plot
    view = renderer.view
    plot = window._plot
    viewport = plot.viewport()
    full_start, full_end = renderer.x_bounds()
    full_span = full_end - full_start
    frames = {name: [] for name in ("overview", "pan", "x wheel", "y wheel", "box drag", "box release")}
    left_button, right_button = QtCore.Qt.MouseButton.LeftButton, QtCore.Qt.MouseButton.RightButton

    def record(name, start, step):
        rect = view.sceneBoundingRect()
        hover = QtCore.QPointF(rect.left() + rect.width() * (0.2 + 0.6 * (step % 11) / 10),
                               rect.center().y())
        plot.scene().sigMouseMoved.emit(hover)
        # Time the readout on every frame without inserting the proxy's idle wait.
        window._mouse_proxy.flush()
        paint_frame(application)
        frames[name].append((time.perf_counter_ns() - start) / 1e6)

    # Sweep from the full capture to four sample intervals and back. Exercise
    # time navigation both with automatic voltage scaling and with manual y.
    widths = np.geomspace(full_span, 4 * window._capture.timestep_s, 100)
    for step, span in enumerate(np.r_[widths, widths[::-1]]):
        left = full_start + (full_span - span) * (0.15 + 0.7 * (step % 17) / 16)
        action = step % 5
        renderer.auto_y = step % 10 < 5
        if action == 0:
            start = time.perf_counter_ns()
            window._overview_region.setRegion((left, left + span))
            record("overview", start, step)
            continue

        # Set up the time window before timing the input. In particular the
        # voltage wheel must render an unchanged set of waveform vertices.
        view.setXRange(left, left + span, padding=0)
        paint_frame(application)
        rect = view.sceneBoundingRect()
        center = plot.mapFromScene(rect.center())
        if action == 1:
            target = center + QtCore.QPoint(round(rect.width() * 0.08), 14)
            start = time.perf_counter_ns()
            QtTest.QTest.mousePress(viewport, left_button, pos=center)
            QtTest.QTest.mouseMove(viewport, target)
            QtTest.QTest.mouseRelease(viewport, left_button, pos=target)
            record("pan", start, step)
        elif action in (2, 3):
            modifiers = (QtCore.Qt.KeyboardModifier.NoModifier if action == 2
                         else QtCore.Qt.KeyboardModifier.ControlModifier)
            delta = 120 if step % 10 < 5 else -120
            start = time.perf_counter_ns()
            wheel(plot, center, delta, modifiers)
            record("x wheel" if action == 2 else "y wheel", start, step)
        else:
            view.setYRange(-2.6, 2.6, padding=0)
            paint_frame(application)
            size = QtCore.QPoint(round(rect.width() / 4), round(rect.height() / 4))
            start = time.perf_counter_ns()
            QtTest.QTest.mousePress(viewport, right_button, pos=center - size)
            QtTest.QTest.mouseMove(viewport, center + size)
            record("box drag", start, step)
            start = time.perf_counter_ns()
            QtTest.QTest.mouseRelease(viewport, right_button, pos=center + size)
            record("box release", start, step)
    return frames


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
        timings = benchmark(application, window)
        frames = np.concatenate(list(timings.values()))
        p50, p95 = np.percentile(frames, [50, 95])
        print(f"{len(frames)} frames at {window.width()}x{window.height()}: "
              f"p50 {p50:.2f} ms, p95 {p95:.2f} ms, max {frames.max():.2f} ms", flush=True)
        worst_p95 = p95
        for name, samples in timings.items():
            p50, p95 = np.percentile(samples, [50, 95])
            worst_p95 = max(worst_p95, p95)
            print(f"{name}: p50 {p50:.2f} ms, p95 {p95:.2f} ms", flush=True)
        with warnings.catch_warnings():
            warnings.filterwarnings("ignore", message="Failed to disconnect", category=RuntimeWarning)
            window.close()
            window.deleteLater()
            QtCore.QCoreApplication.sendPostedEvents(None, QtCore.QEvent.Type.DeferredDelete)
    if guard.attempts:
        print(f"Hardware guard blocked {len(guard.attempts)} attempts.", file=sys.stderr)
    return int(worst_p95 >= 33 or bool(guard.attempts))


if __name__ == "__main__":
    raise SystemExit(main())
