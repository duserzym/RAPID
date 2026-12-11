from __future__ import annotations

import ctypes
import os
from pathlib import Path
import sys
import tempfile
import time
import unittest
from unittest.mock import patch

if sys.platform == "win32":
    ctypes.windll.kernel32.SetErrorMode(0x8003)
os.environ["QT_QPA_PLATFORM"] = "offscreen"

import numpy as np
import pyqtgraph as pg
from PySide6 import QtCore, QtGui, QtTest, QtWidgets

from adwin_comms import app as comms
from rapidpy_common.dense_plot import DensePlot, DenseSeries, nearest_sample, waveform_curve


class DensePlotTests(unittest.TestCase):
    def setUp(self):
        self.app = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])

    def dispose(self, widget):
        widget.close()
        widget.deleteLater()
        QtCore.QCoreApplication.sendPostedEvents(None, QtCore.QEvent.Type.DeferredDelete)

    def test_peak_envelope_and_partial_blocks(self):
        times = np.arange(100_003, dtype=float)
        values = np.sin(times * 0.33)
        values[[11, 12, 67157, -2]] = [-12, 17, -23, 27]
        data = DenseSeries(times, values)
        for low, high in ((0, 100002), (11, 99001), (13, 100001), (410, 1000)):
            with self.subTest(low=low, high=high):
                x, y = data.visible(low, high, 160)
                self.assertLessEqual(len(x), 160)
                self.assertTrue(np.all(np.diff(x) >= 0))
                np.testing.assert_array_equal(y, values[x.astype(int)])
                inside = y[(x >= low) & (x <= high)]
                expected = values[low:high + 1]
                self.assertEqual((inside.min(), inside.max()), (expected.min(), expected.max()))

    def test_nearest_sample(self):
        times = np.array([0, 2, 5, 9], dtype=float)
        self.assertIsNone(nearest_sample([], 0))
        for target, index in ((-1, 0), (1, 0), (3.51, 2), (9, 3), (999, 3)):
            self.assertEqual(nearest_sample(times, target), index)

    def test_curve_gets_only_pixel_bounded_data_and_exact_samples_when_zoomed(self):
        plot = pg.PlotWidget()
        self.addCleanup(self.dispose, plot)
        plot.resize(640, 320)
        plot.show()
        self.app.processEvents()
        curve = waveform_curve(plot, pen=pg.mkPen("r"))
        renderer = DensePlot(plot, auto_y=True)
        times = np.arange(3_000_000, dtype=float) / 50_000
        values = np.sin(times * 123)
        values[0], values[-1] = -7, 8
        renderer.set_series([(curve, DenseSeries(times, values))])
        renderer.fit()
        self.assertLessEqual(len(curve.xData), 2 * int(renderer.view.width()))
        self.assertEqual((curve.yData.min(), curve.yData.max()), (-7, 8))
        self.assertTrue(curve.opts["clipToView"])
        self.assertTrue(curve.opts["skipFiniteCheck"])
        self.assertFalse(curve.opts["antialias"])
        self.assertEqual(curve.opts["connect"], "all")
        plot.setXRange(times[100_015], times[100_050], padding=0)
        self.app.processEvents()
        np.testing.assert_array_equal(curve.xData, times[100_014:100_052])
        self.assertLess(renderer.view.viewRange()[1][1], 1.2)

    def test_tester_capture_navigation_and_clear(self):
        with tempfile.TemporaryDirectory() as directory, (
            patch.object(comms, "CONFIG_PATH", Path(directory) / "tester.json")
        ), patch.object(comms.AdwinCommsApp, "_try_init_dll", new=lambda self: None):
            window = comms.AdwinCommsApp()
            try:
                window.show()
                times = np.arange(110_001, dtype=float) * 0.00002
                drive = np.cos(times * 2 * np.pi * 100)
                adc = drive / 2
                count = len(times)
                capture = comms.AdwinDenseCaptureResult(
                    times, drive, adc, count, count, 0, count, 0.00002, 500, 0, count,
                )
                window._on_capture_ready(capture)
                deadline = time.monotonic() + 3
                while not window._dense_plot.series and time.monotonic() < deadline:
                    self.app.processEvents()
                    time.sleep(0.005)
                self.assertIs(window._capture, capture)
                self.assertEqual(window._dense_plot.x_bounds(), (times[0], times[-1]))
                view = window._dense_plot.view
                self.assertEqual(view.state["mouseEnabled"], [True, False])
                window._overview_region.setRegion((0.3, 0.7))
                self.app.processEvents()
                np.testing.assert_allclose(view.viewRange()[0], (0.3, 0.7))
                sample = 25003
                scene = view.mapViewToScene(QtCore.QPointF(times[sample] + 0.000003, 0))
                window._on_plot_hover((scene,))
                self.assertEqual(window._cursor_time, times[sample])
                self.assertIn(f"ADC {adc[sample]:+.4f} V", window._plot_readout.text())
                window._btn_periods.click()
                np.testing.assert_allclose(view.viewRange()[0], times[sample] + np.array([-0.025, 0.025]))
                window._btn_fit_plot.click()
                np.testing.assert_allclose(window._overview_region.getRegion(), (times[0], times[-1]))

                plot = window._plot
                viewport = plot.viewport()
                rect = view.sceneBoundingRect()
                start = plot.mapFromScene(rect.center() - QtCore.QPointF(rect.width() / 4, 0))
                end = plot.mapFromScene(rect.center() + QtCore.QPointF(rect.width() / 4, 0))
                button = QtCore.Qt.MouseButton.RightButton
                QtTest.QTest.mousePress(viewport, button, pos=start)
                QtTest.QTest.mouseMove(viewport, start + QtCore.QPoint(12, 0))
                QtTest.QTest.mouseMove(viewport, end)
                QtTest.QTest.mouseRelease(viewport, button, pos=end)
                self.app.processEvents()
                np.testing.assert_allclose(view.viewRange()[0], (0.55, 1.65), atol=0.02)

                local = plot.mapFromScene(rect.center())
                wheel = QtGui.QWheelEvent(
                    QtCore.QPointF(local), QtCore.QPointF(viewport.mapToGlobal(local)),
                    QtCore.QPoint(), QtCore.QPoint(0, 120), QtCore.Qt.MouseButton.NoButton,
                    QtCore.Qt.KeyboardModifier.NoModifier, QtCore.Qt.ScrollPhase.NoScrollPhase, False,
                )
                QtWidgets.QApplication.sendEvent(viewport, wheel)
                lo, hi = view.viewRange()[0]
                self.assertLess(hi - lo, 1.08)

                window._clear_plot()
                self.assertIsNone(window._capture)
                self.assertFalse(window._overview_region.isVisible())
                self.assertIsNone(window._curve_dac.xData)
            finally:
                self.dispose(window)


if __name__ == "__main__":
    unittest.main()
