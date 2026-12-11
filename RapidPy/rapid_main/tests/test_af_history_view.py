"""Offscreen Qt tests for the AF Tuner AfHistoryView widget."""

from __future__ import annotations

import csv
import json
import math
import os
from pathlib import Path
import tempfile
import threading
import unittest
from unittest.mock import patch

from PySide6 import QtCore, QtWidgets

from af_tuner.history_view import AfHistoryView
from rapidpy_common import af_history


def _make_sine_buffers(
    *,
    freq_hz: float = 877.0,
    io_rate_hz: float = 25000.0,
    duration_s: float = 0.08,
    drive_v: float = 2.4,
    monitor_v: float = 1.6,
    harmonic3_frac: float = 0.008,
    clip_adc: bool = False,
) -> tuple[list[int], list[int], float]:
    dt = 1.0 / io_rate_hz
    n = max(64, int(round(duration_s * io_rate_hz)))
    adc: list[int] = []
    dac: list[int] = []
    scale = 32768.0 / 10.0
    for i in range(n):
        t = i * dt
        env = min(t / (0.22 * duration_s), 1.0, max(0.0, (duration_s - t) / (0.28 * duration_s)))
        phase = 2.0 * math.pi * freq_hz * t
        d_val = drive_v * env * math.sin(phase)
        m_val = monitor_v * env * (math.sin(phase) + harmonic3_frac * math.sin(3.0 * phase + 0.25))
        if clip_adc:
            m_val *= 8.5
        dac_code = min(65535, max(0, 32768 + round(d_val * scale)))
        adc_code = min(65535, max(0, 32768 + round(m_val * scale)))
        dac.append(dac_code)
        adc.append(adc_code)
    return adc, dac, dt


def populate_synthetic_history(history: af_history.AfHistory) -> dict[str, str]:
    """Populate a temporary AfHistory with realistic synthetic firings."""
    axial_cal = af_history.coil_calibration("FW Bell 908A 2026-12-01", [[1.0, 20.0], [2.5, 50.0], [4.0, 80.0]])
    trans_cal = af_history.coil_calibration("FW Bell 908A 2026-12-01", [[1.0, 18.0], [2.5, 45.0], [4.0, 72.0]])
    guard_ev = {
        "source": "FW Bell 908A 2026-12-01",
        "drive_cap_v": 4.2,
        "tolerance": 0.18,
        "settle_s": 0.10,
        "enabled": True,
    }
    ids: dict[str, str] = {}

    # 1. Clean ADwin loopback baseline (coils off)
    adc_lb, dac_lb, dt = _make_sine_buffers(freq_hz=877.0, drive_v=2.0, monitor_v=1.99, harmonic3_frac=0.002)
    ids["loopback_ok"] = history.append(
        {
            "utc": "2026-12-10T14:00:00+00:00",
            "source": "adwin_comms",
            "operation": "sine_loopback",
            "coil": "off",
            "outcome": "ok",
            "specimen": None,
            "timestep_s": dt,
            "board": 1,
            "process": 1,
            "process_file": "VB6/ADwin/sineout.T91",
            "firmware_version": "T91-v2.4",
            "ramp_dac_chan": 1,
            "monitor_adc_chan": 1,
            "ramp": {
                "sine_freq_hz": 877.0,
                "io_rate_hz": 25000.0,
                "ramp_mode": 3,
                "duration_s": 0.08,
                "ramp_up_slope_vps": 120.0,
                "ramp_down_slope_vps": 120.0,
                "amplitude_v": 2.0,
            },
        },
        adc_lb,
        dac_lb,
    )

    # 2. Calibrated axial firing with 908A peak (specimen R42-A)
    adc_a1, dac_a1, dt = _make_sine_buffers(freq_hz=877.0, drive_v=2.5, monitor_v=1.50, harmonic3_frac=0.009)
    ids["axial_cal_1"] = history.append(
        {
            "utc": "2026-12-10T14:15:00+00:00",
            "source": "rapid_main",
            "operation": "af_treatment",
            "coil": "axial",
            "outcome": "ok",
            "specimen": "R42-A",
            "timestep_s": dt,
            "commanded_peak_mT": 30.0,
            "gaussmeter_peak_mT": 29.8,
            "calibration": axial_cal,
            "guard_mode": "calibrated",
            "guard": guard_ev,
            "programmed_drive_v": 2.5,
            "board": 1,
            "process": 1,
            "process_file": "VB6/ADwin/sineout.T91",
            "firmware_version": "T91-v2.4",
            "ramp_dac_chan": 1,
            "monitor_adc_chan": 1,
            "ramp": {
                "sine_freq_hz": 877.0,
                "io_rate_hz": 25000.0,
                "ramp_mode": 2,
                "hold_ms": 80,
                "slope_up": 80.0,
                "slope_down": 60.0,
            },
        },
        adc_a1,
        dac_a1,
    )

    # 3. Calibrated transverse firing with 908A peak (specimen R42-A)
    adc_t1, dac_t1, dt = _make_sine_buffers(freq_hz=1000.0, drive_v=2.2, monitor_v=1.42, harmonic3_frac=0.011)
    ids["trans_cal_1"] = history.append(
        {
            "utc": "2026-12-10T14:22:00+00:00",
            "source": "rapid_main",
            "operation": "af_treatment",
            "coil": "transverse",
            "outcome": "ok",
            "specimen": "R42-A",
            "timestep_s": dt,
            "commanded_peak_mT": 25.0,
            "gaussmeter_peak_mT": 25.4,
            "calibration": trans_cal,
            "guard_mode": "calibrated",
            "guard": guard_ev,
            "programmed_drive_v": 2.2,
            "board": 1,
            "process": 1,
            "process_file": "VB6/ADwin/sineout.T91",
            "firmware_version": "T91-v2.4",
            "ramp_dac_chan": 1,
            "monitor_adc_chan": 1,
            "ramp": {
                "sine_freq_hz": 1000.0,
                "io_rate_hz": 25000.0,
                "ramp_mode": 2,
                "hold_ms": 80,
                "slope_up": 80.0,
                "slope_down": 60.0,
            },
        },
        adc_t1,
        dac_t1,
    )

    # 4. Commissioning firing in AF Tuner (uncalibrated, ratio drift warning + higher THD)
    adc_comm, dac_comm, dt = _make_sine_buffers(freq_hz=877.0, drive_v=1.8, monitor_v=0.92, harmonic3_frac=0.065)
    ids["commissioning"] = history.append(
        {
            "utc": "2026-12-11T08:05:00+00:00",
            "source": "af_tuner",
            "operation": "dense_capture",
            "coil": "axial",
            "outcome": "ok",
            "specimen": "BENCH-CAL",
            "timestep_s": dt,
            "gaussmeter_peak_mT": 18.6,
            "guard_mode": "commissioning",
            "guard": {"drive_cap_v": 3.0, "enabled": False, "ratio_drift_tolerance": 0.30},
            "guard_warning": "AF commissioning ratio drift for axial at 877 Hz: monitor/DAC is 0.511, early baseline 0.600.",
            "programmed_drive_v": 1.8,
            "board": 1,
            "process": 1,
            "process_file": "VB6/ADwin/sineout.T91",
            "firmware_version": "T91-v2.4",
            "ramp_dac_chan": 1,
            "monitor_adc_chan": 1,
            "ramp": {
                "sine_freq_hz": 877.0,
                "io_rate_hz": 25000.0,
                "ramp_mode": 3,
                "duration_s": 0.08,
                "ramp_up_slope_vps": 150.0,
                "ramp_down_slope_vps": 150.0,
                "amplitude_v": 1.8,
            },
        },
        adc_comm,
        dac_comm,
    )

    # 5. Clipped loopback diagnostic check (ADwin loopback, clipped ADC)
    adc_lb2, dac_lb2, dt = _make_sine_buffers(freq_hz=877.0, drive_v=2.0, monitor_v=1.98, clip_adc=True)
    ids["loopback_clipped"] = history.append(
        {
            "utc": "2026-12-11T08:12:00+00:00",
            "source": "adwin_comms",
            "operation": "sine_loopback",
            "coil": "off",
            "outcome": "ok",
            "specimen": None,
            "timestep_s": dt,
            "board": 1,
            "process": 1,
            "process_file": "VB6/ADwin/sineout.T91",
            "firmware_version": "T91-v2.4",
            "ramp_dac_chan": 1,
            "monitor_adc_chan": 1,
            "ramp": {
                "sine_freq_hz": 877.0,
                "io_rate_hz": 25000.0,
                "ramp_mode": 3,
                "duration_s": 0.08,
                "ramp_up_slope_vps": 120.0,
                "ramp_down_slope_vps": 120.0,
                "amplitude_v": 2.0,
            },
        },
        adc_lb2,
        dac_lb2,
    )

    # 6. Aborted guard firing (calibrated axial, monitor mismatch trip)
    adc_ab, dac_ab, dt = _make_sine_buffers(freq_hz=877.0, drive_v=3.2, monitor_v=1.05, harmonic3_frac=0.014)
    ids["aborted_guard"] = history.append(
        {
            "utc": "2026-12-11T08:20:00+00:00",
            "source": "rapid_main",
            "operation": "af_treatment",
            "coil": "axial",
            "outcome": "aborted",
            "specimen": "R42-B",
            "timestep_s": dt,
            "commanded_peak_mT": 45.0,
            "calibration": axial_cal,
            "guard_mode": "calibrated",
            "guard": guard_ev,
            "guard_trip": (
                "AF readback guard: monitor too low (1.05 V, expected 1.57–2.27 V at 3.20 V DAC). "
                "Verified outputs zeroed."
            ),
            "message": "AF readback guard: monitor too low (1.05 V, expected 1.57–2.27 V at 3.20 V DAC).",
            "programmed_drive_v": 3.2,
            "board": 1,
            "process": 1,
            "process_file": "VB6/ADwin/sineout.T91",
            "firmware_version": "T91-v2.4",
            "ramp_dac_chan": 1,
            "monitor_adc_chan": 1,
            "ramp": {
                "sine_freq_hz": 877.0,
                "io_rate_hz": 25000.0,
                "ramp_mode": 2,
                "hold_ms": 80,
                "slope_up": 80.0,
                "slope_down": 60.0,
            },
        },
        adc_ab,
        dac_ab,
    )

    # 7. Newest healthy calibrated axial firing with 908A peak (for default selection)
    adc_a2, dac_a2, dt = _make_sine_buffers(freq_hz=877.0, drive_v=3.0, monitor_v=1.82, harmonic3_frac=0.007)
    ids["axial_cal_2"] = history.append(
        {
            "utc": "2026-12-11T08:30:00+00:00",
            "source": "rapid_main",
            "operation": "af_treatment",
            "coil": "axial",
            "outcome": "ok",
            "specimen": "R42-B",
            "timestep_s": dt,
            "commanded_peak_mT": 36.0,
            "gaussmeter_peak_mT": 36.2,
            "calibration": axial_cal,
            "guard_mode": "calibrated",
            "guard": guard_ev,
            "programmed_drive_v": 3.0,
            "board": 1,
            "process": 1,
            "process_file": "VB6/ADwin/sineout.T91",
            "firmware_version": "T91-v2.4",
            "ramp_dac_chan": 1,
            "monitor_adc_chan": 1,
            "ramp": {
                "sine_freq_hz": 877.0,
                "io_rate_hz": 25000.0,
                "ramp_mode": 2,
                "hold_ms": 80,
                "slope_up": 80.0,
                "slope_down": 60.0,
            },
        },
        adc_a2,
        dac_a2,
    )

    return ids


class AfHistoryViewTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        cls.app = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])

    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory(prefix="af-hist-view-test-")
        self.addCleanup(self._tmp.cleanup)
        self.root = Path(self._tmp.name) / "history"
        self.history = af_history.AfHistory(self.root)
        self.ids = populate_synthetic_history(self.history)

    def _create_view(self) -> AfHistoryView:
        view = AfHistoryView(history=self.history)
        self.addCleanup(self._dispose_view, view)
        self.assertTrue(view.wait_for_idle(5000))
        return view

    @staticmethod
    def _dispose_view(view: AfHistoryView) -> None:
        view.shutdown()
        view.close()
        view.deleteLater()
        QtWidgets.QApplication.processEvents()

    def test_initial_load_uses_previews_without_decompression(self) -> None:
        with patch.object(af_history, "decompress_counts", side_effect=AssertionError("UI decompressed on preview")):
            view = self._create_view()
            self.assertEqual(view.table.rowCount(), 7)
            self.assertEqual(view.selected_firing_ids(), [self.ids["axial_cal_2"]])
            self.assertIn("Down-sampled preview", view.wave_mode_chip.text())
            self.assertIn("Field (mT)", view.wave_unit_chip.text())
            # Details panel shows calibration, firmware, and clean alert
            self.assertIn("FW Bell 908A", view._prov_fields["cal_src"].text())
            self.assertIn("T91-v2.4", view._prov_fields["firmware"].text())
            self.assertIn("877.000 Hz", view._ramp_fields["freq"].text())

    def test_filters_narrow_table_and_clear_restores_all(self) -> None:
        view = self._create_view()

        # Loopback only
        view.chk_loopback_only.setChecked(True)
        self.assertTrue(view.wait_for_idle())
        self.assertEqual(set(view._records_by_id), {self.ids["loopback_ok"], self.ids["loopback_clipped"]})

        # Clear filters restores all 7
        view._clear_filters()
        self.assertTrue(view.wait_for_idle())
        self.assertEqual(view.table.rowCount(), 7)

        # Guard mode = commissioning
        idx = view.guard_combo.findData("commissioning")
        view.guard_combo.setCurrentIndex(idx)
        self.assertTrue(view.wait_for_idle())
        self.assertEqual(list(view._records_by_id), [self.ids["commissioning"]])

        # Outcome = aborted
        view._clear_filters()
        self.assertTrue(view.wait_for_idle())
        view.outcome_combo.setCurrentIndex(view.outcome_combo.findData("aborted"))
        self.assertTrue(view.wait_for_idle())
        self.assertEqual(list(view._records_by_id), [self.ids["aborted_guard"]])

        # Specimen substring (case-insensitive)
        view._clear_filters()
        self.assertTrue(view.wait_for_idle())
        view.specimen_edit.setText("r42-a")
        self.assertTrue(view.wait_for_idle())
        self.assertEqual(set(view._records_by_id), {self.ids["axial_cal_1"], self.ids["trans_cal_1"]})

        # Coil = transverse
        view.coil_combo.setCurrentIndex(view.coil_combo.findData("transverse"))
        self.assertTrue(view.wait_for_idle())
        self.assertEqual(list(view._records_by_id), [self.ids["trans_cal_1"]])

        # Date range: 2026-12-10 only
        view._clear_filters()
        self.assertTrue(view.wait_for_idle())
        view.start_date_edit.setDate(QtCore.QDate(2026, 12, 10))
        view.end_date_edit.setDate(QtCore.QDate(2026, 12, 10))
        view.chk_date_range.setChecked(True)
        self.assertTrue(view.wait_for_idle())
        self.assertEqual(
            set(view._records_by_id),
            {self.ids["loopback_ok"], self.ids["axial_cal_1"], self.ids["trans_cal_1"]},
        )

    def test_multiselect_overlay_legend_and_crosshair_readout(self) -> None:
        view = self._create_view()
        view.select_firing_ids([self.ids["axial_cal_2"], self.ids["trans_cal_1"]])
        self.assertTrue(view.wait_for_idle())
        self.assertEqual(len(view._current_traces), 2)
        self.assertIn("2 selected", view.table_summary.text())
        legend_labels = [lbl.text for _, lbl in view._wave_legend.items]
        self.assertTrue(any("axial" in lbl for lbl in legend_labels))
        self.assertTrue(any("transverse" in lbl for lbl in legend_labels))
        self.assertTrue(any("Drive env" in lbl for lbl in legend_labels))
        self.assertTrue(any("Commanded peak" in lbl for lbl in legend_labels))
        self.assertTrue(any("908A peak" in lbl for lbl in legend_labels))

        readout = view.update_crosshair_readout(25.0, 18.5)
        self.assertIn("25.00 ms", readout)
        self.assertIn("18.500 mT", readout)
        self.assertIn("Drive env =", readout)

    def test_aborted_guard_and_commissioning_details_surface_warnings(self) -> None:
        view = self._create_view()

        # Aborted guard firing shows guard trip in error alert box
        view.select_firing_ids([self.ids["aborted_guard"]])
        self.assertTrue(view.wait_for_idle())
        self.assertEqual(view.alert_box.property("level"), "error")
        self.assertIn("GUARD TRIP", view.alert_text.text())
        self.assertIn("monitor too low", view.alert_text.text())
        self.assertIn("ABORTED", view.detail_outcome_chip.text())

        # Commissioning firing shows warning + switches to Monitor (V) since uncalibrated
        view.select_firing_ids([self.ids["commissioning"]])
        self.assertTrue(view.wait_for_idle())
        self.assertEqual(view.alert_box.property("level"), "warning")
        self.assertIn("COMMISSIONING MODE", view.alert_text.text())
        self.assertIn("GUARD WARNING", view.alert_text.text())
        self.assertIn("Monitor (V)", view.wave_unit_chip.text())

        # Clipped loopback shows ADC CLIPPED error & LOOPBACK chain chip
        view.select_firing_ids([self.ids["loopback_clipped"]])
        self.assertTrue(view.wait_for_idle())
        self.assertIn("ADC CLIPPED", view.alert_text.text())
        self.assertIn("ADwin loopback", view.detail_chain_chip.text())

    def test_trend_plots_include_coil_loopback_and_908a_series(self) -> None:
        view = self._create_view()
        ratio_labels = {lbl.text for _, lbl in view._ratio_legend.items}
        peak_labels = {lbl.text for _, lbl in view._peak_legend.items}
        self.assertIn("Axial coil", ratio_labels)
        self.assertIn("Transverse coil", ratio_labels)
        self.assertIn("ADwin loopback", ratio_labels)
        self.assertIn("Axial cmd", peak_labels)
        self.assertIn("Axial est", peak_labels)
        self.assertIn("Transverse est", peak_labels)
        self.assertIn("908A peak", peak_labels)

        view.set_trend_mode("ratio")
        self.assertTrue(view.peak_plot_frame.isHidden())
        self.assertFalse(view.ratio_plot_frame.isHidden())
        view.set_trend_mode("peak")
        self.assertFalse(view.peak_plot_frame.isHidden())
        self.assertTrue(view.ratio_plot_frame.isHidden())
        view.set_trend_mode("both")
        self.assertFalse(view.peak_plot_frame.isHidden())
        self.assertFalse(view.ratio_plot_frame.isHidden())

    def test_full_resolution_load_and_csv_export_run_off_ui_thread(self) -> None:
        view = self._create_view()
        ui_thread = threading.get_ident()
        observed_threads: list[int] = []

        orig_load = self.history.load_waveform

        def tracked_load(fid: str):
            observed_threads.append(threading.get_ident())
            return orig_load(fid)

        with patch.object(self.history, "load_waveform", side_effect=tracked_load):
            view.load_full_resolution()
            self.assertTrue(view.wait_for_idle(5000))

        self.assertEqual(len(observed_threads), 1)
        self.assertNotEqual(observed_threads[0], ui_thread)
        self.assertTrue(view._current_full_res)
        self.assertIn("Full (", view.wave_mode_chip.text())

        # Export CSV off UI thread
        csv_path = Path(self._tmp.name) / "exported_firing.csv"
        exported: list[str] = []
        view.export_finished.connect(exported.append)
        view.export_firing_csv(self.ids["axial_cal_2"], csv_path)
        self.assertTrue(view.wait_for_idle(5000))
        self.assertEqual(exported, [str(csv_path)])
        self.assertTrue(csv_path.is_file())
        with csv_path.open("r", encoding="utf-8", newline="") as handle:
            meta = json.loads(handle.readline()[2:])
            rows = list(csv.DictReader(handle))
        self.assertEqual(meta["id"], self.ids["axial_cal_2"])
        self.assertEqual(len(rows), 2000)

    def test_auto_refresh_picks_up_newly_recorded_firing(self) -> None:
        view = self._create_view()
        self.assertEqual(view.table.rowCount(), 7)

        adc_new, dac_new, dt = _make_sine_buffers(freq_hz=877.0, drive_v=2.8, monitor_v=1.70)
        new_id = self.history.append(
            {
                "utc": "2026-12-11T08:45:00+00:00",
                "source": "af_tuner",
                "operation": "auto_tune",
                "coil": "axial",
                "outcome": "ok",
                "specimen": "R42-C",
                "timestep_s": dt,
                "guard_mode": "calibrated",
                "ramp": {"sine_freq_hz": 877.0, "io_rate_hz": 25000.0},
            },
            adc_new,
            dac_new,
        )

        # Trigger fingerprint check directly (same method invoked by watcher/poll timer)
        view._check_and_refresh_if_changed()
        self.assertTrue(view.wait_for_idle(5000))
        self.assertEqual(view.table.rowCount(), 8)
        self.assertIn(new_id, view._records_by_id)


if __name__ == "__main__":
    unittest.main()
