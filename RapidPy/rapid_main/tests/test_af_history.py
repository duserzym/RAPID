"""Exercise firing history using synthetic counts, subprocesses and fake ADwin I/O."""

import csv
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta, timezone
import json
import math
import os
from pathlib import Path
import random
import sqlite3
import tempfile
from threading import Event
import unittest
from unittest.mock import Mock, call, patch

from af_tuner.history import FiringHistory
from hardware_guard import run_guarded_python
from rapidpy_common import af_history
from rapidpy_common.adwin_af import AdwinError, AdwinRampRequest
import test_dense_capture_contracts as dense_fakes


def _metadata(**updates):
    return dict({"utc": "2026-11-12T15:00:00+00:00", "source": "rapid_main", "coil": "axial",
                 "outcome": "ok", "timestep_s": .00004, "ramp": {"sine_freq_hz": 877.0}}, **updates)


def _synthetic_counts(noise_counts):
    rng = random.Random(7352)
    counts = []
    for index in range(75_000):
        t = index / 25000
        envelope = min(t / .35, 1.0, max(0.0, (2.87 - t) / 1.87))
        volts = 3.8 * envelope * (math.sin(2 * math.pi * 877 * t) + .001 * math.sin(6 * math.pi * 877 * t + .3))
        counts.append(round(volts * 3276.8 + rng.gauss(0, noise_counts)) + 32768)
    return counts


class AfHistoryTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name) / "history"
        self.history = af_history.AfHistory(self.root)
        enabled = patch.dict(os.environ, {"RAPID_AF_HISTORY_DISABLED": "0", "RAPID_AF_HISTORY_DIR": str(self.root)})
        enabled.start()
        self.addCleanup(enabled.stop)

    def test_waveform_is_lossless_signed_calibrated_and_exportable(self):
        calibration = af_history.coil_calibration("fixture", [[1., 10.], [2., 25.]])
        counts = [0, 65535, 32768, 32767, 36045] * 457
        firing_id = self.history.append(_metadata(calibration=calibration, commanded_peak_mT=15.), counts)
        trace = self.history.load_waveform(firing_id)
        self.assertEqual(trace.raw_adc_counts, counts)
        self.assertEqual(trace.metadata["peak_sample_index"], 0)
        self.assertEqual(trace.metadata["estimated_peak_mT"], 145.)
        self.assertEqual(trace.field_mT[0], -145.)
        self.assertEqual(trace.monitor_v[:3], [-10., 10. - 20. / 65536, 0.])
        self.assertEqual(trace.time_s[-1], (len(counts) - 1) * .00004)
        with patch.object(af_history, "decompress_counts", side_effect=AssertionError("preview decompressed raw data")):
            preview, second = self.history.compare([firing_id, firing_id])
            self.assertEqual(preview, second)
            self.assertLessEqual(len(preview.time_s), 1024)
            self.assertEqual(min(preview.monitor_v), -10.)
            self.assertEqual(max(preview.monitor_v), max(trace.monitor_v))
        csv_path = self.root / "export.csv"
        self.history.export_csv(firing_id, csv_path)
        with csv_path.open(newline="", encoding="utf-8") as handle:
            self.assertEqual(json.loads(handle.readline()[2:])["calibration"]["id"], calibration["id"])
            samples = list(csv.DictReader(handle))
        self.assertEqual([int(row["raw_adc_count"]) for row in samples], counts)
        self.assertEqual(float(samples[0]["field_mT"]), -145.)

    def test_compression_ratio_and_noisy_signal(self):
        coefficient = round(131072 * math.cos(2 * math.pi * 877 / 25000))
        for noise in (.3, .9):
            with self.subTest(noise=noise):
                counts = _synthetic_counts(noise)
                payload = af_history.compress_counts(counts, coefficient)
                ratio = len(counts) * 2 / len(payload)
                self.assertGreaterEqual(ratio, 5.0 if noise == .3 else 3.5)
                self.assertEqual(af_history.decompress_counts(payload, len(counts), coefficient), counts)
                print(f"AF synthetic ADC {noise:g} count RMS: {len(counts) * 2:,} to {len(payload):,} bytes ({ratio:.2f}x)")

    def _process(self, code, *arguments, timeout):
        env = dict(os.environ, PYTHONPATH=str(Path(af_history.__file__).parents[1]))
        return run_guarded_python(["-c", code, str(self.root), *arguments], env=env, timeout=timeout)

    def test_killed_writer_discards_uncommitted_tail(self):
        first_id = self.history.append(_metadata(), [32768, 42, 101])
        child = self._process("""
import os, pathlib, sqlite3, sys
path = pathlib.Path(sys.argv[1]) / '2026-11.afh.sqlite3'
conn = sqlite3.connect(path)
conn.execute('pragma cache_size=5')
conn.execute('begin immediate')
conn.execute('insert into firings values (?, ?, ?, ?, ?, ?, ?)', ('unfinished', '2026-11', 'test', 'off', 'ok', None, '{}'))
conn.execute(\"insert into waveforms values ('unfinished', 0, '[]', randomblob(2000000))\")
os._exit(42)
""", timeout=15)
        self.assertEqual(child.returncode, 42)
        self.assertTrue((self.root / "2026-11.afh.sqlite3-wal").is_file())
        self.assertEqual([row["id"] for row in self.history.list_firings()], [first_id])
        self.assertEqual(self.history.load_waveform(first_id).raw_adc_counts, [32768, 42, 101])
        self.history.append(_metadata(outcome="fault"))
        self.assertEqual(len(self.history.list_firings()), 2)

    def test_concurrent_processes_share_one_index_and_waveforms(self):
        code = """
import sys
from rapidpy_common.af_history import AfHistory
history = AfHistory(sys.argv[1])
for i in range(16):
    history.append({'utc': '2026-11-22T00:00:00+00:00', 'coil': 'axial', 'source': sys.argv[2],
                    'outcome': 'ok', 'timestep_s': .00004, 'ramp': {'sine_freq_hz': 877}}, [0, i, 65535])
"""
        with ThreadPoolExecutor(max_workers=2) as executor:
            tuner = executor.submit(self._process, code, "af_tuner", timeout=25)
            main = executor.submit(self._process, code, "rapid_main", timeout=25)
            self.assertEqual(tuner.result().returncode, 0)
            self.assertEqual(main.result().returncode, 0)
        results = self.history.list_firings()
        self.assertEqual(len({row["id"] for row in results}), 32)
        for source in ("af_tuner", "rapid_main"):
            self.assertEqual({self.history.load_waveform(row["id"]).raw_adc_counts[1]
                              for row in self.history.list_firings(source=source)}, set(range(16)))

    def test_index_filters_date_range_and_paging_without_waveform_reads(self):
        first_id = self.history.append(_metadata(specimen="R31", measured_peak_v=.3, peak_source="firmware_fpar4"))
        second_id = self.history.append(_metadata(utc="2026-12-01T02:00:00+02:00", specimen="R31", outcome="aborted"))
        third_id = self.history.append(_metadata(utc="2026-12-02T00:00:00+00:00", source="af_tuner", coil="transverse"))
        # A process stopped before its first commit can leave an empty monthly file.
        (self.root / "2027-01.afh.sqlite3").touch()
        with patch.object(af_history, "decompress_counts", side_effect=AssertionError("index decompressed samples")):
            self.assertEqual([row["id"] for row in self.history.list_firings()], [third_id, second_id, first_id])
            self.assertEqual([row["id"] for row in self.history.peak_series(coil="axial", specimen="R31", limit=1, offset=1)], [first_id])
            self.assertEqual([row["id"] for row in self.history.list_firings(outcome="aborted", source="rapid_main",
                             start_utc=datetime(2026, 12, 1, tzinfo=timezone.utc), end_utc="2026-12-02T00:00:00Z")], [second_id])
            self.assertEqual(self.history.load_waveform(first_id).metadata["readback"], "peak_only")
            self.assertEqual(self.history.load_preview(second_id).time_s, [])

    def test_tuner_viewer_pages_and_trends_filter_before_applying_limits(self):
        viewer = FiringHistory(self.root)
        filters = {"coil": "axial", "specimen": "R31", "operation": "capture"}
        matching = _metadata(specimen="R31", operation="capture", measured_peak_v=.25, drive_peak_v=.5,
                             peak_source="firmware_fpar4", drive_peak_source="firmware_fpar5")
        first = self.history.append(matching)
        second = self.history.append(dict(matching, utc="2026-12-01T00:00:00Z", measured_peak_v=.5))
        peak_only = self.history.append(dict(matching, utc="2026-12-02T00:00:00Z", drive_peak_v=None))
        self.history.append(dict(matching, utc="2026-12-03T00:00:00Z", simulated=True))
        self.history.append(dict(matching, utc="2026-12-04T00:00:00Z", ramp={"sine_freq_hz": 900.}))

        with patch.object(af_history, "decompress_counts", side_effect=AssertionError("viewer read full samples")):
            filters.update(frequency_hz=877., simulated=False)
            page = viewer.list_page(page_size=2, **filters)
            self.assertEqual([row["id"] for row in page.firings], [peak_only, second])
            self.assertEqual(page.next_before, (page.firings[-1]["utc"], second))
            self.history.append(dict(matching, utc="2026-12-05T00:00:00Z", drive_peak_v=None))
            next_page = viewer.list_page(page_size=2, before=page.next_before, **filters)
            self.assertEqual([row["id"] for row in next_page.firings], [first])
            self.assertIsNone(next_page.next_before)
            trend = viewer.trend("readback_drive_ratio", limit=2, **filters)
            self.assertEqual([point.metadata["id"] for point in trend], [first, second])
            self.assertEqual([point.value for point in trend], [.5, 1.])
            self.assertEqual(trend[0].utc.utcoffset(), timedelta(0))
            self.assertEqual(trend[0].metadata["readback_drive_source"], ["firmware_fpar4", "firmware_fpar5"])

    def test_tuner_viewer_compares_previews_and_exports_full_samples(self):
        viewer = FiringHistory(self.root)
        adc, dac = [32768, 40000], [32768, 32000, 31000]
        with_waveform = self.history.append(_metadata(), adc, dac)
        without_waveform = self.history.append(_metadata(outcome="aborted"))
        with patch.object(af_history, "decompress_counts", side_effect=AssertionError("viewer read full samples")):
            empty, preview = viewer.compare([without_waveform, with_waveform])
            self.assertEqual((empty.metadata["id"], empty.time_s), (without_waveform, []))
            self.assertEqual(preview, viewer.load_firing(with_waveform))
            self.assertEqual(preview.drive_time_s, [0., .00004, .00008])
            self.assertTrue(preview.drive_envelope_v)
        full = viewer.load_firing(with_waveform, full_resolution=True)
        self.assertEqual((full.raw_adc_counts, full.raw_dac_counts), (adc, dac))
        path = self.root / "viewer.csv"
        viewer.export_csv(with_waveform, path)
        with path.open(newline="", encoding="utf-8") as file:
            self.assertEqual(json.loads(file.readline()[2:])["id"], with_waveform)
            samples = list(csv.DictReader(file))
        self.assertEqual((samples[-1]["raw_adc_count"], samples[-1]["raw_dac_count"]), ("", "31000"))

    def test_observed_calibration_and_dense_capture_reuse_existing_adc_reads(self):
        fixture = dense_fakes.DenseCaptureContractsTests()
        for dense in (False, True):
            with self.subTest(dense=dense):
                controller = fixture.controller()
                controller.get_data_long.return_value = [32768, 33100]
                if dense:
                    method, request = controller.run_dense_loopback, fixture.request()
                    options = {}
                else:
                    controller.get_data_long.return_value = [32768] * 9 + [33100]
                    controller.get_fpar.side_effect = lambda index: {4: .1, 5: .5, 32: 1., 6: .0001, 7: 12.5}[index]
                    method = controller.run_ramp
                    request = AdwinRampRequest(1., 1., .5, 800., .5, "axial", io_rate_hz=10000.)
                    options = {"capture_monitor_peak": True}
                with patch.object(af_history, "_WRITER") as writer, patch("rapidpy_common.adwin_af.time.sleep"):
                    with af_history.firing_context(specimen="X"), af_history.meter_readback() as reading:
                        af_history.run_observed(controller, method, request, source="rapid_main", operation="capture", **options)
                        writer.submit.assert_not_called()
                        reading.peak_mT = 12.3
                observation = writer.submit.call_args.args[0]
                self.assertIs(observation.counts, controller.get_data_long.return_value)
                self.assertEqual(observation.metadata["specimen"], "X")
                self.assertEqual(observation.metadata["gaussmeter_peak_mT"], 12.3)
                self.assertEqual(controller.get_data_long.call_args_list,
                                 [call(31, 1, 2), call(32, 1, 2)] if dense else [call(31, 1, 10)])

    def test_peak_only_and_cancelled_firings_never_add_hardware_reads(self):
        fixture = dense_fakes.DenseCaptureContractsTests()
        controller = fixture.controller()
        controller.get_fpar.side_effect = lambda index: {4: .1, 5: .5, 32: 1., 6: .0001, 7: 12.5}[index]
        request = AdwinRampRequest(1., 1., .5, 800., .5, "axial", ramp_mode=2, io_rate_hz=10000.)
        with patch.object(af_history, "_WRITER") as writer, patch("rapidpy_common.adwin_af.time.sleep"):
            af_history.run_observed(controller, controller.run_ramp, request, source="rapid_main", operation="treatment")
            observed = writer.submit.call_args.args[0]
            self.assertEqual(observed.metadata["peak_source"], "firmware_fpar4")
            self.assertEqual(observed.metadata["measured_peak_v"], .1)
            self.assertIsNone(observed.counts)
            cancel = Mock(side_effect=[False, True])
            controller._dll.ADB_Stop.return_value = 0
            with self.assertRaisesRegex(AdwinError, "cancelled while running"):
                af_history.run_observed(controller, controller.run_ramp, request, source="rapid_main",
                                        operation="treatment", should_cancel=cancel)
            self.assertEqual(writer.submit.call_args.args[0].metadata["outcome"], "aborted")
            controller.get_data_long.assert_not_called()

    def test_history_failures_are_logged_and_do_not_escape_the_observer(self):
        fixture = dense_fakes.DenseCaptureContractsTests()
        controller = fixture.controller()
        warning = Mock(side_effect=RuntimeError("warning handler gone"))
        with (patch.object(af_history, "_WRITER") as writer, patch("rapidpy_common.adwin_af.time.sleep"),
              self.assertLogs(af_history.__name__, "WARNING") as logged):
            writer.submit.side_effect = OSError("queue unavailable")
            result = af_history.run_observed(controller, controller.run_dense_loopback, fixture.request(),
                                             source="af_tuner", operation="capture", warning=warning)
        self.assertEqual(len(result.adc_v), 2)
        self.assertIn("queue unavailable", logged.output[0])
        warning.assert_called_once()

    def test_background_storage_failure_surfaces_warning(self):
        fixture = dense_fakes.DenseCaptureContractsTests()
        controller = fixture.controller()
        observed_warning = Event()
        warning = Mock(side_effect=lambda _: observed_warning.set())
        writer = af_history._HistoryWriter()
        self.root.touch()  # Force a real failure in the storage subprocess.
        with (patch.object(af_history, "_WRITER", writer), patch("rapidpy_common.adwin_af.time.sleep"),
              self.assertLogs(af_history.__name__, "WARNING") as logged):
            try:
                result = af_history.run_observed(controller, controller.run_dense_loopback, fixture.request(),
                                                 source="af_tuner", operation="capture", warning=warning)
                self.assertEqual(len(result.adc_v), 2)
                self.assertTrue(observed_warning.wait(5))
            finally:
                writer.close()
        self.assertIn("could not save", logged.output[0])
        self.assertIn("FileExistsError", warning.call_args.args[0])

    def test_loopback_diagnostics_and_coil_transfer_series(self):
        dt, period = .0001, 100
        sample_count = 1200
        sine = [math.sin(2 * math.pi * i / period) for i in range(sample_count)]
        drive = [32768 + round(10000 * value) for value in sine]
        adc = [32768 + round(6000 * value + 600 * math.sin(6 * math.pi * i / period))
               for i, value in enumerate(sine)]
        coil_id = self.history.append(_metadata(timestep_s=dt, ramp={"sine_freq_hz": 100.},
                                               gaussmeter_peak_mT=12.), adc, drive)
        clipped = [min(65535, max(0, 32768 + round(40000 * value))) for value in sine]
        loopback_id = self.history.append(_metadata(source="adwin_comms", coil="off", timestep_s=dt,
                                                   ramp={"sine_freq_hz": 100.}), clipped, drive)
        coil = self.history.load_waveform(coil_id)
        self.assertEqual(coil.raw_dac_counts, drive)
        self.assertEqual(coil.time_s, coil.drive_time_s)
        self.assertAlmostEqual(coil.metadata["readback_diagnostics"]["thd"], .1, places=3)
        self.assertEqual(coil.metadata["gaussmeter_peak_mT"], 12.)
        self.assertEqual(self.history.transfer_series(coil="axial", limit=1)[0]["id"], coil_id)
        preview = self.history.load_preview(loopback_id)
        self.assertAlmostEqual(max(preview.drive_envelope_v), 10000 * 20 / 65536)
        rows = self.history.list_firings(chain="ADwin loopback")
        self.assertEqual([row["id"] for row in rows], [loopback_id])
        self.assertTrue(rows[0]["readback_diagnostics"]["flat_top"])
        self.assertTrue(rows[0]["readback_diagnostics"]["clipped"])

    def test_version_one_shard_is_readable_and_migrates_on_append(self):
        from contextlib import closing
        self.root.mkdir()
        firing_id = "2026-11-" + "a" * 32
        metadata = _metadata(id=firing_id, measured_peak_mT=1.)
        with closing(sqlite3.connect(self.root / "2026-11.afh.sqlite3")) as conn, conn:
            for sql in af_history._SCHEMA:
                conn.execute(sql)
            conn.execute("PRAGMA user_version=1")
            conn.execute("INSERT INTO firings VALUES (?, ?, ?, ?, ?, ?, ?)",
                         (firing_id, metadata["utc"], "rapid_main", "axial", "ok", None, json.dumps(metadata)))
        self.assertEqual(self.history.load_waveform(firing_id).metadata["estimated_peak_mT"], 1.)
        trend = FiringHistory(self.root).trend("estimated_peak_mT")
        self.assertEqual([(point.metadata["id"], point.value) for point in trend], [(firing_id, 1.)])
        second_id = self.history.append(_metadata(), [32768], [32769])
        self.assertEqual(self.history.load_waveform(second_id).raw_dac_counts, [32769])
        self.assertEqual(len(self.history.list_firings()), 2)

    def test_standalone_writer_only_applies_matching_station_calibration(self):
        config = self.root.parent / "config.json"
        config.write_text(json.dumps({"af_demag": {
            "enabled": True, "system": "ADWIN", "board": 1, "monitor_adc_chan": 1,
            "axial_relay_mask": 3, "transverse_relay_mask": 5, "axial_calibrated": True,
            "axial_frequency_hz": 800., "calibration_source": "fixture", "axial_calibration": [[1., 10.], [2., 20.]],
        }}), encoding="utf-8")
        saved_at = (datetime.now(timezone.utc) - timedelta(minutes=1)).timestamp()
        os.utime(config, (saved_at, saved_at))
        fixture = dense_fakes.DenseCaptureContractsTests()
        controller = fixture.controller()
        writer = af_history._HistoryWriter()
        with (patch.dict(os.environ, {"RAPID_CONFIG": str(config), "RAPID_AF_HISTORY_DIR": str(self.root)}),
              patch.object(af_history, "_WRITER", writer), patch("rapidpy_common.adwin_af.time.sleep")):
            try:
                for frequency in (800., 900.):
                    af_history.run_observed(controller, controller.run_dense_loopback,
                                             fixture.request(sine_freq_hz=frequency), source="af_tuner", operation="capture")
            finally:
                writer.close()
        traces = self.history.compare([row["id"] for row in self.history.list_firings()], preview=False)
        by_frequency = {trace.metadata["ramp"]["sine_freq_hz"]: trace for trace in traces}
        self.assertIsNone(by_frequency[900.].field_mT)
        self.assertEqual(by_frequency[800.].field_mT, [v * 10. for v in by_frequency[800.].monitor_v])

    def test_shared_directory_prefers_override_then_local_storage(self):
        config = self.root.parent / "config.json"
        config.write_text(json.dumps({"general": {"data_dir": str(self.root.parent)}}), encoding="utf-8")
        with patch.dict(os.environ, {"RAPID_AF_HISTORY_DIR": "", "RAPID_CONFIG": str(config),
                                     "LOCALAPPDATA": str(self.root), "XDG_STATE_HOME": str(self.root)}):
            self.assertEqual(af_history.history_directory(), self.root / ("RAPID" if os.name == "nt" else "rapid") / "af_history")
            with patch.dict(os.environ, {"RAPID_AF_HISTORY_DIR": str(self.root)}):
                self.assertEqual(af_history.history_directory(), self.root)
