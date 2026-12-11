import unittest
from statistics import mean

from rapid_main.af_treatment import plan_calibrated_af_ramp
from rapid_main.autocal import CalibrationRegistryError, Coil, MeterChoice, PreconditionCode, ProcedureId, Quality, Sweep, SweepRequest
from rapid_main.autocal.evidence import parse_json, write_object
from rapid_main.autocal.simulation import SimulatedPeakMeter

from test_autocal_af import configured, curve_request
from test_autocal_runner import ServiceFixture


class RegistryTests(ServiceFixture):
    def activate(self, record, *, rollback=False):
        proposed = self.service.prepare_apply(record.record_id, reason="fixture apply", rollback=rollback)
        proposed.save(self.config_path)
        self.config = proposed
        self.service = self.new_service()
        self.assertEqual(self.service.reconcile_apply(self.config), "activated")
        self.assertEqual(self.service.reconcile_apply(self.config), "none")
        return proposed

    def test_preview_rejects_over_cap_drive_predicted_by_applied_curve(self):
        report = self.run_sweep()
        self.activate(self.service.approve(report.run_id, notes="fixture"))
        self.service.preview(curve_request(max_drive_v=.85))
        self.assert_refused(PreconditionCode.INVALID_REQUEST,
                            lambda: self.service.preview(curve_request(max_drive_v=.95)))
        self.assertEqual(len(self.station.ramps), len(report.attempts))

    def test_registry_refuses_live_artifact_with_simulation_meter(self):
        self.make_meter = lambda: SimulatedPeakMeter(self.station, clock=self.clock)
        report = self.run_sweep()
        self.assertTrue(report.safe_state_confirmed)
        self.assertEqual(report.quality, Quality.PASS)
        with self.assertRaisesRegex(CalibrationRegistryError, "live meter profile"):
            self.service.approve(report.run_id, notes="fixture")

    def test_approval_retry_cancelled_close_crash_recovery_pinned_cap_and_rollback(self):
        report = self.run_sweep()
        approved = self.service.approve(report.run_id, notes="fixture")
        self.assertEqual(self.service.approve(report.run_id, notes="fixture"), approved)
        self.assertEqual(self.service.records(Coil.AXIAL).awaiting_apply[0].record_id, approved.record_id)
        self.block = "Fake lease owner"
        self.assert_refused(PreconditionCode.STATION_BUSY,
                            lambda: self.service.prepare_apply(approved.record_id, reason="busy"))
        self.block = ""
        original = self.config
        proposed = self.service.prepare_apply(approved.record_id, reason="fixture apply")
        self.assertEqual(proposed.af_demag.axial_hardware_field_cap_mT, 10)
        self.assertEqual(proposed.af_demag.calibration_source, original.af_demag.calibration_source)
        self.assertEqual(proposed.af_demag.axial_drive_calibration, [
            [mean(attempt.ramp_peak_v for attempt in report.attempts if attempt.point_index == point.point_index),
             point.monitor_mean_v, point.field_mean_mT]
            for point in report.points if point.sweep == Sweep.UP
        ])
        self.assertEqual(self.service.reconcile_apply(original), "cancelled")
        self.activate(approved)
        treatment = plan_calibrated_af_ramp("AF", 3, "axial", self.config.af_demag)
        self.assertAlmostEqual(treatment.monitor_peak_v, .3, places=3)
        self.assertEqual(self.service.records(Coil.AXIAL).active.record_id, approved.record_id)

        lower = self.run_sweep(self.service.preview(curve_request(min_drive_v=.25, max_drive_v=.45)))
        newer = self.service.approve(lower.run_id, notes="second")
        self.activate(newer)
        self.assertEqual(self.config.af_demag.axial_hardware_field_cap_mT, 10)
        self.assertLess(self.config.af_demag.axial_max_mT, proposed.af_demag.axial_max_mT)
        self.assertEqual(self.service.records(Coil.AXIAL).prior_approved[0].record_id, approved.record_id)
        self.service.invalidate(newer.record_id, reason="fixture invalidation")
        self.assertIn("ineligible", self.service.af_admission_reason("axial"))
        self.activate(approved, rollback=True)
        self.assertEqual(self.config.af_demag.axial_max_mT, proposed.af_demag.axial_max_mT)
        self.assertEqual(self.config.af_demag.axial_drive_calibration, proposed.af_demag.axial_drive_calibration)
        self.assertFalse(self.service.af_admission_reason("axial"))
        self.assertNotEqual(self.service.records(Coil.AXIAL).run_to_record, ())

    def test_verification_does_not_write_settings_or_registry_and_cannot_approve(self):
        self.config = configured(active=True)
        self.config.save(self.config_path)
        settings = self.config_path.read_bytes()
        registry = self.service._registry.registry
        request = SweepRequest(ProcedureId.AF_VERIFY_AXIAL, MeterChoice.AUTO_USB)
        for drift, quality in ((5, Quality.WARN), (10, Quality.FAIL)):
            self.make_meter = lambda: SimulatedPeakMeter(self.station, clock=self.clock, drift_pct=drift)
            report = self.run_sweep(self.service.preview(request))
            self.assertEqual(report.quality, quality)
            self.assertIsNone(report.proposal)
            with self.assertRaises(CalibrationRegistryError):
                self.service.approve(report.run_id, notes="attempt")
        self.assertEqual(self.config_path.read_bytes(), settings)
        self.assertFalse(registry.root.exists())

    def test_registry_rejects_bad_artifacts_and_direct_activation(self):
        report = self.run_sweep()
        registry = self.service._registry.registry
        original = parse_json(report.artifact_path.read_bytes())
        for changes in ({"simulated": True}, {"state": "CANCELLED"}, {"status": "FAIL"}, {"passed": False},
                        {"procedure_id": ProcedureId.AF_VERIFY_AXIAL}, {"journal_sha256": "0" * 64}):
            with self.subTest(changes=changes):
                write_object(report.artifact_path, {**original, **changes})
                with self.assertRaises(CalibrationRegistryError):
                    registry.approve(report.artifact_path, approved_by="operator", activate=False)
        del original["simulated"]
        write_object(report.artifact_path, original)
        with self.assertRaises(CalibrationRegistryError):
            registry.approve(report.artifact_path, approved_by="operator", activate=False)
        write_object(report.artifact_path, {**original, "simulated": False})
        with self.assertRaises(CalibrationRegistryError):
            registry.approve(report.artifact_path, approved_by="operator")
        record = self.service.approve(report.run_id, notes="fixture")
        with self.assertRaises((CalibrationRegistryError, FileNotFoundError)):
            registry.activate(record.record_id, operator="operator", reason="direct")

    def test_reconcile_blocks_mismatched_saved_settings_and_retains_intent(self):
        report = self.run_sweep()
        record = self.service.approve(report.run_id, notes="fixture")
        intended = self.service.prepare_apply(record.record_id, reason="fixture")
        unknown = configured()
        unknown.general.data_dir = "unexpected"
        unknown.save(self.config_path)
        self.assertEqual(self.service.reconcile_apply(unknown), "blocked")
        self.assertTrue(self.service._registry.intent_path.exists())
        self.assertIn("neither side", self.service.station_state().reason)
        intended.save(self.config_path)
        self.config = intended
        self.assertEqual(self.service.reconcile_apply(intended), "activated")

    def test_warn_approval_requires_acknowledgement_and_reason(self):
        self.config = configured(active=True)
        self.config.save(self.config_path)
        self.make_meter = lambda: self.live_meter(drift_pct=6)
        request = curve_request(min_drive_v=.25, max_drive_v=.45)
        report = self.run_sweep(self.service.preview(request))
        self.assertEqual(report.quality, Quality.WARN)
        with self.assertRaises(CalibrationRegistryError):
            self.service.approve(report.run_id, notes="fixture drift")
        with self.assertRaises(ValueError):
            self.service.approve(report.run_id, notes=" ", acknowledge_warn=True)
        record = self.service.approve(report.run_id, notes="fixture drift", acknowledge_warn=True)
        self.assertEqual(record.notes, "fixture drift")
