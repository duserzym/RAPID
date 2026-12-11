"""The two VB6 Clean Coils ramps and their durable output recovery."""

from dataclasses import asdict, replace
from datetime import datetime, timezone
import uuid

from rapidpy_common.af_diagnostic_safety import AfDiagnosticRecord, publish_diagnostic_record, station_profile
from rapidpy_common.af_history import firing_context
from rapidpy_common.hardware_safety import HardwareSafetyError, HardwareSafetyStore, default_safety_path
from rapidpy_common.startup_closeout import owner_of

from .af_treatment import plan_calibrated_af_ramp


class CleanCoilsService:
    def __init__(self, adapter, *, store=None):
        self.adapter = adapter
        self.store = store if store is not None else HardwareSafetyStore(default_safety_path())

    def _profile(self):
        if not self.adapter.is_connected():
            raise HardwareSafetyError("Clean Coils requires the original ADwin connection.")
        config = self.adapter._cfg
        return dict(station_profile(self.adapter._controller), helper="rapid_main_clean_coils",
                    cooler_enabled=config.cooler_enabled, cooler=list(config.cooler_output))

    def pending_recovery(self):
        pending = self.store.pending()
        return self._owns(pending)

    @staticmethod
    def _owns(pending):
        return bool(pending and pending["family"] == "af_diagnostic"
                    and pending["profile"].get("helper") == "rapid_main_clean_coils"
                    and owner_of(pending).app_id == "rapid_main")

    def _finish(self, token, operation, profile, observations, *, error="", recovery=False):
        failures = []
        cooler = self.adapter.recover_cooler if recovery else self.adapter.verify_cooler_off
        for action in (self.adapter.recover_field, cooler):
            try:
                action()
            except Exception as exc:
                failures.append(str(exc))
        record = AfDiagnosticRecord(
            "af-" + uuid.uuid4().hex, "diagnostic", "", operation, datetime.now(timezone.utc).isoformat(),
            error, ". ".join(failures), not failures, tuple(observations),
            schema="rapidpy.af.diagnostic_recovery.v1" if recovery else "rapidpy.af.diagnostic.v1",
        )
        publish_diagnostic_record(self.store, record)
        self.store.finish(token, profile, record)
        if failures:
            raise HardwareSafetyError("Clean Coils output verification failed. " + record.cleanup_error)
        return record

    def run(self, *, operator, cancelled, progress):
        if not operator.strip():
            raise HardwareSafetyError("Sign in before running Clean Coils.")
        profile = self._profile()
        cfg = self.adapter._cfg
        if cfg.ramp_dac_chan != 1 or not 1 <= cfg.monitor_adc_chan <= 16:
            raise HardwareSafetyError("Clean Coils requires DAC 1 for safe zero and a configured ADC in 1..16.")
        ramps = tuple(
            replace(plan_calibrated_af_ramp("Clean Coils", getattr(cfg, f"{coil}_max_mT"), coil, cfg),
                    hold_ms=100, ramp_mode=2 if cfg.enable_analysis else 1)
            for coil in ("axial", "transverse"))
        for ramp in ramps:
            self.adapter.admit_ramp_guard(ramp.coil, ramp.frequency_hz)
        if cancelled():
            raise InterruptedError("Clean Coils cancelled before output.")
        operation = {"action": "clean_coils", "owner_app": "rapid_main",
                     "operator": operator, "ramps": [asdict(ramp) for ramp in ramps]}
        observations = []
        error = ""
        with self.store.operation_lease():
            token = self.store.begin("af_diagnostic", operation, profile, sample_id="diagnostic")
            try:
                with self.adapter.cooling():
                    for ramp in ramps:
                        progress(f"Cleaning the {ramp.coil} coil")
                        with firing_context(operator=operator, step="Clean Coils", pass_index=len(observations) + 1,
                                            operation_token=token):
                            self.adapter._apply_verified_ramp(ramp, cancelled=cancelled, history_operation="clean_coils")
                        observations.append({"coil": ramp.coil, "result": asdict(self.adapter._last_result)})
            except BaseException as exc:
                error = str(exc)
                raise
            finally:
                record = self._finish(token, operation, profile, observations, error=error)
        return record

    def recover(self, *, cancelled, progress, expected=None):
        with self.store.operation_lease():
            pending = self.store.pending()
            if not self._owns(pending):
                raise HardwareSafetyError("No unfinished Clean Coils action is awaiting recovery.")
            if expected is not None and pending["token"] != expected["token"]:
                raise HardwareSafetyError("The unfinished operation changed. Open Clean Coils to check it.")
            profile = self._profile()
            pending = self.store.pending(profile)
            progress("Verifying ADwin and cooler outputs off")
            return self._finish(pending["token"], pending["plan"], profile, (), recovery=True)
