"""Station session built on the transverse diagnostic's durable interlock."""
from dataclasses import dataclass
import math
import time
from typing import Callable

from rapidpy_common.adwin_af import AdwinRampResult
from rapidpy_common.adwin_af import AdwinRampCancelled
from rapidpy_common.af_history import firing_context
from rapidpy_common.hardware_safety import HardwareSafetyError

from .model import FixedDriveRamp
from .af import finite


AUTOCAL_ACTIONS = frozenset({"autocal_af_curve", "autocal_af_verify"})
STATION_RESOURCES = ("measurement", "changer", "af_demag", "gaussmeter")


@dataclass(frozen=True, slots=True)
class ThermalGuard:
    read: Callable[[], tuple[float, float] | None]
    limit_c: float
    max_age_s: float
    monotonic: Callable[[], float] = time.monotonic

    def temperature_c(self):
        reading = self.read()
        if reading is None:
            return None
        value, observed_s = reading
        if finite(value) and finite(observed_s) and 0 <= self.monotonic() - observed_s <= self.max_age_s:
            return value
        return None


def same_pose(first, second):
    return first[0] == second[0] and math.isclose(first[1], second[1], abs_tol=1e-6, rel_tol=0)


class NativeStationSession:
    def __init__(self, scan, observations, *, thermal=None, station_token=None):
        self.scan, self.observations = scan, observations
        self.thermal = thermal
        self.station_token = station_token
        self.reference = scan.client._connection_id

    def field_off(self):
        return self.scan._field_off(self.observations)

    def stationary_pose(self):
        if self.scan.client._connection_id != self.reference:
            raise HardwareSafetyError("The motor connection reference changed during the sweep.")
        return self.scan._stationary(self.observations)

    def ramp(self, point, *, cancelled) -> AdwinRampResult:
        af = self.scan.af
        with firing_context(operation_token=self.station_token):
            try:
                if isinstance(point.ramp, FixedDriveRamp):
                    return af.run_field_calibration_point(point.ramp.active_coil, point.target_drive_v,
                                                          cancelled=cancelled, expected_request=point.ramp.request())
                previous_halt = af._halt_check
                af.set_halt_check(cancelled)
                try:
                    return af.apply_calibrated_af_result(
                        point.ramp, capture_monitor_peak=True, station_token=self.station_token,
                        history_operation="field_calibration_verify")
                finally:
                    af.set_halt_check(previous_halt)
            except AdwinRampCancelled as exc:
                raise InterruptedError(str(exc)) from exc

    def temperature_c(self):
        return self.thermal.temperature_c() if self.thermal is not None else None


class NativeStation:
    """Wrap an already composed native scan. Construction never opens devices."""

    def __init__(self, scan, *, thermal=None, calibrated_capture_qualified=False):
        self.scan, self.thermal = scan, thermal
        self.calibrated_capture_qualified = calibrated_capture_qualified

    def pending(self):
        return self.scan.store.pending()

    @property
    def cooling_root(self):
        path = self.scan.store.path
        return path.with_name(path.name + ".autocal-cooling")

    def _profile_extension(self, operation, *, recovering=False):
        coil = operation["coil"].lower()
        bound_cap = float(operation["field_limit_mT"])
        if not recovering:
            effective_cap = self.scan.config.af_demag.hardware_field_cap(coil)
            if effective_cap <= 0 or effective_cap != bound_cap:
                raise HardwareSafetyError("Restore the hardware field cap bound to this AF operation.")
        # In recovery, bind the original profile first. Check the live cap after cleanup.
        return {"autocal_hardware_field_cap_mT": bound_cap, "autocal_coil": coil}

    def run(self, operation, body, *, before_finish):
        if operation["action"] not in AUTOCAL_ACTIONS:
            raise ValueError("Unsupported automatic calibration station operation.")
        self.scan.af.require_relay_wiring()
        if operation["action"] == "autocal_af_verify":
            qualified = self.calibrated_capture_qualified
            if (qualified() if callable(qualified) else qualified) is not True:
                raise HardwareSafetyError("The station's calibrated-mode ADC capture contract has not been qualified.")
        return self.scan._transaction(
            operation, actions=AUTOCAL_ACTIONS, before_finish=before_finish,
            profile_extension=self._profile_extension,
            run=lambda observations, token: body(NativeStationSession(
                self.scan, observations, thermal=self.thermal, station_token=token)),
        )

    def recover(self, *, before_finish):
        def verify_cap(record):
            self._profile_extension(record.operation)
            before_finish(record)

        return self.scan._transaction(
            None, recovery=True, actions=AUTOCAL_ACTIONS, before_finish=verify_cap,
            profile_extension=lambda operation: self._profile_extension(operation, recovering=True),
        )
