"""Serialized AF acquisition, point checkpoints and terminal report generation."""
from dataclasses import asdict, dataclass
import math
from typing import Callable, Protocol, TypeVar
from uuid import uuid4

from rapid_main.calibration_registry import CalibrationRegistryError
from rapid_main.config import AppConfig
from rapidpy_common.af_history import firing_context, meter_readback
from rapidpy_common.gaussmeter import GaussmeterTimeoutError
from rapidpy_common.hardware_safety import HardwareSafetyError

from .af import build_plan, check_predicted_field, cooling_seconds, evaluate, finite, reduce_point, worst_quality
from .evidence import CURVE_SCHEMA, VERIFY_SCHEMA, decoded, file_digest
from .meter import MeterQualification, can_step_down, first_range, near_range, signed_mT, unqualified
from .model import (
    Activity, AfPoint, AttemptStatus, CalibrationPreconditionError, MeterInfo, MeterRange, Mode,
    PeakMode, PointResult, Precondition, PreconditionCode, Quality, QualityCheck, RepeatAttempt, RunContext,
    RunEvent, RunReport, RunState, Stage, Sweep,
)
from .station import same_pose


RequestT = TypeVar("RequestT", contravariant=True)
PlanT = TypeVar("PlanT")
PointT = TypeVar("PointT")
ContextT = TypeVar("ContextT", contravariant=True)
ResultT = TypeVar("ResultT")
FitT = TypeVar("FitT")
ReportT = TypeVar("ReportT", contravariant=True)
ArtifactT = TypeVar("ArtifactT", covariant=True)


class Procedure(Protocol[RequestT, PlanT, PointT, ContextT, ResultT, FitT, ReportT, ArtifactT]):
    def preconditions(self, request: RequestT, config: AppConfig) -> tuple[Precondition, ...]: ...
    def plan(self, request: RequestT, config: AppConfig) -> PlanT: ...
    def points(self, plan: PlanT) -> tuple[PointT, ...]: ...
    def acquire(self, point: PointT, context: ContextT) -> ResultT: ...
    def fit(self, plan: PlanT, results: tuple[ResultT, ...]) -> FitT | None: ...
    def quality(self, plan: PlanT, results: tuple[ResultT, ...], fit: FitT | None) -> tuple[QualityCheck, ...]: ...
    def artifact(self, report: ReportT) -> ArtifactT: ...


@dataclass(frozen=True, slots=True)
class AfRunContext(RunContext):
    ranges: tuple[MeterRange, ...]
    initial_range_index: int
    matched_up: PointResult | None
    take_attempt: Callable[[int, MeterRange], RepeatAttempt]
    change_range: Callable[[MeterRange], None]


class AfProcedure:
    def __init__(self, *, plan_options=None, journal=None):
        self.plan_options = plan_options or {}
        self.journal = journal

    def preconditions(self, request, config):
        try:
            self.plan(request, config)
        except CalibrationPreconditionError as exc:
            return (Precondition(exc.code, False, exc.message),)
        return ()

    def plan(self, request, config):
        return build_plan(request, config, **self.plan_options)

    def points(self, plan):
        return plan.points

    def acquire(self, point, context: AfRunContext):
        index = context.initial_range_index
        ranges = context.ranges
        repeats = context.plan.request.repeats
        batch = []
        for _ in range(repeats * len(ranges)):
            attempt = context.take_attempt(len(batch) + 1, ranges[index])
            if attempt.status == AttemptStatus.ACCEPTED:
                batch.append(attempt)
                if len(batch) == repeats:
                    return reduce_point(context.plan, point, ranges[index], batch, context.matched_up)
                continue
            if index + 1 == len(ranges):
                raise ValueError("Peak is at or beyond the highest qualified meter range.")
            index += 1
            context.change_range(ranges[index])
            batch.clear()
        raise ValueError("Point exceeded the maximum number of range attempts.")

    def fit(self, plan, results):
        return evaluate(plan, results)[2]

    def quality(self, plan, results, fit):
        return evaluate(plan, results)[1]

    def artifact(self, report):
        return artifact_payload(report, self.journal)


def replay_points(journal, plan):
    result = []
    for row in journal.rows:
        if row["kind"] != "point_committed":
            continue
        point = decoded(PointResult, row["payload"].get("point"))
        if (len(result) >= len(plan.points) or point.point_index != len(result) + 1
                or point.sweep != plan.points[len(result)].sweep
                or point.target_drive_v != plan.points[len(result)].target_drive_v
                or point.accepted_n != plan.request.repeats):
            raise CalibrationRegistryError("Invalid committed AF point sequence.")
        result.append(point)
    return tuple(result)


def run_report(journal, plan, *, state, meter, safe, error, completed, artifact=False, attempts=None, points=None):
    points = replay_points(journal, plan) if points is None else tuple(points)
    attempts = journal.attempts() if attempts is None else tuple(attempts)
    points, checks, fit, proposal = evaluate(plan, points)
    if state != RunState.COMPLETE or not safe or len(points) != len(plan.points):
        checks += (QualityCheck("incomplete_or_unsafe", Quality.FAIL, None, None, "", None, None,
                                error or "The sweep did not finish with verified safe state."),)
    quality = worst_quality(checks)
    if quality == Quality.FAIL:
        proposal = None
    safety_ids = tuple(row["payload"]["safety_record_id"] for row in journal.rows
                       if row["kind"] in {"session_finished", "recovery_verified"}
                       and row["payload"].get("safety_record_id"))
    started = next((row["utc"] for row in journal.rows if row["kind"] == "session_started"), completed)
    return RunReport(journal.run_id, plan, started, completed, state, quality, meter, points, attempts,
                     checks, fit, proposal, journal.path, journal.artifact_path if artifact else None,
                     safe, safety_ids, error)


def artifact_payload(report, journal):
    verify = report.plan.request.procedure_id.verifies
    manifest, _ = journal.manifest()
    return {
        "schema": VERIFY_SCHEMA if verify else CURVE_SCHEMA,
        "procedure_id": report.plan.request.procedure_id,
        "procedure_name": "Verify AF curve" if verify else "AF coil curve",
        "coil": report.plan.coil, "run_id": report.run_id, "completed_utc": report.completed_utc,
        "mode": report.plan.mode, "simulated": report.plan.mode == Mode.SIMULATED,
        "state": report.state, "status": report.quality,
        "passed": report.state == RunState.COMPLETE and report.quality in {Quality.PASS, Quality.WARN},
        "operator": report.plan.operator, "meter": asdict(report.meter) if report.meter else None,
        "checks": [asdict(check) for check in report.checks],
        "fit": asdict(report.fit) if report.fit else None,
        "proposal": asdict(report.proposal) if report.proposal else None,
        "mount_confirmation": manifest["mount_confirmation"],
        "safe_state_confirmed": report.safe_state_confirmed,
        "safety_record_ids": report.safety_record_ids,
        "station_sha256": report.plan.station_sha256, "plan_sha256": report.plan.plan_sha256,
        "evidence_path": journal.path.name,
        "manifest_sha256": file_digest(journal.manifest_path), "journal_sha256": file_digest(journal.path),
    }


class Progress:
    def __init__(self, run_id, plan, emit, clock):
        self.run_id, self.plan, self.emit, self.clock = run_id, plan, emit, clock
        self.sequence = 0

    def __call__(self, activity, text, *, point=None, repeat=None, remaining=None, result=None, report=None,
                 state=None):
        self.sequence += 1
        stage = Stage.REVIEW if report else Stage.SWEEP
        state = state or (report.state if report else RunState.RUNNING)
        try:
            self.emit(RunEvent(self.run_id, self.sequence, self.clock.utc_now(), stage, state, point,
                               len(self.plan.points) if self.plan else 0, repeat,
                               self.plan.request.repeats if self.plan and not report else 0,
                               activity, remaining, text, result, report))
        except Exception:
            # A disconnected UI callback cannot interrupt protected cleanup.
            pass


class UnboundedOverload(ValueError):
    """Explicit overload without independent evidence of a safe field."""


class PeakReadTimeout(TimeoutError):
    """A fresh sample was unavailable from the connected meter."""


def validate_sample(sample, info, meter_range, *, baseline):
    if (sample.range_index != meter_range.index or sample.mode != info.peak_mode
            or sample.fresh is not True or sample.coverage_ok is not True):
        raise ValueError("Peak sample mode, fixed range, freshness or window coverage is incompatible.")
    if sample.over_range:
        if baseline:
            raise ValueError("The field-off baseline was over range.")
        return
    source_field = signed_mT(sample.source_value, sample.source_unit)
    expected = abs(source_field) if info.peak_mode == PeakMode.AC_PEAK and not baseline else source_field
    if not finite(sample.signed_mT) or not math.isclose(expected, sample.signed_mT, rel_tol=1e-9):
        raise ValueError("Peak sample units are inconsistent.")


def classify_peak(plan, point, info, qualification, meter_range, baseline, peak, ramp, drive_cap):
    validate_sample(peak, info, meter_range, baseline=False)
    monitor, drive = ramp.monitor_peak_v, ramp.ramp_peak_v
    if not finite(monitor) or not 0 < monitor < plan.monitor_limit_v or not finite(drive):
        raise ValueError("The AF monitor or drive is outside its qualified limit.")
    if point.sweep == Sweep.VERIFY:
        if not 0 < drive <= drive_cap or not math.isclose(monitor, point.expected_monitor_v, rel_tol=.08, abs_tol=.002):
            raise ValueError("Verification monitor or drive differs from the calibrated target.")
    elif not math.isclose(drive, point.target_drive_v, rel_tol=.08, abs_tol=.002):
        raise ValueError("Actual drive differs from the planned fixed drive.")
    if not 0 < drive <= drive_cap:
        raise ValueError("Actual drive exceeded the coil's voltage ceiling.")
    if peak.over_range:
        upper = qualification.overload_upper_mT
        if upper is None or upper > plan.field_limit_mT:
            raise UnboundedOverload("Over-range reading cannot prove field stayed within the hardware cap.")
        return AttemptStatus.OVER_RANGE
    field = abs(peak.signed_mT)
    if field > plan.field_limit_mT:
        raise ValueError("Measured field exceeded the hardware cap.")
    if info.peak_mode == PeakMode.DC_PEAK and peak.signed_mT * qualification.polarity <= 0:
        raise ValueError("Peak polarity differs from the qualified Hirst orientation.")
    if field <= max(5 * abs(baseline.signed_mT), 3 * meter_range.resolution_mT):
        raise ValueError("Peak does not exceed the baseline and resolution threshold.")
    return AttemptStatus.NEAR_RANGE if near_range(field, meter_range) else AttemptStatus.ACCEPTED


class SweepRunner:
    def __init__(self, plan, journal, station, meter_factory, *, clock, cancel, emit, drive_cap,
                 confirmation, resume, authority, prediction, cooling, thermal_required=False, thermal_limit=None):
        self.plan, self.journal, self.station, self.meter_factory = plan, journal, station, meter_factory
        self.clock, self.cancel, self.drive_cap = clock, cancel, drive_cap
        self.progress = Progress(journal.run_id, plan, emit, clock)
        self.procedure = AfProcedure(journal=journal)
        self.confirmation, self.resume, self.authority = confirmation, resume, authority
        self.prediction, self.cooling = prediction, cooling
        self.thermal_required, self.thermal_limit = thermal_required, thermal_limit
        self.session = uuid4().hex
        self.points = list(replay_points(journal, plan))
        self.attempts = list(journal.attempts())
        self.meter = self.info = None
        self.state, self.error, self.failure_kind = RunState.COMPLETE, "", ""
        self.body_error = None
        self.cleanup_errors = []
        self.started = self.safe = False
        self.pose = None

    def log(self, kind, payload, *, stamp=None):
        try:
            self.journal.append(kind, payload, self.session, stamp or self.clock.utc_now())
        except (OSError, TypeError, ValueError):
            self.journal.write_failed = True
            raise

    def check_cancel(self):
        if self.cancel.is_set():
            raise InterruptedError("Sweep stopped.")

    def wait(self, duration, cancel, *, cooling=False, point=None, repeat=None):
        remaining = duration
        while remaining > 1e-9:
            self.check_cancel()
            if cooling:
                self.progress(Activity.COOLING, f"Cooling · {math.ceil(remaining)} s", remaining=remaining,
                              point=point, repeat=repeat)
            interval = min(.1, remaining)
            self.clock.wait(interval, cancel)
            remaining -= interval
        self.check_cancel()

    def temperature(self, station):
        value = station.temperature_c()
        if not finite(value):
            return None
        return value

    def verify_temperature(self, reading):
        if self.thermal_required and (reading is None or reading >= self.thermal_limit):
            raise CalibrationPreconditionError(PreconditionCode.THERMAL_UNAVAILABLE,
                                               "AF temperature is unavailable or at the interlock limit.")

    def configure(self, meter_range):
        self.check_cancel()
        self.progress(Activity.ZEROING, "Zeroing the gaussmeter")
        self.meter.configure(meter_range.index, self.info.peak_mode)
        start = self.clock.monotonic()
        self.meter.zero(wait=self.wait, cancel=self.cancel)
        self.check_cancel()
        baseline = self.read_fresh(start)
        validate_sample(baseline, self.info, meter_range, baseline=True)

    def read_fresh(self, after_monotonic_s):
        try:
            return self.meter.read_fresh(timeout_s=2., after_monotonic_s=after_monotonic_s)
        except (GaussmeterTimeoutError, TimeoutError) as exc:
            raise PeakReadTimeout(str(exc)) from exc

    def attempt(self, station, point, repeat, meter_range, qualification):
        self.check_cancel()
        ordinal = 1 + sum(attempt.point_index == point.index for attempt in self.attempts)
        started = self.clock.utc_now()
        identity = dict(point_index=point.index, repeat_index=repeat, attempt_index=ordinal)
        self.log("attempt_started", identity, stamp=started)
        baseline = peak = ramp = before = after = None
        proof = None
        fired = False
        error = None
        monitor_for_cooling = None
        status = AttemptStatus.REJECTED
        with firing_context(operator=self.plan.operator, step=self.plan.request.procedure_id.value,
                            run_id=self.journal.run_id, pass_index=point.index, **identity), meter_readback() as reading:
            try:
                settle = getattr(self.meter, "arm_settle_s", 0.)
                if self.info.peak_mode == PeakMode.DC_PEAK:
                    # The 908A holds the previous peak until it is reset.
                    self.meter.arm_peak()
                    self.wait(max(1., settle), self.cancel)
                baseline = self.read_fresh(self.clock.monotonic())
                validate_sample(baseline, self.info, meter_range, baseline=True)
                self.check_cancel()
                if self.info.peak_mode != PeakMode.DC_PEAK:
                    self.meter.arm_peak()
                    self.wait(settle, self.cancel)
                if not same_pose(station.stationary_pose(), self.pose):
                    raise HardwareSafetyError("The probe pose changed.")
                before = self.temperature(station)
                self.verify_temperature(before)
                self.authority()
                self.check_cancel()
                self.progress(Activity.RAMPING, "Applying planned AF ramp", point=point.index, repeat=repeat)
                self.cooling.mark(None)
                fired = True
                ramp = station.ramp(point, cancelled=self.cancel.is_set)
                ended = self.clock.monotonic()
                if qualification.read_after_off:
                    proof = self.prove_off(station)
                after = self.temperature(station)
                self.verify_temperature(after)
                self.wait(getattr(self.meter, "post_ramp_s", .5), self.cancel)
                self.progress(Activity.READING, "Reading the peak", point=point.index, repeat=repeat)
                peak = self.read_fresh(ended)
                status = classify_peak(self.plan, point, self.info, qualification, meter_range, baseline, peak,
                                       ramp, self.drive_cap)
                if status != AttemptStatus.OVER_RANGE:
                    reading.peak_mT = peak.signed_mT
                monitor_for_cooling = ramp.monitor_peak_v
            except Exception as exc:
                error = exc
                if isinstance(exc, InterruptedError) and self.cancel.is_set():
                    status = AttemptStatus.INTERRUPTED
                elif isinstance(exc, UnboundedOverload):
                    status = AttemptStatus.OVER_RANGE
            finally:
                if proof is None:
                    try:
                        proof = self.prove_off(station)
                    except Exception as exc:
                        self.cleanup_errors.append(f"Attempt field-off proof: {exc}")
                        status = AttemptStatus.REJECTED
                        error = error or exc
                if fired and proof is not None:
                    try:
                        self.cooling.mark(self.clock.utc_now())
                    except (OSError, ValueError) as exc:
                        self.cleanup_errors.append(f"AF coil cooling checkpoint: {exc}")
                        status = AttemptStatus.REJECTED
                        error = error or exc
        duration = cooling_seconds(self.plan, monitor_for_cooling) if fired else 0.
        attempt = RepeatAttempt(
            point.index, repeat, ordinal, started, self.clock.utc_now(), baseline, peak,
            ramp.ramp_peak_v if ramp is not None and finite(ramp.ramp_peak_v) else None,
            ramp.monitor_peak_v if ramp is not None and finite(ramp.monitor_peak_v) else None,
            before, after, duration, proof is not None, status, str(error or ""),
        )
        self.attempts.append(attempt)
        ramp_evidence = ({key: value if finite(value) else None for key, value in asdict(ramp).items()}
                         if ramp is not None else None)
        self.log("attempt_finished", {**identity, "attempt": asdict(attempt), "field_off": proof,
                                      "adwin": ramp_evidence})
        if fired and proof is not None:
            try:
                self.wait(duration, self.cancel, cooling=True, point=point.index, repeat=repeat)
            except InterruptedError as exc:
                error = error or exc
        if error:
            raise error
        return attempt

    def prove_off(self, station):
        if self.cancel.is_set():
            self.progress(Activity.STOPPING, "Stopping and verifying field is off…", state=RunState.STOPPING)
        proof = station.field_off()
        if (proof.get("safe_state_confirmed") is not True or proof.get("outputs_zero_confirmed") is not True
                or proof.get("simulated") is not (self.plan.mode == Mode.SIMULATED)):
            raise HardwareSafetyError("The station did not provide verified field-off proof.")
        return proof

    def sweep(self, station, qualification):
        ranges = self.info.ranges
        if len(self.points) == len(self.plan.points):
            return
        first = self.plan.points[len(self.points)]
        predicted = first.target_field_mT if first.sweep == Sweep.VERIFY else self.prediction(first)
        if first.sweep == Sweep.UP:
            check_predicted_field(self.plan, first, predicted)
        point_already_started = self.resume and any(
            row["kind"] in {"range_changed", "attempt_started"}
            and row["payload"]["point_index"] == first.index for row in self.journal.rows
        )
        if self.resume:
            prepared = next((row["payload"] for row in reversed(self.journal.rows)
                             if row["kind"] in {"range_changed", "meter_prepared"}), None)
            index = next((i for i, value in enumerate(ranges) if value.index == prepared["range_index"]), None) if prepared else None
        else:
            index = None
        if index is None:
            index = first_range(ranges, self.plan.field_limit_mT, predicted)
        if index is None:
            raise unqualified("No qualified meter range can safely start this sweep.")
        self.log("meter_prepared", {"meter": asdict(self.info), "policy": asdict(qualification),
                                    "range_index": ranges[index].index})
        self.configure(ranges[index])
        for point in self.procedure.points(self.plan)[len(self.points):]:
            if point.sweep == Sweep.UP:
                check_predicted_field(self.plan, point, self.prediction(point))
            matched = self.points[point.pair_index - 1] if point.pair_index else None
            if (matched and index > 0 and not (point == first and point_already_started)
                    and can_step_down(matched.field_mean_mT, ranges[index - 1])):
                index -= 1
                self.change_range(ranges[index], point)
            context = AfRunContext(
                self.plan, self.meter, station, self.cancel, self.wait, self.clock.utc_now,
                self.clock.monotonic, self.attempts.append, ranges, index, matched,
                lambda repeat, selected: self.attempt(station, point, repeat, selected, qualification),
                lambda selected: self.change_range(selected, point),
            )
            result = self.procedure.acquire(point, context)
            index = next(i for i, value in enumerate(ranges) if value.index == result.range_index)
            self.log("point_committed", {"point": asdict(result)})
            self.points.append(result)
            self.progress(Activity.IDLE, "Point committed", point=point.index, result=result)

    def change_range(self, meter_range, point):
        self.progress(Activity.RANGE_CHANGE, "Changing meter range", point=point.index)
        self.log("range_changed", {"point_index": point.index, "range_index": meter_range.index})
        self.configure(meter_range)

    def session_body(self, station):
        try:
            self.prove_off(station)
            self.pose = station.stationary_pose()
            original = next((row["payload"] for row in self.journal.rows if row["kind"] == "session_started"), None)
            if original is not None and original["pose"] is not None and not same_pose(original["pose"], self.pose):
                raise CalibrationPreconditionError(PreconditionCode.RESUME_INELIGIBLE, "The probe pose changed since the previous session.")
            self.begin_session()
            self.check_cancel()
            self.verify_temperature(self.temperature(station))
            remaining = self.cooling.remaining(self.clock.utc_now(), cooling_seconds(self.plan, None),
                                               resume=self.resume)
            self.wait(remaining, self.cancel, cooling=True)
            self.meter = self.meter_factory(station)
            self.info = self.meter.connect(timeout_s=5.)
            qualification = getattr(self.meter, "qualification", None)
            if not isinstance(qualification, MeterQualification) or qualification.info != self.info:
                raise unqualified("The connected meter has no matching qualification profile.")
            qualification.validate_field_cap(self.plan.field_limit_mT)
            previous = next((row["payload"]["policy"] for row in self.journal.rows if row["kind"] == "meter_prepared"), None)
            if previous is not None:
                from .af import canonical_json
                if canonical_json(previous) != canonical_json(asdict(qualification)):
                    raise CalibrationPreconditionError(PreconditionCode.RESUME_INELIGIBLE, "The meter identity or range policy changed.")
            self.sweep(station, qualification)
        except Exception as exc:
            self.body_error = exc
            self.record_error(exc)
            raise
        finally:
            if self.meter is not None:
                try:
                    self.meter.close()
                except Exception as exc:
                    self.cleanup_errors.append(f"Gaussmeter release: {exc}")
            self.progress(Activity.STOPPING, "Stopping and verifying field is off…", state=RunState.STOPPING)

    def begin_session(self):
        mount = asdict(self.confirmation)
        del mount["challenge_id"]
        self.log("session_started", {"pose": self.pose, "mount_confirmation": mount})
        self.started = True

    def record_error(self, exc):
        self.state, self.failure_kind = RunState.FAILED, "measurement_failure"
        if isinstance(exc, InterruptedError) and self.cancel.is_set():
            self.state, self.failure_kind = RunState.CANCELLED, "cancelled"
        elif isinstance(exc, PeakReadTimeout):
            self.failure_kind = "meter_timeout"
        self.error = str(exc)

    def before_finish(self, record):
        if not self.started and not self.journal.write_failed:
            self.begin_session()
        if record.cleanup_error:
            self.cleanup_errors.append(record.cleanup_error)
        if getattr(record, "error", "") and not self.error:
            self.record_error(RuntimeError(record.error))
        safe = record.safe_state_confirmed is True and not self.cleanup_errors and not self.journal.write_failed
        if not safe:
            self.state = RunState.RECOVERY_REQUIRED
        if not self.journal.write_failed:
            self.log("session_finished", {
                "state": self.state, "error": self.error, "cleanup_errors": self.cleanup_errors,
                "failure_kind": self.failure_kind, "safety_record_id": record.treatment_id,
                    "safe_state_confirmed": safe, "simulated": record.simulated,
                    "meter": asdict(self.info) if self.info else None,
            })
        if not safe:
            raise HardwareSafetyError("Station safety handoff requires verified recovery.")

    def execute(self):
        operation = {
            "action": "autocal_af_verify" if self.plan.request.procedure_id.verifies else "autocal_af_curve",
            "run_id": self.journal.run_id, "plan_sha256": self.plan.plan_sha256, "coil": self.plan.coil,
            "field_limit_mT": self.plan.field_limit_mT,
        }
        try:
            self.station.run(operation, self.session_body, before_finish=self.before_finish)
            self.safe = True
        except Exception as exc:
            if not self.error:
                self.record_error(exc)
            elif exc is not self.body_error:
                self.cleanup_errors.append(str(exc))
            try:
                pending = self.station.pending()
            except (OSError, HardwareSafetyError) as proof_error:
                self.cleanup_errors.append(f"Station interlock state: {proof_error}")
                pending = True
            if pending or self.cleanup_errors or self.journal.write_failed:
                self.state = RunState.RECOVERY_REQUIRED
            elif exc is self.body_error and self.journal.rows and self.journal.rows[-1]["kind"] == "session_finished":
                self.safe = self.journal.rows[-1]["payload"]["safe_state_confirmed"]
            if not self.started and not self.journal.write_failed:
                self.begin_session()
                self.log("session_finished", {
                    "state": self.state, "error": self.error, "cleanup_errors": self.cleanup_errors,
                    "failure_kind": self.failure_kind, "safety_record_id": None,
                    "safe_state_confirmed": False, "meter": None,
                })
        error = ". ".join(filter(None, (self.error, *self.cleanup_errors)))
        terminal = self.journal.rows[-1] if self.journal.rows else None
        completed = terminal["utc"] if terminal and terminal["kind"] == "session_finished" else self.clock.utc_now()
        return run_report(self.journal, self.plan, state=self.state, meter=self.info, safe=self.safe,
                          error=error, completed=completed, attempts=self.attempts, points=self.points)
