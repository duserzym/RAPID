"""Qt-free automated calibration facade and application composition boundary."""
from contextlib import ExitStack, contextmanager
from copy import deepcopy
from dataclasses import dataclass, replace
from pathlib import Path
import secrets
from threading import RLock
from uuid import uuid4

from rapid_main.calibration_registry import CalibrationRegistry, CalibrationRegistryError
from rapid_main.config import AppConfig
from rapidpy_common.hardware import HardwareError
from rapidpy_common.hardware_safety import HardwareSafetyError, HardwareSafetyStore, default_safety_path

from .af import check_predicted_field, effective_config, finite, matches_config_digest, station_profile
from .evidence import INTENT_SCHEMA, CoilCooling, Journal, decoded, file_digest, read_object, write_object
from .meter import check_port, configured_hirst_meter, open_peak_meter
from .model import (
    Activity, CalibrationPreconditionError, Coil, MeterChoice, MeterInfo, Mode, Operation, PreconditionCode,
    ProcedureId, ProcedureInfo, Quality, QualityLimits, RunState, StationState, Sweep,
)
from .registry import AfRegistry, CURVE_IDS
from .runner import AfProcedure, Progress, SweepRunner, replay_points, run_report
from .simulation import PacedClock, SimulatedPeakMeter, SimulatedStation
from .station import AUTOCAL_ACTIONS, STATION_RESOURCES, ThermalGuard


@dataclass(frozen=True, slots=True)
class StationSnapshot:
    """Publish a detached, current application snapshot from its ownership gates."""

    config: AppConfig
    mode: Mode
    operator: str
    identity: object = None
    thermal_required: bool = False
    thermal_limit_c: float | None = None
    thermal_max_age_s: float | None = None


@dataclass(frozen=True, slots=True)
class _Challenge:
    plan_sha256: str
    resume_id: str | None
    operator: str
    issued: float


class CalibrationService:
    """Inject a station factory, an app lease and snapshot/ownership providers for live use.

    The lease receives (resources, operation, token). The blocker receives the
    same operation/token so current ownership can be ignored without masking peers.
    Pending proof inspection is separate from the device factory and performs no I/O
    against instruments.
    """

    def __init__(self, snapshot, *, station_factory=None, meter_factory=None,
                 lease=None, blocker=None, admit_ramps=None, pending=None, clock=None, simulation_clock=None,
                 config_path=None, registry=None, simulation_profile="clean", limits=QualityLimits()):
        self._snapshot = snapshot
        self._station_factory, self._meter_factory = station_factory, meter_factory
        self._lease, self._blocker = lease, blocker or (lambda operation, token: "")
        self._admit_ramps = admit_ramps
        self._pending = pending or HardwareSafetyStore(default_safety_path()).pending
        self._clock = clock or PacedClock()
        self._simulation_clock = simulation_clock or clock or PacedClock(pace=.03)
        self._simulation_profile, self._limits = simulation_profile, limits
        self.config_path = Path(config_path or AppConfig.default_path())
        self.root = self.config_path.parent / "calibrations" / "autocal"
        registry = registry or CalibrationRegistry(self.root.parent / "registry")
        self._registry = AfRegistry(registry, self.config_path, self.root, clock=self._clock)
        self._lock = RLock()
        self._operation, self._token = Operation.NONE, None
        self._challenges = {}
        self._simulated_station = None
        self._apply_block = ""
        self._cached = StationState(False, Operation.NONE, False, False, "")
        self.refresh_station_state()

    def _current(self):
        return deepcopy(self._snapshot())

    @staticmethod
    def _identity(snapshot):
        return {"station": snapshot.identity, "thermal_required": snapshot.thermal_required,
                "thermal_limit_c": snapshot.thermal_limit_c, "thermal_max_age_s": snapshot.thermal_max_age_s}

    @staticmethod
    def _refuse(code, message):
        raise CalibrationPreconditionError(code, message)

    def _pending_for(self, snapshot):
        if snapshot.mode == Mode.LIVE:
            return self._pending()
        if self._simulated_station and self._simulated_station.pending():
            return self._simulated_station.pending()
        for journal in self._journals():
            _, plan = journal.manifest()
            if plan.mode != Mode.SIMULATED:
                continue
            journal.load()
            if journal.rows and (journal.rows[-1]["kind"] not in {"recovery_verified", "session_finished"}
                                 or journal.rows[-1]["payload"].get("state") == RunState.RECOVERY_REQUIRED):
                return {"family": "station_diagnostic", "plan": {
                    "run_id": journal.run_id, "plan_sha256": plan.plan_sha256,
                    "action": "autocal_af_verify" if plan.request.procedure_id.verifies else "autocal_af_curve",
                }}
        return None

    def refresh_station_state(self):
        """Refresh from app gates when snapshots or ownership change."""
        with self._lock:
            snapshot = self._current()
            try:
                recovery = bool(self._pending_for(snapshot))
                reason = self._blocker(self._operation, self._token)
                if recovery:
                    reason = "Verify station safe state before proceeding."
                elif self._operation != Operation.NONE:
                    reason = "An automated calibration operation is in progress."
                elif self._registry.intent_path.exists():
                    reason = self._apply_block or "AF settings are awaiting apply reconciliation."
                elif not reason and snapshot.mode == Mode.LIVE and not snapshot.operator.strip():
                    reason = "Sign in before live AF calibration."
                applied = self._registry.applied_reason(snapshot.config) if snapshot.mode == Mode.LIVE and not reason else ""
                allowed = not reason
                self._cached = StationState(recovery, self._operation, allowed, allowed and snapshot.mode == Mode.LIVE,
                                            reason or applied)
            except (OSError, HardwareSafetyError, CalibrationRegistryError) as exc:
                self._cached = StationState(True, self._operation, False, False, str(exc))
            return self._cached

    def station_state(self):
        with self._lock:
            return self._cached

    @contextmanager
    def ownership_gate(self):
        """Serialize app admission with a worker claiming a calibration operation."""
        with self._lock:
            yield self._operation

    def apply_intent_reason(self, restored=None):
        if not self._registry.intent_path.exists():
            return ""
        if restored is not None and not self._apply_block:
            try:
                intent = read_object(self._registry.intent_path)
                if (intent.get("schema") == INTENT_SCHEMA
                        and matches_config_digest(restored, intent.get("new_config_sha256"))):
                    return ""
            except (OSError, ValueError, CalibrationRegistryError):
                pass
        return self._apply_block or "AF settings are awaiting apply reconciliation."

    def station_admission_reason(self, *, recovery_owner=False):
        """Keep other app owners out during calibration or its durable recovery."""
        if self._operation != Operation.NONE:
            return "An automated calibration operation is in progress."
        if recovery_owner:
            return ""
        reason = self.apply_intent_reason()
        if reason:
            return reason
        return self.recovery_admission_reason()

    def recovery_admission_reason(self):
        try:
            pending = self._pending_for(self._current())
            if pending and self._matches_recovery(pending):
                return "Verify safe state in Automated calibration before proceeding."
        except (HardwareSafetyError, OSError, CalibrationRegistryError) as exc:
            return str(exc)
        return ""

    def af_admission_reason(self, coil, *, station_token=None):
        """Composition hook for native calibrated AF. Field-off recovery is separate."""
        snapshot = self._current()
        reason = self.apply_intent_reason()
        if reason:
            return reason
        try:
            pending = self._pending_for(snapshot)
        except (HardwareSafetyError, OSError) as exc:
            return str(exc)
        # Native treatment and transverse scan also establish their own safety
        # records. Their original operation guards own those records.
        if pending and self._matches_recovery(pending) and not (
            station_token is not None and pending.get("token") == station_token
            and self._operation == Operation.RUN and pending["plan"].get("action") == "autocal_af_verify"
            and str(pending["plan"].get("coil", "")).lower() == str(coil).lower()
        ):
            return "Verify station safe state before calibrated AF."
        return self._registry.applied_reason(snapshot.config, Coil(str(coil).upper()))

    def _preview(self, request, snapshot):
        procedure = AfProcedure(plan_options={
            "mode": snapshot.mode, "operator": snapshot.operator,
            "identity": self._identity(snapshot), "limits": self._limits,
            "registry_curve": lambda record_id, knots, low, high: self._registry.active_source(
                snapshot.config, request.procedure_id.coil, record_id, knots, low, high),
        })
        plan = procedure.plan(request, snapshot.config)
        for point in plan.points:
            if point.sweep == Sweep.UP:
                check_predicted_field(plan, point, self._registry.predict(plan, point))
        return plan

    def preview(self, request):
        return self._preview(request, self._current())

    def _check_authority(self, operation, snapshot, token, *, allow_intent=False, recovering=False):
        reason = self._blocker(operation, token)
        if reason:
            self._refuse(PreconditionCode.STATION_BUSY, reason)
        try:
            pending = self._pending_for(snapshot)
        except (HardwareSafetyError, OSError) as exc:
            self._refuse(PreconditionCode.RECOVERY_REQUIRED, str(exc))
        if pending and not (recovering and self._matches_recovery(pending)):
            self._refuse(PreconditionCode.RECOVERY_REQUIRED, "A station operation requires verified recovery.")
        if not allow_intent and self._registry.intent_path.exists():
            self._refuse(PreconditionCode.STATION_BUSY, self._apply_block or "An AF apply intent awaits reconciliation.")

    @staticmethod
    def _matches_recovery(pending):
        return pending.get("family") == "station_diagnostic" and pending["plan"].get("action") in AUTOCAL_ACTIONS

    @contextmanager
    def _claim(self, operation, *, allow_intent=False):
        with self._lock:
            if self._operation != Operation.NONE:
                self._refuse(PreconditionCode.STATION_BUSY, "An automated calibration operation is already active.")
            snapshot = self._current()
            self._check_authority(operation, snapshot, None, allow_intent=allow_intent,
                                  recovering=operation == Operation.RECOVER)
            token = uuid4().hex
            self._operation, self._token = operation, token
            self._cached = StationState(self._cached.recovery_required, operation, False, False,
                                        "An automated calibration operation is in progress.")
        try:
            yield snapshot, token
        finally:
            with self._lock:
                self._operation, self._token = Operation.NONE, None
                self.refresh_station_state()

    def _check_plan(self, plan, snapshot):
        try:
            current = self._preview(plan.request, snapshot)
        except CalibrationPreconditionError as exc:
            if exc.code == PreconditionCode.OPERATOR_REQUIRED:
                raise
            self._refuse(PreconditionCode.PLAN_CHANGED, str(exc))
        if current != plan:
            self._refuse(PreconditionCode.PLAN_CHANGED, "The AF plan, operator or station settings changed.")

    def revoke_challenge(self, challenge_id):
        with self._lock:
            self._challenges.pop(challenge_id, None)

    def revoke_challenges(self):
        with self._lock:
            self._challenges.clear()

    def mount_challenge(self, plan, *, resume_id=None):
        with self._lock:
            snapshot = self._current()
            self._check_plan(plan, snapshot)
            if self._operation != Operation.NONE:
                self._refuse(PreconditionCode.STATION_BUSY, "An automated calibration operation is already active.")
            self._check_authority(Operation.RUN, snapshot, None)
        if snapshot.mode == Mode.LIVE and self._admit_ramps is not None:
            self._admit_ramps(plan, interactive=True)
        with self._lock:
            snapshot = self._current()
            self._check_plan(plan, snapshot)
            if self._operation != Operation.NONE:
                self._refuse(PreconditionCode.STATION_BUSY, "An automated calibration operation is already active.")
            self._check_authority(Operation.RUN, snapshot, None)
            if resume_id is not None and resume_id not in self.resumable(plan):
                self._refuse(PreconditionCode.RESUME_INELIGIBLE, "The selected run cannot be resumed.")
            issue = self._clock.monotonic()
            self._challenges = {key: value for key, value in self._challenges.items() if issue - value.issued < 300}
            secret = secrets.token_urlsafe(32)
            self._challenges[secret] = _Challenge(plan.plan_sha256, resume_id, plan.operator, issue)
            return secret

    def _consume(self, plan, confirmation, resume_id, clock):
        if confirmation is None or not confirmation.challenge_id:
            self._refuse(PreconditionCode.CHALLENGE_REQUIRED, "Confirm the local Start or Resume action.")
        with self._lock:
            challenge = self._challenges.pop(confirmation.challenge_id, None)
        if challenge is None:
            self._refuse(PreconditionCode.CHALLENGE_INVALID, "The mount challenge is unknown, revoked or already used.")
        if self._clock.monotonic() - challenge.issued >= 300:
            self._refuse(PreconditionCode.CHALLENGE_EXPIRED, "The mount challenge expired.")
        if (challenge != _Challenge(plan.plan_sha256, resume_id, plan.operator, challenge.issued)
                or confirmation.operator != plan.operator or confirmation.plan_sha256 != plan.plan_sha256
                or (plan.mode == Mode.LIVE and (not isinstance(confirmation.probe_id, str)
                    or not confirmation.probe_id.strip()
                    or not all(value is True for value in (confirmation.probe_mounted_aligned,
                                                           confirmation.cooling_active, confirmation.work_area_clear))))):
            self._refuse(PreconditionCode.CONFIRMATION_MISMATCH, "The mount confirmation does not match this sweep.")
        return replace(confirmation, confirmed_utc=clock.utc_now())

    @contextmanager
    def _native_lease(self, snapshot, operation, token):
        if snapshot.mode == Mode.SIMULATED:
            yield
            return
        if self._lease is None or self._station_factory is None:
            self._refuse(PreconditionCode.STATION_BUSY, "Native calibration station ownership is unavailable.")
        with ExitStack() as stack:
            try:
                stack.enter_context(self._lease(STATION_RESOURCES, operation, token))
            except (HardwareSafetyError, HardwareError, OSError) as exc:
                self._refuse(PreconditionCode.STATION_BUSY, f"Could not acquire the AF station: {exc}")
            yield

    def _station(self, snapshot, clock):
        if snapshot.mode == Mode.LIVE:
            return self._station_factory(snapshot)
        if self._simulated_station is None or self._simulated_station.pending() is None:
            self._simulated_station = SimulatedStation(height=snapshot.config.af_demag.coil_position,
                                                       profile=self._simulation_profile)
        return self._simulated_station

    def _cooling(self, station, plan):
        root = getattr(station, "cooling_root", self.root / plan.mode.value.lower())
        return CoilCooling(root, plan.coil)

    def _check_thermal(self, snapshot, station):
        if snapshot.mode == Mode.LIVE and snapshot.thermal_required:
            guard = getattr(station, "thermal", None)
            if (not finite(snapshot.thermal_limit_c) or not finite(snapshot.thermal_max_age_s)
                    or snapshot.thermal_max_age_s <= 0 or guard is None
                    or (isinstance(guard, ThermalGuard) and (guard.limit_c != snapshot.thermal_limit_c
                        or guard.max_age_s != snapshot.thermal_max_age_s))):
                self._refuse(PreconditionCode.THERMAL_UNAVAILABLE, "The required AF thermal guard is unavailable.")

    def run(self, plan, confirmation, *, cancel, emit, resume_id=None):
        with self._claim(Operation.RUN) as (snapshot, token):
            self._check_plan(plan, snapshot)
            if snapshot.mode == Mode.LIVE and plan.request.meter_choice == MeterChoice.HIRST_SERIAL:
                check_port(snapshot.config, plan.request.serial_port)
            clock = self._clock if snapshot.mode == Mode.LIVE else self._simulation_clock
            journal = Journal(self.root, resume_id if resume_id is not None else str(uuid4()))
            with self._native_lease(snapshot, Operation.RUN, token):
                snapshot = self._current()
                self._check_authority(Operation.RUN, snapshot, token)
                self._check_plan(plan, snapshot)
                if snapshot.mode == Mode.LIVE and self._admit_ramps is not None:
                    self._admit_ramps(plan, interactive=False)
                confirmation = self._consume(plan, confirmation, resume_id, clock)
                meter_options = {}
                if snapshot.mode == Mode.LIVE and self._meter_factory is None:
                    meter_options = configured_hirst_meter(plan.request, snapshot.config, confirmation.probe_id)
                station = self._station(snapshot, clock)
                self._check_thermal(snapshot, station)
                return self._run_journal(journal, plan, confirmation, snapshot, token, station, clock,
                                         cancel=cancel, emit=emit, resume_id=resume_id, meter_options=meter_options)

    def _run_journal(self, journal, plan, confirmation, snapshot, token, station, clock, *, cancel, emit, resume_id,
                     meter_options):
        with ExitStack() as stack:
            try:
                if resume_id and not journal.folder.is_dir():
                    self._refuse(PreconditionCode.RESUME_INELIGIBLE, "The run does not exist.")
                stack.enter_context(journal.lock())
                if resume_id:
                    manifest, prior_plan = journal.manifest()
                    journal.load(repair_tail=True)
                    if (not self._resume_eligible(journal, prior_plan, plan)
                            or manifest["mount_confirmation"]["probe_id"] != confirmation.probe_id):
                        self._refuse(PreconditionCode.RESUME_INELIGIBLE, "The run or its original probe is ineligible for resume.")
                    # Invalidate the older terminal snapshot before extending the journal.
                    journal.artifact_path.unlink(missing_ok=True)
                    journal.report_path.unlink(missing_ok=True)
                else:
                    cap = plan.field_limit_mT
                    journal.create(plan, station_profile(snapshot.config, plan.request, cap, self._identity(snapshot)),
                                   effective_config(snapshot.config, plan.coil, cap), confirmation, clock.utc_now())
            except (OSError, HardwareSafetyError) as exc:
                self._refuse(PreconditionCode.STORAGE_UNAVAILABLE, f"AF evidence storage is unavailable: {exc}")
            coil = plan.coil.value.lower()
            ceiling = getattr(snapshot.config.af_demag, f"{coil}_ramp_max_v") / (2 if plan.coil == Coil.TRANSVERSE else 1)

            def authority():
                current = self._current()
                if (current.mode != snapshot.mode or current.operator != snapshot.operator
                        or current.config.af_demag != snapshot.config.af_demag
                        or current.config.motor_station != snapshot.config.motor_station
                        or (plan.request.meter_choice == MeterChoice.HIRST_SERIAL
                            and current.config.hirst_meter_profile != snapshot.config.hirst_meter_profile)
                        or self._identity(current) != self._identity(snapshot)):
                    self._refuse(PreconditionCode.PLAN_CHANGED, "The station snapshot changed during the sweep.")
                reason = self._blocker(Operation.RUN, token)
                if reason:
                    self._refuse(PreconditionCode.STATION_BUSY, reason)

            def meter_factory(session):
                if plan.mode == Mode.SIMULATED:
                    return SimulatedPeakMeter(session, profile=self._simulation_profile, clock=clock)
                if self._meter_factory is not None:
                    return self._meter_factory(plan.request, snapshot, confirmation.probe_id)
                return open_peak_meter(plan.request, snapshot.config, confirmation.probe_id, **meter_options)

            runner = SweepRunner(plan, journal, station, meter_factory, clock=clock, cancel=cancel, emit=emit,
                                 drive_cap=ceiling, confirmation=confirmation, resume=resume_id is not None,
                                 authority=authority, prediction=lambda point: self._registry.predict(plan, point),
                                 cooling=self._cooling(station, plan),
                                 thermal_required=snapshot.mode == Mode.LIVE and snapshot.thermal_required,
                                 thermal_limit=snapshot.thermal_limit_c)
            report = runner.execute()
            try:
                if not journal.write_failed and journal.rows and journal.rows[-1]["kind"] == "session_finished":
                    write_object(journal.artifact_path, runner.procedure.artifact(report))
                    report = replace(report, artifact_path=journal.artifact_path)
                if not journal.write_failed:
                    journal.write_report(report)
            except (OSError, CalibrationRegistryError, ValueError) as exc:
                report = run_report(journal, plan, state=RunState.FAILED if runner.safe else RunState.RECOVERY_REQUIRED,
                                    meter=runner.info, safe=runner.safe, error=f"Evidence publication failed: {exc}",
                                    completed=clock.utc_now(), points=runner.points, attempts=runner.attempts)
            text = "Sweep complete"
            if plan.request.procedure_id.verifies:
                text = "Active curve verified" if report.quality == Quality.PASS else "Drift flagged"
            runner.progress(Activity.IDLE, report.error or text, report=report)
            return report

    def _journals(self):
        if not self.root.exists():
            return
        for path in sorted(self.root.iterdir()):
            if path.is_dir() and (path / "manifest.json").is_file():
                yield Journal(self.root, path.name)

    def inspect(self, run_id):
        journal = Journal(self.root, run_id)
        _, plan = journal.manifest()
        journal.load()
        recovered = bool(journal.rows and journal.rows[-1]["kind"] == "recovery_verified")
        if journal.report_path.is_file() and not recovered:
            report = journal.read_report()
            if report.plan != plan:
                raise CalibrationRegistryError("The AF report does not match its manifest.")
            if report.artifact_path is not None:
                artifact = read_object(report.artifact_path)
                if artifact.get("journal_sha256") != file_digest(journal.path):
                    raise CalibrationRegistryError("The AF report does not match its terminal journal.")
            return report
        final = next((row for row in reversed(journal.rows)
                      if row["kind"] in {"session_started", "session_finished", "recovery_verified"}), None)
        meter = next((decoded(MeterInfo, row["payload"]["meter"]) for row in reversed(journal.rows)
                      if row["kind"] == "meter_prepared"), None)
        payload = final["payload"] if final else {}
        safe = payload.get("safe_state_confirmed") is True
        state = RunState(payload.get("state", RunState.FAILED)) if safe else RunState.RECOVERY_REQUIRED
        if recovered:
            state = RunState.CANCELLED if self._resume_eligible(journal, plan, plan) else RunState.FAILED
        return run_report(journal, plan, state=state, meter=meter, safe=safe,
                          error=payload.get("error") or "No complete terminal report was published.",
                          completed=final["utc"] if final else self._clock.utc_now())

    def procedures(self):
        latest = {}
        for journal in self._journals():
            report = self.inspect(journal.run_id)
            key = report.plan.request.procedure_id
            if key not in latest or report.completed_utc > latest[key].completed_utc:
                latest[key] = report
        return tuple(ProcedureInfo(pid, "Verify AF curve" if pid.verifies else "AF coil curve",
                                   pid.coil, not pid.verifies, last.run_id if last else None,
                                   last.completed_utc if last else None, last.quality if last else None,
                                   last.plan.mode if last else None)
                     for pid in ProcedureId for last in (latest.get(pid),))

    @staticmethod
    def _resume_eligible(journal, prior_plan, plan):
        if prior_plan != plan or not journal.rows:
            return False
        tail = journal.rows[-1]
        if tail["kind"] == "recovery_verified":
            previous = next((row for row in reversed(journal.rows[:-1])
                             if row["kind"] in {"session_started", "session_finished"}), None)
            return previous is not None and previous["kind"] == "session_started"
        unmatched = set()
        for row in journal.rows:
            if row["kind"] == "recovery_verified":
                unmatched.clear()
            elif row["kind"] in {"attempt_started", "attempt_finished"}:
                identity = row["payload"]["point_index"], row["payload"]["attempt_index"]
                if row["kind"] == "attempt_started":
                    unmatched.add(identity)
                else:
                    unmatched.discard(identity)
        return (tail["kind"] == "session_finished" and tail["payload"].get("safe_state_confirmed") is True
                and tail["payload"].get("failure_kind") in {"meter_timeout", "cancelled"} and not unmatched)

    def resumable(self, plan):
        snapshot = self._current()
        self._check_plan(plan, snapshot)
        if self._pending_for(snapshot):
            return ()
        result = []
        for journal in self._journals():
            _, prior = journal.manifest()
            if prior == plan:
                journal.load()
                if self._resume_eligible(journal, prior, plan):
                    result.append(journal.run_id)
        return tuple(result)

    def recover(self, *, emit):
        with self._claim(Operation.RECOVER) as (snapshot, token):
            pending = self._pending_for(snapshot)
            if not pending or not self._matches_recovery(pending):
                return False
            with self._native_lease(snapshot, Operation.RECOVER, token):
                self._check_authority(Operation.RECOVER, self._current(), token, recovering=True)
                station = self._station(snapshot, self._clock)
                run_id = pending["plan"].get("run_id")
                progress = Progress(run_id, None, emit, self._clock)
                progress(Activity.RECOVERING, "Verifying field-off and stationary motors")

                def record_recovery(proof):
                    if proof.safe_state_confirmed is not True:
                        raise HardwareSafetyError("Station recovery proof failed.")
                    if getattr(proof, "operation", pending["plan"]) != pending["plan"]:
                        raise HardwareSafetyError("The pending AF recovery operation changed.")
                    journal = Journal(self.root, run_id)
                    with journal.lock():
                        _, plan = journal.manifest()
                        if plan.plan_sha256 != pending["plan"].get("plan_sha256"):
                            raise CalibrationRegistryError("Recovery plan does not match its journal.")
                        journal.load(repair_tail=True)
                        journal.attempts()
                        replay_points(journal, plan)
                        clock = self._clock if plan.mode == Mode.LIVE else self._simulation_clock
                        stamp = clock.utc_now()
                        self._cooling(station, plan).mark(stamp)
                        journal.append("recovery_verified", {"safety_record_id": proof.treatment_id,
                                                              "safe_state_confirmed": True},
                                       uuid4().hex, stamp)

                try:
                    station.recover(before_finish=record_recovery)
                    return True
                except (OSError, HardwareSafetyError, CalibrationRegistryError):
                    return False

    def records(self, coil):
        snapshot = self._current()
        return self._registry.views(coil, snapshot.config, self._identity(snapshot))

    def _lifecycle_operator(self, snapshot):
        if snapshot.mode != Mode.LIVE:
            raise CalibrationRegistryError("AF approvals, apply and invalidation require live mode.")
        if not snapshot.operator.strip():
            self._refuse(PreconditionCode.OPERATOR_REQUIRED, "Sign in to change AF calibration records.")
        return snapshot.operator.strip()

    @contextmanager
    def _lifecycle(self):
        with self._claim(Operation.LIFECYCLE) as (snapshot, token):
            operator = self._lifecycle_operator(snapshot)
            with self._native_lease(snapshot, Operation.LIFECYCLE, token), self._registry.lock():
                current = self._current()
                self._check_authority(Operation.LIFECYCLE, current, token)
                if current != snapshot:
                    self._refuse(PreconditionCode.PLAN_CHANGED, "The station snapshot changed during admission.")
                yield current, operator

    def approve(self, run_id, *, notes, acknowledge_warn=False, valid_days=365):
        with self._lifecycle() as (_, operator):
            return self._registry.approve(self.inspect(run_id), operator, notes, acknowledge_warn, valid_days)

    def prepare_apply(self, record_id, *, reason, rollback=False):
        with self._lifecycle() as (snapshot, operator):
            return self._registry.prepare_apply(record_id, config=snapshot.config, identity=self._identity(snapshot),
                                                operator=operator, reason=reason, rollback=rollback)

    def reconcile_apply(self, persisted_config):
        if not self._registry.intent_path.exists():
            return "none"
        try:
            # Reconciliation reads persisted settings and the registry only.
            # It also runs after a cancelled close caused by a competing owner.
            with self._lock:
                if self._operation != Operation.NONE:
                    self._refuse(PreconditionCode.STATION_BUSY, "Calibration has not settled.")
                with self._registry.lock():
                    outcome = self._registry.reconcile(persisted_config)
                self._apply_block = ""
                self.refresh_station_state()
            return outcome
        except (OSError, HardwareSafetyError, CalibrationRegistryError, ValueError, TypeError, KeyError) as exc:
            self._apply_block = f"AF apply reconciliation is blocked. {exc}"
            self.refresh_station_state()
            return "blocked"

    def invalidate(self, record_id, *, reason):
        if not reason.strip():
            raise ValueError("An invalidation reason is required.")
        with self._lifecycle() as (_, operator):
            record = self._registry.registry.get(record_id)
            if record.procedure_id not in CURVE_IDS:
                raise CalibrationRegistryError("Select an AF calibration record to invalidate.")
            return self._registry.registry.invalidate(record_id, operator=operator, reason=reason,
                                                      now=self._registry.now())
