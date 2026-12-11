"""Step 4 FRONTEND surface tests and FRONTEND-owned fake CalibrationService."""
from __future__ import annotations

from dataclasses import replace
from datetime import datetime, timedelta, timezone
import math
from pathlib import Path
import threading
import time
import unittest
from unittest import mock

from PySide6 import QtCore, QtWidgets

from rapid_main.autocal import (
    ActiveCurve,
    Activity,
    AfPoint,
    AttemptStatus,
    CalibrationPreconditionError,
    CalibrationRegistryError,
    Coil,
    CoilRecords,
    CurveFit,
    CurveProposal,
    FixedDriveRamp,
    MeterChoice,
    MeterInfo,
    MeterRange,
    Mode,
    MountConfirmation,
    Operation,
    PeakMode,
    PeakSample,
    PointResult,
    PreconditionCode,
    ProcedureId,
    ProcedureInfo,
    Quality,
    QualityCheck,
    QualityLimits,
    RecordView,
    RepeatAttempt,
    RunEvent,
    RunPlan,
    RunReport,
    RunState,
    Stage,
    StationState,
    Sweep,
    SweepRequest,
)
from rapid_main.calibration_registry import CalibrationRecord
from rapid_main.config import AppConfig
from rapid_main.panels.automated_calibration import AutomatedCalibrationPanel, MountConfirmationDialog
from rapid_main.panels.calibration import CalibrationCenterPanel


def _make_fixed_ramp(coil: Coil, drive_v: float) -> FixedDriveRamp:
    return FixedDriveRamp(
        slope_up=1.0,
        slope_down=1.0,
        peak_monitor_voltage=drive_v * 1.2,
        sine_freq_hz=50.0,
        ramp_peak_voltage=drive_v,
        active_coil=coil.value.lower(),
        ramp_mode=3,
        hold_ms=100,
        ramp_down_mode=0,
        io_rate_hz=10000.0,
        noise_level=0,
    )


def _sample_active_curve() -> ActiveCurve:
    return ActiveCurve(
        knots=((0.12, 1.98), (0.24, 3.96), (0.36, 5.95), (0.48, 7.90), (0.60, 9.85)),
        min_mT=1.98,
        max_mT=9.85,
        source="Registry af-rec-001",
        registry_id="af-rec-001",
        sha256="a" * 64,
    )


def _sample_meter() -> MeterInfo:
    return MeterInfo(
        backend="hirst_gm0",
        model="Hirst GM08 / 908A",
        identity="HIRST-FAKE-01",
        firmware="1.4",
        qualification_id="qual-hirst-dc-peak",
        peak_mode=PeakMode.DC_PEAK,
        ranges=(
            MeterRange(3, 3.0, 0.001),
            MeterRange(2, 30.0, 0.01),
            MeterRange(1, 300.0, 0.1),
        ),
        reports_over_range=True,
    )


class FakeCalibrationService:
    """FRONTEND-owned fake facade matching CalibrationService public signatures."""

    def __init__(
        self,
        *,
        mode: Mode = Mode.LIVE,
        operator: str = "operator-a",
        recovery_required: bool = False,
        start_allowed: bool = True,
        apply_allowed: bool = True,
        station_reason: str = "",
        active_curve: ActiveCurve | None = None,
        outcome_quality: Quality = Quality.PASS,
        include_rejected_attempt: bool = True,
        evidence_root: Path | None = None,
    ) -> None:
        self.mode = mode
        self.operator = operator
        self.recovery_required = recovery_required
        self.start_allowed = start_allowed and not recovery_required
        self.apply_allowed = apply_allowed and not recovery_required and mode == Mode.LIVE
        self.station_reason = station_reason or ("Verify station safe state before proceeding." if recovery_required else "")
        self.active_curve = active_curve
        self.outcome_quality = outcome_quality
        self.include_rejected_attempt = include_rejected_attempt
        self.evidence_root = evidence_root or Path("C:/temp/rapid_autocal_fake")

        self.challenges: dict[str, tuple[str, str | None]] = {}
        self.revoked_challenges: list[str] = []
        self.run_calls: list[tuple[RunPlan, MountConfirmation | None, str | None]] = []
        self.recover_calls: int = 0
        self.recover_succeeds: bool = True
        self.approve_calls: list[tuple[str, str, bool, int | None]] = []
        self.prepare_apply_calls: list[tuple[str, str, bool]] = []
        self.invalidate_calls: list[tuple[str, str]] = []
        self.refuse_approve_error: Exception | None = None
        self.refuse_preview_error: CalibrationPreconditionError | None = None

        # Optional synchronization hook for mid-sweep testing
        self.pause_after_point: int | None = None
        self.point_paused_event = threading.Event()
        self.resume_gate = threading.Event()
        self.resume_gate.set()
        self.emit_cooling_and_range_change: bool = True
        self.emit_burst_progress: int = 0

        self._reports: dict[str, RunReport] = {}
        self._resumable: set[str] = set()
        self._records_by_coil: dict[Coil, dict[str, object]] = {
            Coil.AXIAL: {"awaiting": [], "active": None, "prior": [], "run_to_record": []},
            Coil.TRANSVERSE: {"awaiting": [], "active": None, "prior": [], "run_to_record": []},
        }
        now_utc = (datetime.now(timezone.utc) - timedelta(minutes=18)).isoformat()
        self._procedure_infos: dict[ProcedureId, ProcedureInfo] = {
            ProcedureId.AF_CURVE_AXIAL: ProcedureInfo(
                ProcedureId.AF_CURVE_AXIAL, "AF coil curve", Coil.AXIAL, True,
                "run-axial-prev", now_utc, Quality.PASS, mode,
            ),
            ProcedureId.AF_CURVE_TRANSVERSE: ProcedureInfo(
                ProcedureId.AF_CURVE_TRANSVERSE, "AF coil curve", Coil.TRANSVERSE, True,
                None, None, None, None,
            ),
            ProcedureId.AF_VERIFY_AXIAL: ProcedureInfo(
                ProcedureId.AF_VERIFY_AXIAL, "Verify AF curve", Coil.AXIAL, False,
                None, None, None, None,
            ),
            ProcedureId.AF_VERIFY_TRANSVERSE: ProcedureInfo(
                ProcedureId.AF_VERIFY_TRANSVERSE, "Verify AF curve", Coil.TRANSVERSE, False,
                None, None, None, None,
            ),
        }
        self._run_counter = 0

    def seed_prior_record(self, coil: Coil, record: RecordView, *, active: bool = False) -> None:
        bucket = self._records_by_coil[coil]
        if active:
            bucket["active"] = record
        else:
            bucket["prior"].append(record)
        bucket["run_to_record"].append((record.run_id, record.record_id))

    def seed_report(self, report: RunReport, *, resumable: bool = False) -> None:
        self._reports[report.run_id] = report
        if resumable:
            self._resumable.add(report.run_id)
        pid = report.plan.request.procedure_id
        self._procedure_infos[pid] = ProcedureInfo(
            pid,
            "Verify AF curve" if pid.verifies else "AF coil curve",
            pid.coil,
            not pid.verifies,
            report.run_id,
            report.completed_utc,
            report.quality,
            report.plan.mode,
        )

    def procedures(self) -> tuple[ProcedureInfo, ...]:
        return tuple(self._procedure_infos[pid] for pid in ProcedureId)

    def preview(self, request: SweepRequest) -> RunPlan:
        if self.refuse_preview_error is not None:
            raise self.refuse_preview_error
        if request.meter_choice == MeterChoice.HIRST_SERIAL and (
            request.serial_port is None or not 1 <= request.serial_port <= 256
        ):
            raise CalibrationPreconditionError(
                PreconditionCode.INVALID_REQUEST,
                "Select a Hirst serial port between COM1 and COM256.",
            )
        coil = request.procedure_id.coil
        if request.procedure_id.verifies:
            if self.active_curve is None:
                raise CalibrationPreconditionError(
                    PreconditionCode.ACTIVE_CURVE_REQUIRED,
                    "Verification requires an eligible applied AF curve.",
                )
            low, high = self.active_curve.min_mT, self.active_curve.max_mT
            points = []
            for idx, frac in enumerate((0.2, 0.5, 0.8), start=1):
                target = low + frac * (high - low)
                mon = target / 16.5
                points.append(
                    AfPoint(
                        idx, Sweep.VERIFY, mon / 1.2, target, mon, _make_fixed_ramp(coil, mon / 1.2)
                    )
                )
        else:
            if request.min_drive_v is None or request.max_drive_v is None or request.min_drive_v >= request.max_drive_v:
                raise CalibrationPreconditionError(
                    PreconditionCode.INVALID_REQUEST,
                    "Minimum drive must be strictly less than maximum drive.",
                )
            n = request.point_count
            step = (request.max_drive_v - request.min_drive_v) / max(1, n - 1)
            points = [
                AfPoint(
                    i + 1,
                    Sweep.UP,
                    round(request.min_drive_v + i * step, 4),
                    None,
                    None,
                    _make_fixed_ramp(coil, round(request.min_drive_v + i * step, 4)),
                )
                for i in range(n)
            ]
            if request.include_down:
                base_n = len(points)
                for offset, up_pt in enumerate(reversed(points[:-1]), start=1):
                    points.append(
                        replace(up_pt, index=base_n + offset, sweep=Sweep.DOWN, pair_index=up_pt.index)
                    )

        plan_hash = f"plan-{request.procedure_id.value}-{request.meter_choice.value}-{request.serial_port}-{len(points)}-{request.repeats}-{request.min_drive_v}-{request.max_drive_v}-{request.include_down}"
        return RunPlan(
            request=request,
            coil=coil,
            mode=self.mode,
            operator=self.operator,
            station_sha256="station-sha",
            config_sha256="config-sha",
            plan_sha256=plan_hash,
            active=self.active_curve,
            points=tuple(points),
            settle_s=2.0,
            cool_min_s=5.0,
            cool_max_s=30.0,
            monitor_limit_v=5.0,
            field_limit_mT=25.0,
            limits=QualityLimits(),
        )

    def station_state(self) -> StationState:
        return StationState(
            recovery_required=self.recovery_required,
            active_operation=Operation.NONE,
            start_allowed=self.start_allowed and not self.recovery_required,
            apply_allowed=self.apply_allowed and not self.recovery_required and self.mode == Mode.LIVE,
            reason=self.station_reason,
        )

    def records(self, coil: Coil) -> CoilRecords:
        bucket = self._records_by_coil[coil]
        return CoilRecords(
            coil=coil,
            awaiting_apply=tuple(bucket["awaiting"]),
            active=bucket["active"],
            prior_approved=tuple(bucket["prior"]),
            run_to_record=tuple(bucket["run_to_record"]),
        )

    def revoke_challenge(self, challenge_id: str) -> None:
        self.challenges.pop(challenge_id, None)
        self.revoked_challenges.append(challenge_id)

    def mount_challenge(self, plan: RunPlan, *, resume_id: str | None = None) -> str:
        if self.recovery_required:
            raise CalibrationPreconditionError(
                PreconditionCode.RECOVERY_REQUIRED,
                "A station operation requires verified recovery.",
            )
        if not self.start_allowed:
            raise CalibrationPreconditionError(
                PreconditionCode.STATION_BUSY,
                self.station_reason or "Station is busy.",
            )
        cid = f"challenge-{len(self.challenges) + len(self.revoked_challenges) + 1}"
        self.challenges[cid] = (plan.plan_sha256, resume_id)
        return cid

    def build_point_and_attempts(self, plan: RunPlan, point: AfPoint, *, warn_point: bool = False, fail_point: bool = False) -> tuple[PointResult, list[RepeatAttempt]]:
        now = datetime.now(timezone.utc).isoformat()
        mon = point.expected_monitor_v if point.expected_monitor_v is not None else round(point.target_drive_v * 1.2, 4)
        base_field = point.target_field_mT if point.target_field_mT is not None else round(mon * 16.5, 3)
        if warn_point:
            field_mean = round(base_field * 1.062, 3)  # 6.2% drift -> WARN (>=5%, <10%)
            field_sd = round(field_mean * 0.024, 4)    # 2.4% repeat -> WARN (>=2%, <5%)
        elif fail_point:
            field_mean = round(base_field * 1.125, 3)  # 12.5% drift -> FAIL (>=10%)
            field_sd = round(field_mean * 0.06, 4)
        else:
            field_mean = round(base_field * (1.008 if point.sweep == Sweep.DOWN else 1.002), 3)
            field_sd = round(max(0.008, field_mean * 0.004), 4)

        attempts: list[RepeatAttempt] = []
        ordinal = 1
        if self.include_rejected_attempt and point.index == 1:
            over_peak = PeakSample(now, None, 3, PeakMode.DC_PEAK, 3.05, "mT", 3.05, 3.05, True, True, True)
            base_s = PeakSample(now, None, 3, PeakMode.DC_PEAK, 0.002, "mT", 0.002, 0.002, False, True, True)
            attempts.append(
                RepeatAttempt(
                    point.index, 1, ordinal, now, now, base_s, over_peak,
                    point.target_drive_v, mon, None, None, 6.0, True,
                    AttemptStatus.OVER_RANGE, "Peak exceeded 3 mT range; stepped up to 30 mT.",
                )
            )
            ordinal += 1
        for rep in range(1, plan.request.repeats + 1):
            jitter = (rep - (plan.request.repeats + 1) / 2.0) * field_sd
            f_val = round(field_mean + jitter, 4)
            base_s = PeakSample(now, None, 2, PeakMode.DC_PEAK, 0.003, "mT", 0.003, 0.003, False, True, True)
            peak_s = PeakSample(now, None, 2, PeakMode.DC_PEAK, f_val, "mT", f_val, f_val, False, True, True)
            attempts.append(
                RepeatAttempt(
                    point.index, rep, ordinal, now, now, base_s, peak_s,
                    point.target_drive_v, mon, None, None, 7.5, True,
                    AttemptStatus.ACCEPTED, "",
                )
            )
            ordinal += 1

        checks: list[QualityCheck] = []
        rep_pct = 100.0 * field_sd / max(abs(field_mean), 0.1)
        rep_q = Quality.FAIL if rep_pct >= 5.0 else (Quality.WARN if rep_pct >= 2.0 else Quality.PASS)
        checks.append(QualityCheck("field_repeatability", rep_q, point.index, rep_pct, "%", 2.0, 5.0, "Field repeatability"))

        expected = point.target_field_mT
        if expected is None and plan.active is not None:
            expected = round(mon * 16.45, 3)
        delta_pct = None
        if expected is not None:
            delta_pct = 100.0 * (field_mean - expected) / expected
            d_q = Quality.FAIL if abs(delta_pct) >= 10.0 else (Quality.WARN if abs(delta_pct) >= 5.0 else Quality.PASS)
            checks.append(QualityCheck("drift", d_q, point.index, delta_pct, "%", 5.0, 10.0, "Drift from active curve"))
        else:
            checks.append(QualityCheck("no_prior_curve", Quality.PASS, point.index, None, "", None, None, "No prior curve"))

        hyst = 0.8 if point.sweep == Sweep.DOWN else None
        if hyst is not None:
            checks.append(QualityCheck("hysteresis", Quality.PASS, point.index, hyst, "%", 3.0, 7.0, "Down-sweep hysteresis"))

        res_mT = 0.085 if warn_point else (0.42 if fail_point else round(((point.index % 3) - 1) * 0.014, 4))
        pr = PointResult(
            point_index=point.index,
            sweep=point.sweep,
            target_drive_v=point.target_drive_v,
            range_index=2,
            full_scale_mT=30.0,
            checks=tuple(checks),
            accepted_n=plan.request.repeats,
            field_mean_mT=field_mean,
            field_sd_mT=field_sd,
            monitor_mean_v=mon,
            monitor_sd_v=0.0012,
            active_expected_mT=expected,
            active_delta_pct=delta_pct,
            residual_mT=res_mT if point.sweep == Sweep.UP else None,
            hysteresis_pct=hyst,
        )
        return pr, attempts

    def run(
        self,
        plan: RunPlan,
        confirmation: MountConfirmation | None,
        *,
        cancel: threading.Event,
        emit,
        resume_id: str | None = None,
    ) -> RunReport:
        self.run_calls.append((plan, confirmation, resume_id))
        if confirmation is None or confirmation.challenge_id not in self.challenges:
            raise CalibrationPreconditionError(
                PreconditionCode.CHALLENGE_INVALID,
                "The mount challenge is unknown, revoked or already used.",
            )
        stored_hash, stored_resume = self.challenges.pop(confirmation.challenge_id)
        if stored_hash != plan.plan_sha256 or stored_resume != resume_id:
            raise CalibrationPreconditionError(
                PreconditionCode.CONFIRMATION_MISMATCH,
                "The mount confirmation does not match this sweep.",
            )

        self._run_counter += 1
        run_id = resume_id or f"fake-run-{self._run_counter:03d}"
        started = datetime.now(timezone.utc).isoformat()
        seq = 0
        committed: list[PointResult] = []
        all_attempts: list[RepeatAttempt] = []
        state = RunState.COMPLETE
        error = ""

        def send(activity: Activity, text: str, *, point=None, repeat=None, remaining=None, result=None, report=None, st=RunState.RUNNING):
            nonlocal seq
            seq += 1
            emit(
                RunEvent(
                    run_id=run_id,
                    sequence=seq,
                    utc=datetime.now(timezone.utc).isoformat(),
                    stage=Stage.REVIEW if report else Stage.SWEEP,
                    state=report.state if report else st,
                    point_index=point,
                    total_points=len(plan.points),
                    repeat_index=repeat,
                    repeat_total=plan.request.repeats if not report else 0,
                    activity=activity,
                    remaining_s=remaining,
                    text=text,
                    point=result,
                    report=report,
                )
            )

        for idx, pt in enumerate(plan.points, start=1):
            if cancel.is_set():
                state = RunState.CANCELLED
                error = "Sweep stopped."
                send(Activity.STOPPING, "Stopping and verifying field is off…", point=idx, st=RunState.STOPPING)
                break
            if self.emit_cooling_and_range_change and idx == 1:
                send(Activity.RANGE_CHANGE, "Changing meter range", point=idx)
            for rep in range(1, plan.request.repeats + 1):
                if cancel.is_set():
                    state = RunState.CANCELLED
                    error = "Sweep stopped."
                    send(Activity.STOPPING, "Stopping and verifying field is off…", point=idx, repeat=rep, st=RunState.STOPPING)
                    break
                send(Activity.RAMPING, "Applying planned AF ramp", point=idx, repeat=rep)
                if self.emit_burst_progress:
                    for b in range(self.emit_burst_progress):
                        send(Activity.COOLING, f"Cooling · {10 - (b % 5)} s", point=idx, repeat=rep, remaining=float(10 - (b % 5)))
                elif self.emit_cooling_and_range_change and rep == 1:
                    send(Activity.COOLING, "Cooling · 12 s", point=idx, repeat=rep, remaining=11.4)
            if state != RunState.COMPLETE:
                break

            warn_here = self.outcome_quality == Quality.WARN and idx == min(3, len(plan.points))
            fail_here = self.outcome_quality == Quality.FAIL and idx == min(3, len(plan.points))
            pr, atts = self.build_point_and_attempts(plan, pt, warn_point=warn_here, fail_point=fail_here)
            committed.append(pr)
            all_attempts.extend(atts)
            send(Activity.IDLE, "Point committed", point=idx, result=pr)

            if self.pause_after_point == idx:
                self.point_paused_event.set()
                while not self.resume_gate.is_set() and not cancel.is_set():
                    time.sleep(0.01)
                if cancel.is_set():
                    state = RunState.CANCELLED
                    error = "Sweep stopped."
                    send(Activity.STOPPING, "Stopping and verifying field is off…", point=idx, st=RunState.STOPPING)
                    break

        checks = tuple(c for pt in committed for c in pt.checks)
        if state != RunState.COMPLETE:
            checks += (
                QualityCheck("incomplete_or_unsafe", Quality.FAIL, None, None, "", None, None, error or "Sweep incomplete."),
            )
        order = (Quality.PASS, Quality.WARN, Quality.FAIL)
        quality = max((c.quality for c in checks), default=Quality.PASS, key=order.index)
        up_pts = [pt for pt in committed if pt.sweep == Sweep.UP]
        fit = None
        proposal = None
        if len(up_pts) >= 2:
            xs = [pt.monitor_mean_v for pt in up_pts]
            ys = [pt.field_mean_mT for pt in up_pts]
            xc, yc = sum(xs) / len(xs), sum(ys) / len(ys)
            var = sum((x - xc) ** 2 for x in xs) or 1.0
            slope = sum((x - xc) * (y - yc) for x, y in zip(xs, ys)) / var
            intercept = yc - slope * xc
            res = tuple(y - (slope * x + intercept) for x, y in zip(xs, ys))
            fit = CurveFit(slope, intercept, math.sqrt(sum(r * r for r in res) / len(res)), res)
            if state == RunState.COMPLETE and quality != Quality.FAIL and not plan.request.procedure_id.verifies:
                proposal = CurveProposal(plan.coil, tuple(zip(xs, ys)), ys[0], min(ys[-1], plan.field_limit_mT), plan.config_sha256)

        ev_dir = self.evidence_root / run_id
        report = RunReport(
            run_id=run_id,
            plan=plan,
            started_utc=started,
            completed_utc=datetime.now(timezone.utc).isoformat(),
            state=state,
            quality=quality,
            meter=_sample_meter(),
            points=tuple(committed),
            attempts=tuple(all_attempts),
            checks=checks,
            fit=fit,
            proposal=proposal,
            evidence_path=ev_dir / "evidence.jsonl",
            artifact_path=ev_dir / "artifact.json" if state == RunState.COMPLETE else None,
            safe_state_confirmed=True,
            safety_record_ids=("station-fake-001",),
            error=error,
        )
        self.seed_report(report, resumable=(state == RunState.CANCELLED))
        send(Activity.IDLE, error or "Sweep complete", report=report, st=state)
        return report

    def inspect(self, run_id: str) -> RunReport:
        if run_id not in self._reports:
            raise OSError(f"Run {run_id} not found.")
        return self._reports[run_id]

    def resumable(self, plan: RunPlan) -> tuple[str, ...]:
        if self.recovery_required:
            return ()
        return tuple(
            rid
            for rid in sorted(self._resumable)
            if rid in self._reports and self._reports[rid].plan.plan_sha256 == plan.plan_sha256
        )

    def recover(self, *, emit) -> bool:
        self.recover_calls += 1
        emit(
            RunEvent(
                run_id="recovery",
                sequence=1,
                utc=datetime.now(timezone.utc).isoformat(),
                stage=Stage.PREPARE,
                state=RunState.RUNNING,
                point_index=None,
                total_points=0,
                repeat_index=None,
                repeat_total=0,
                activity=Activity.RECOVERING,
                remaining_s=None,
                text="Verifying field-off and stationary motors",
                point=None,
                report=None,
            )
        )
        if self.recover_succeeds:
            self.recovery_required = False
            self.start_allowed = True
            self.apply_allowed = self.mode == Mode.LIVE
            self.station_reason = ""
            return True
        return False

    def approve(
        self,
        run_id: str,
        *,
        notes: str,
        acknowledge_warn: bool = False,
        valid_days: int | None = 365,
    ) -> CalibrationRecord:
        self.approve_calls.append((run_id, notes, acknowledge_warn, valid_days))
        if self.refuse_approve_error is not None:
            raise self.refuse_approve_error
        if self.recovery_required:
            raise CalibrationPreconditionError(PreconditionCode.RECOVERY_REQUIRED, "Recovery required.")
        if self.mode != Mode.LIVE:
            raise CalibrationRegistryError("AF approvals require live mode.")
        report = self.inspect(run_id)
        if report.quality == Quality.WARN and (not acknowledge_warn or not notes.strip()):
            raise CalibrationRegistryError("WARN approval requires explicit acknowledgement and a reason.")
        if report.state != RunState.COMPLETE or report.quality == Quality.FAIL:
            raise CalibrationRegistryError("Only complete PASS or WARN live curves can be approved.")
        rec_id = f"af-rec-{len(self.approve_calls) + 100}"
        now = datetime.now(timezone.utc)
        expires = (now + timedelta(days=valid_days)).isoformat() if valid_days is not None else None
        view = RecordView(rec_id, run_id, now.isoformat(), expires, report.quality, True)
        bucket = self._records_by_coil[report.plan.coil]
        bucket["awaiting"].insert(0, view)
        bucket["run_to_record"].append((run_id, rec_id))
        return CalibrationRecord(
            record_id=rec_id,
            procedure_id=report.plan.request.procedure_id.value,
            procedure_name="AF coil curve",
            version=1,
            artifact_path="snapshot.json",
            artifact_sha256="b" * 64,
            source_artifact_path=str(report.artifact_path or report.evidence_path),
            approved_by=self.operator,
            approved_at_iso=now.isoformat(),
            expires_at_iso=expires or "",
            notes=notes.strip(),
        )

    def prepare_apply(self, record_id: str, *, reason: str, rollback: bool = False) -> AppConfig:
        self.prepare_apply_calls.append((record_id, reason, rollback))
        if not reason.strip():
            raise ValueError("An apply reason is required.")
        if self.recovery_required:
            raise CalibrationPreconditionError(PreconditionCode.RECOVERY_REQUIRED, "Recovery required.")
        return AppConfig()

    def reconcile_apply(self, persisted_config: AppConfig) -> str:
        return "none"

    def invalidate(self, record_id: str, *, reason: str) -> CalibrationRecord:
        self.invalidate_calls.append((record_id, reason))
        if not reason.strip():
            raise ValueError("An invalidation reason is required.")
        for coil, bucket in self._records_by_coil.items():
            if bucket["active"] is not None and bucket["active"].record_id == record_id:
                bucket["active"] = None
            bucket["awaiting"] = [r for r in bucket["awaiting"] if r.record_id != record_id]
            bucket["prior"] = [r for r in bucket["prior"] if r.record_id != record_id]
        return CalibrationRecord(
            record_id=record_id,
            procedure_id=ProcedureId.AF_CURVE_AXIAL.value,
            procedure_name="AF coil curve",
            version=1,
            artifact_path="snapshot.json",
            artifact_sha256="b" * 64,
            source_artifact_path="",
            approved_by=self.operator,
            approved_at_iso=datetime.now(timezone.utc).isoformat(),
            expires_at_iso="",
            notes=reason.strip(),
        )


def _tab_chain(start: QtWidgets.QWidget, count: int) -> list[QtWidgets.QWidget]:
    """Walk the Tab focus chain skipping non-focusable, hidden, or disabled widgets."""
    chain: list[QtWidgets.QWidget] = [start]
    seen = {id(start)}
    cur = start.nextInFocusChain()
    steps = 0
    while cur is not None and id(cur) not in seen and len(chain) < count and steps < 500:
        steps += 1
        seen.add(id(cur))
        tab_focus = bool(cur.focusPolicy() & QtCore.Qt.FocusPolicy.TabFocus)
        if tab_focus and cur.isEnabled() and cur.isVisible():
            parent = cur.parentWidget()
            # Skip internal QSpinBox/QComboBox editors and QAbstractScrollArea internal viewports
            is_internal_editor = isinstance(parent, (QtWidgets.QAbstractSpinBox, QtWidgets.QComboBox))
            is_internal_viewport = isinstance(parent, QtWidgets.QAbstractScrollArea) and cur is parent.viewport()
            if not is_internal_editor and not is_internal_viewport:
                chain.append(cur)
        cur = cur.nextInFocusChain()
    return chain


def _wait_until(predicate, timeout_s: float = 3.0) -> bool:
    deadline = time.monotonic() + timeout_s
    while time.monotonic() < deadline:
        QtWidgets.QApplication.processEvents()
        if predicate():
            return True
        time.sleep(0.01)
    QtWidgets.QApplication.processEvents()
    return bool(predicate())


class AutocalSurfaceTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls._qt_app = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])

    def _make_panel(
        self,
        service: FakeCalibrationService | None = None,
        *,
        close_with_config=None,
    ) -> tuple[AutomatedCalibrationPanel, FakeCalibrationService]:
        svc = service or FakeCalibrationService(active_curve=_sample_active_curve())
        panel = AutomatedCalibrationPanel(svc, close_with_config=close_with_config)
        self.addCleanup(panel.deleteLater)
        return panel, svc

    def test_calibration_center_hides_autocal_without_service_and_delegates_with_service(self) -> None:
        # Without injection: entry hidden, methods safe
        plain = CalibrationCenterPanel()
        self.addCleanup(plain.deleteLater)
        items = [plain._procedure.itemData(i) for i in range(plain._procedure.count())]
        self.assertNotIn("autocal", items)
        self.assertFalse(plain.autocal_active())
        self.assertIsNone(plain.autocal_companion_status())
        plain.stop_autocal()  # idempotent no-op
        plain.open_automated_calibration()  # safe no-op

        # With injection: entry present, methods delegate cleanly
        svc = FakeCalibrationService(active_curve=_sample_active_curve())
        center = CalibrationCenterPanel(autocal_service=svc, close_with_config=lambda cfg: False)
        self.addCleanup(center.deleteLater)
        items_injected = [center._procedure.itemData(i) for i in range(center._procedure.count())]
        self.assertIn("autocal", items_injected)
        self.assertNotEqual(center._procedure.currentData(), "autocal")
        center.open_automated_calibration()
        self.assertEqual(center._procedure.currentData(), "autocal")
        self.assertFalse(center.autocal_active())
        self.assertIsNone(center.autocal_companion_status())

    def test_responsive_layout_at_939_and_940_px(self) -> None:
        panel, _ = self._make_panel()
        panel.show()
        panel.resize(939, 760)
        QtWidgets.QApplication.processEvents()
        self.assertEqual(panel.layout_mode, "stacked")
        self.assertEqual(
            panel._responsive_layout.direction(),
            QtWidgets.QBoxLayout.Direction.TopToBottom,
        )

        panel.resize(940, 760)
        QtWidgets.QApplication.processEvents()
        self.assertEqual(panel.layout_mode, "two-column")
        self.assertEqual(
            panel._responsive_layout.direction(),
            QtWidgets.QBoxLayout.Direction.LeftToRight,
        )
        self.assertEqual(panel.procedure_list_card.width(), 248)
        self.assertEqual(panel._responsive_layout.spacing(), 16)

    def test_accessible_names_native_roles_and_tab_order(self) -> None:
        panel, svc = self._make_panel()
        # Prepare accessible names & roles
        self.assertIsInstance(panel.procedure_combo, QtWidgets.QComboBox)
        self.assertEqual(panel.procedure_combo.accessibleName(), "Procedure")
        self.assertEqual(panel.coil_combo.accessibleName(), "Coil")
        self.assertEqual(panel.meter_combo.accessibleName(), "Meter")
        self.assertEqual(panel.serial_port_combo.accessibleName(), "Serial port")
        self.assertEqual(panel.probe_id_edit.accessibleName(), "Probe ID")
        self.assertEqual(panel.min_drive_spin.accessibleName(), "Minimum drive")
        self.assertEqual(panel.max_drive_spin.accessibleName(), "Maximum drive")
        self.assertEqual(panel.point_count_spin.accessibleName(), "Point count")
        self.assertEqual(panel.repeats_spin.accessibleName(), "Repeats")
        self.assertEqual(panel.include_down_check.accessibleName(), "Include down-sweep")
        self.assertEqual(panel.start_btn.accessibleName(), "Confirm probe and start")
        self.assertEqual(panel.resume_btn.accessibleName(), "Confirm probe and resume")
        self.assertEqual(panel.verify_safe_btn.accessibleName(), "Verify safe state")

        # Sweep / Review / Approve accessible names
        self.assertEqual(panel.stop_btn.accessibleName(), "Stop sweep")
        self.assertEqual(panel.sweep_progress.accessibleName(), "Sweep progress")
        self.assertEqual(panel.plots.curve_plot.accessibleName(), "AF curve plot")
        self.assertEqual(panel.plots.residual_plot.accessibleName(), "Residual plot")
        self.assertEqual(panel.points_table.accessibleName(), "Point results")
        self.assertEqual(panel.repeat_details_btn.accessibleName(), "Repeat details")
        self.assertEqual(panel.copy_path_btn.accessibleName(), "Copy path")
        self.assertEqual(panel.open_folder_btn.accessibleName(), "Open evidence folder")
        self.assertEqual(panel.valid_days_spin.accessibleName(), "Valid days")
        self.assertEqual(panel.ack_warn_check.accessibleName(), "Acknowledge warning")
        self.assertEqual(panel.reason_edit.accessibleName(), "Approval or action reason")
        self.assertEqual(panel.approve_btn.accessibleName(), "Approve curve")
        self.assertEqual(panel.apply_btn.accessibleName(), "Apply curve and close RAPID")
        self.assertEqual(panel.invalidate_btn.accessibleName(), "Invalidate record")
        self.assertEqual(panel.rollback_btn.accessibleName(), "Apply prior approved curve")

        # Serial port only visible for Hirst serial
        panel.show()
        QtWidgets.QApplication.processEvents()
        self.assertFalse(panel.serial_port_combo.isVisible())
        panel.meter_combo.setCurrentIndex(1)  # Hirst 908A (serial)
        panel.serial_port_combo.setCurrentIndex(3)  # COM3 -> valid plan, enables Start
        QtWidgets.QApplication.processEvents()
        self.assertTrue(panel.serial_port_combo.isVisible())

        # Verify tab order chain in Prepare (skipping hidden/disabled/non-focusable widgets)
        prepare_order = _tab_chain(panel.procedure_combo, 11)
        self.assertEqual(
            prepare_order,
            [
                panel.procedure_combo,
                panel.coil_combo,
                panel.meter_combo,
                panel.serial_port_combo,
                panel.probe_id_edit,
                panel.min_drive_spin,
                panel.max_drive_spin,
                panel.point_count_spin,
                panel.repeats_spin,
                panel.include_down_check,
                panel.start_btn,
            ],
        )

        # Confirmation dialog accessible names & tab order
        plan = svc.preview(SweepRequest(ProcedureId.AF_CURVE_AXIAL, MeterChoice.AUTO_USB, None, 0.1, 0.5, 5, 3, False))
        dlg = MountConfirmationDialog(plan, probe_id="Hirst-01", parent=panel)
        self.addCleanup(dlg.deleteLater)
        dlg.show()
        QtWidgets.QApplication.processEvents()
        self.assertEqual(dlg.mounted_check.accessibleName(), "Mounted and aligned")
        self.assertEqual(dlg.cooling_check.accessibleName(), "Cooling active")
        self.assertEqual(dlg.area_check.accessibleName(), "Work area clear")
        self.assertEqual(dlg.confirm_btn.accessibleName(), "Start sweep")
        self.assertEqual(dlg.cancel_btn.accessibleName(), "Cancel")
        self.assertFalse(dlg.confirm_btn.isEnabled())
        dlg.mounted_check.setChecked(True)
        dlg.cooling_check.setChecked(True)
        self.assertFalse(dlg.confirm_btn.isEnabled())
        dlg.area_check.setChecked(True)
        self.assertTrue(dlg.confirm_btn.isEnabled())
        self.assertEqual(
            _tab_chain(dlg.mounted_check, 5),
            [dlg.mounted_check, dlg.cooling_check, dlg.area_check, dlg.confirm_btn, dlg.cancel_btn],
        )

    def test_stepper_prevents_jumping_over_eligibility_and_challenge_revokes_on_cancel(self) -> None:
        panel, svc = self._make_panel()
        self.assertEqual(panel.current_stage, Stage.PREPARE)
        self.assertIn("Step 1 of 4", panel.stepper_status_label.text())
        self.assertFalse(panel._step_buttons[Stage.SWEEP].isEnabled())
        self.assertFalse(panel._step_buttons[Stage.REVIEW].isEnabled())
        self.assertFalse(panel._step_buttons[Stage.APPROVE].isEnabled())

        # Attempt to jump directly to Approve/Review/Sweep must stay on Prepare
        panel._on_stepper_clicked(Stage.APPROVE)
        panel._on_stepper_clicked(Stage.REVIEW)
        panel._on_stepper_clicked(Stage.SWEEP)
        self.assertEqual(panel.current_stage, Stage.PREPARE)

        # Cancelling mount dialog revokes challenge and never calls run()
        panel.probe_id_edit.setText("Probe-A")
        with mock.patch.object(
            MountConfirmationDialog,
            "exec",
            new=lambda _dlg: QtWidgets.QDialog.DialogCode.Rejected,
        ):
            panel.start_btn.click()
        self.assertEqual(len(svc.run_calls), 0)
        self.assertEqual(len(svc.revoked_challenges), 1)

    def test_mid_sweep_stop_companion_status_while_hidden_and_partial_review(self) -> None:
        svc = FakeCalibrationService(active_curve=_sample_active_curve())
        svc.pause_after_point = 2
        svc.resume_gate.clear()
        center = CalibrationCenterPanel(autocal_service=svc)
        self.addCleanup(center.deleteLater)
        center.open_automated_calibration()
        panel = center._autocal_panel
        assert panel is not None
        panel.probe_id_edit.setText("Hirst-Probe-01")

        def accept_mount(dlg_self: MountConfirmationDialog) -> int:
            dlg_self.mounted_check.setChecked(True)
            dlg_self.cooling_check.setChecked(True)
            dlg_self.area_check.setChecked(True)
            return QtWidgets.QDialog.DialogCode.Accepted

        with mock.patch.object(MountConfirmationDialog, "exec", new=accept_mount):
            panel.start_btn.click()

        self.assertTrue(_wait_until(lambda: svc.point_paused_event.is_set() and len(panel._sweep_points) == 2))
        self.assertTrue(center.autocal_active())
        self.assertFalse(center._procedure.isEnabled())

        # Hide panel: Companion status MUST still publish active sweep triples
        center.hide()
        status = center.autocal_companion_status()
        self.assertIsNotNone(status)
        assert status is not None
        self.assertEqual(status["coil"], "axial")
        self.assertEqual(status["state"], "sweeping")
        self.assertFalse(status["simulated"])
        self.assertEqual(status["point"], 2)
        self.assertEqual(status["total"], 5)
        self.assertEqual(len(status["points"]), 2)
        self.assertEqual(len(status["points"][0]), 3)

        # Stop sets cancel event directly and is idempotent
        center.stop_autocal()
        center.stop_autocal()
        self.assertIn("Stopping and verifying field is off", panel.sweep_activity_chip.text())
        self.assertFalse(panel.stop_btn.isEnabled())
        stopping_status = center.autocal_companion_status()
        self.assertIsNotNone(stopping_status)
        assert stopping_status is not None
        self.assertEqual(stopping_status["state"], "stopping")

        self.assertTrue(_wait_until(lambda: not center.autocal_active()))
        self.assertEqual(panel.current_stage, Stage.REVIEW)
        self.assertEqual(panel.points_table.rowCount(), 2)
        self.assertIn("Sweep stopped", panel.review_headline_label.text())

        # Companion status in Review reports "review" and committed count
        review_status = center.autocal_companion_status()
        self.assertIsNotNone(review_status)
        assert review_status is not None
        self.assertEqual(review_status["state"], "review")
        self.assertEqual(review_status["point"], 2)

        # Leaving Review (e.g. to Approve or Prepare) returns None
        panel._set_stage(Stage.APPROVE)
        self.assertIsNone(center.autocal_companion_status())

    def test_review_repeat_details_clipboard_warn_approval_and_cancelled_apply(self) -> None:
        svc = FakeCalibrationService(active_curve=_sample_active_curve(), outcome_quality=Quality.WARN)
        svc.seed_prior_record(
            Coil.AXIAL,
            RecordView("af-rec-prior", "run-old", "2026-10-01T12:00:00+00:00", None, Quality.PASS, True),
        )
        close_calls: list[AppConfig] = []

        def cancel_close(cfg: AppConfig) -> bool:
            close_calls.append(cfg)
            return False

        panel, _ = self._make_panel(svc, close_with_config=cancel_close)
        panel.show()
        panel.probe_id_edit.setText("Hirst-Probe-02")

        def accept_mount(dlg_self: MountConfirmationDialog) -> int:
            dlg_self.mounted_check.setChecked(True)
            dlg_self.cooling_check.setChecked(True)
            dlg_self.area_check.setChecked(True)
            return QtWidgets.QDialog.DialogCode.Accepted

        with mock.patch.object(MountConfirmationDialog, "exec", new=accept_mount):
            panel.start_btn.click()

        self.assertTrue(_wait_until(lambda: not panel.is_active() and panel.current_stage == Stage.REVIEW))
        self.assertIn("WARNING", panel.review_quality_chip.text())
        self.assertEqual(panel.points_table.rowCount(), 5)
        self.assertIn("AF curve:", panel.plots.curve_plot.accessibleDescription())
        self.assertIn("prior curve overlaid", panel.plots.curve_plot.accessibleDescription())
        self.assertIn("residuals", panel.plots.residual_plot.accessibleDescription().lower())

        # Keyboard-accessible Repeat details shows rejected OVER_RANGE attempt on point 1
        panel.points_table.selectRow(0)
        panel.repeat_details_btn.click()
        self.assertTrue(panel.repeat_drawer.isVisible())
        statuses = [panel.attempts_table.item(r, 2).text() for r in range(panel.attempts_table.rowCount())]
        self.assertIn("OVER_RANGE", statuses)
        self.assertIn("ACCEPTED", statuses)

        # Copy path copies evidence path
        panel.copy_path_btn.click()
        self.assertIn("evidence.jsonl", QtWidgets.QApplication.clipboard().text())

        # Move to Approve: WARN requires Acknowledge warning + nonblank reason
        panel.to_approve_btn.click()
        self.assertEqual(panel.current_stage, Stage.APPROVE)
        self.assertFalse(panel.approve_btn.isEnabled())
        panel.ack_warn_check.setChecked(True)
        self.assertFalse(panel.approve_btn.isEnabled())
        panel.reason_edit.setText("Verified drift within pilot tolerance.")
        self.assertTrue(panel.approve_btn.isEnabled())

        panel.approve_btn.click()
        self.assertTrue(_wait_until(lambda: not panel.is_active() and len(svc.approve_calls) == 1))
        self.assertIn("Approved · awaiting apply", panel.approve_status_chip.text())
        self.assertTrue(panel.apply_btn.isEnabled())

        # Apply with cancelled shutdown stays on Approved · awaiting apply
        with mock.patch.object(QtWidgets.QMessageBox, "question", return_value=QtWidgets.QMessageBox.StandardButton.Yes):
            panel.apply_btn.click()
            self.assertTrue(_wait_until(lambda: not panel.is_active() and len(close_calls) == 1))
        self.assertIn("Approved · awaiting apply", panel.approve_status_chip.text())

        # Rollback (Apply prior approved curve) and Invalidate
        self.assertTrue(panel.rollback_btn.isEnabled())
        self.assertTrue(panel.invalidate_btn.isEnabled())
        panel.reason_edit.setText("Superseding record")
        panel.invalidate_btn.click()
        self.assertTrue(_wait_until(lambda: not panel.is_active() and len(svc.invalidate_calls) == 1))

    def test_verification_ends_at_review_and_simulated_blocks_approval(self) -> None:
        # Verification
        svc = FakeCalibrationService(active_curve=_sample_active_curve(), outcome_quality=Quality.PASS)
        panel, _ = self._make_panel(svc)
        panel.procedure_combo.setCurrentIndex(1)  # Verify AF curve
        QtWidgets.QApplication.processEvents()
        self.assertIn("Read-only verification targets", panel.plan_points_label.text())
        panel.probe_id_edit.setText("Hirst-Verify-01")

        def accept_mount(dlg_self: MountConfirmationDialog) -> int:
            dlg_self.mounted_check.setChecked(True)
            dlg_self.cooling_check.setChecked(True)
            dlg_self.area_check.setChecked(True)
            return QtWidgets.QDialog.DialogCode.Accepted

        with mock.patch.object(MountConfirmationDialog, "exec", new=accept_mount):
            panel.start_btn.click()

        self.assertTrue(_wait_until(lambda: not panel.is_active() and panel.current_stage == Stage.REVIEW))
        self.assertIn("Active curve verified", panel.review_headline_label.text())
        self.assertFalse(panel._step_buttons[Stage.APPROVE].isEnabled())
        self.assertIsNone(panel.companion_status())

        # Simulated mode requires local Start click (no physical checkboxes) and disables Approve controls
        sim_svc = FakeCalibrationService(mode=Mode.SIMULATED, active_curve=_sample_active_curve())
        sim_panel, _ = self._make_panel(sim_svc)
        self.assertIn("SIMULATED", sim_panel.mode_chip.text())
        with mock.patch.object(
            MountConfirmationDialog,
            "exec",
            new=lambda _dlg: QtWidgets.QDialog.DialogCode.Accepted,
        ):
            sim_panel.start_btn.click()
        self.assertTrue(_wait_until(lambda: not sim_panel.is_active() and sim_panel.current_stage == Stage.REVIEW))
        self.assertIn("SIMULATED", sim_panel.review_sim_chip.text())
        sim_panel._set_stage(Stage.APPROVE)
        self.assertFalse(sim_panel.approve_btn.isEnabled())
        self.assertFalse(sim_panel.apply_btn.isEnabled())
        self.assertIn("Simulated runs cannot be approved", sim_panel.approve_unavailable_label.text())
        self.assertIn("evidence.jsonl", sim_panel.approve_evidence_label.text())

    def test_recovery_required_locks_controls_and_verify_safe_state_recovers(self) -> None:
        svc = FakeCalibrationService(recovery_required=True, active_curve=_sample_active_curve())
        panel, _ = self._make_panel(svc)
        panel.show()
        QtWidgets.QApplication.processEvents()

        self.assertTrue(panel.recovery_banner.isVisible())
        self.assertFalse(panel.start_btn.isEnabled())
        self.assertFalse(panel.resume_btn.isEnabled())
        self.assertTrue(panel.verify_safe_btn.isEnabled())

        # Clicking Verify safe state needs no energization confirmation and unlocks on success
        panel.verify_safe_btn.click()
        self.assertTrue(_wait_until(lambda: not panel.is_active() and svc.recover_calls == 1))
        self.assertFalse(panel.recovery_banner.isVisible())
        self.assertTrue(panel.start_btn.isEnabled())

    def test_typed_service_refusal_handled_gracefully(self) -> None:
        svc = FakeCalibrationService(active_curve=_sample_active_curve())
        svc.refuse_approve_error = CalibrationPreconditionError(
            PreconditionCode.STATION_BUSY, "Another station owner holds the ADwin lease."
        )
        panel, _ = self._make_panel(svc)
        panel.probe_id_edit.setText("Hirst-03")

        def accept_mount(dlg_self: MountConfirmationDialog) -> int:
            dlg_self.mounted_check.setChecked(True)
            dlg_self.cooling_check.setChecked(True)
            dlg_self.area_check.setChecked(True)
            return QtWidgets.QDialog.DialogCode.Accepted

        with mock.patch.object(MountConfirmationDialog, "exec", new=accept_mount):
            panel.start_btn.click()
        self.assertTrue(_wait_until(lambda: not panel.is_active() and panel.current_stage == Stage.REVIEW))
        panel._set_stage(Stage.APPROVE)
        panel.approve_btn.click()
        self.assertTrue(_wait_until(lambda: not panel.is_active() and len(svc.approve_calls) == 1))
        self.assertIn("ADwin lease", panel.lifecycle_feedback_label.text())

    def test_cooling_range_change_down_sweep_resume_and_stage_tab_orders(self) -> None:
        svc = FakeCalibrationService(active_curve=_sample_active_curve(), outcome_quality=Quality.PASS)
        panel, _ = self._make_panel(svc)
        panel.show()
        panel.resize(960, 820)
        panel.probe_id_edit.setText("Hirst-04")
        panel.include_down_check.setChecked(True)
        QtWidgets.QApplication.processEvents()

        # Verify empty procedure row shows "No runs yet"
        transverse_row = panel._proc_rows[ProcedureId.AF_CURVE_TRANSVERSE]
        self.assertIn("No runs yet", transverse_row.accessibleDescription())

        # Deliver synthetic range-change and cooling events directly to verify formatting & Sweep tab order
        panel._set_stage(Stage.SWEEP, force=True)
        panel.stop_btn.setEnabled(True)
        panel._render_progress_event(
            RunEvent(
                "r1", 1, datetime.now(timezone.utc).isoformat(), Stage.SWEEP, RunState.RUNNING,
                1, 9, None, 3, Activity.RANGE_CHANGE, None, "Changing meter range", None, None,
            )
        )
        self.assertIn("Changing meter range", panel.sweep_activity_chip.text())
        panel._render_progress_event(
            RunEvent(
                "r1", 2, datetime.now(timezone.utc).isoformat(), Stage.SWEEP, RunState.RUNNING,
                2, 9, 2, 3, Activity.COOLING, 14.2, "Cooling · 15 s", None, None,
            )
        )
        self.assertIn("Cooling · 15s", panel.sweep_activity_chip.text())
        self.assertEqual(panel.sweep_point_label.text(), "Point 2 of 9 · Repeat 2 of 3")
        self.assertEqual(
            _tab_chain(panel.stop_btn, 4),
            [panel.stop_btn, panel.sweep_progress, panel.plots.curve_plot, panel.plots.residual_plot],
        )
        panel.stop_btn.setEnabled(False)
        panel._set_stage(Stage.PREPARE, force=True)

        # Complete an UP+DOWN sweep and verify Review & Approve tab orders
        def accept_mount(dlg_self: MountConfirmationDialog) -> int:
            dlg_self.mounted_check.setChecked(True)
            dlg_self.cooling_check.setChecked(True)
            dlg_self.area_check.setChecked(True)
            return QtWidgets.QDialog.DialogCode.Accepted

        with mock.patch.object(MountConfirmationDialog, "exec", new=accept_mount):
            panel.start_btn.click()
        self.assertTrue(_wait_until(lambda: not panel.is_active() and panel.current_stage == Stage.REVIEW))
        # 5 UP + 4 DOWN = 9 points
        self.assertEqual(panel.points_table.rowCount(), 9)
        self.assertIn("DOWN point(s)", panel.plots.curve_plot.accessibleDescription())
        self.assertEqual(
            _tab_chain(panel.points_table, 4),
            [panel.points_table, panel.repeat_details_btn, panel.copy_path_btn, panel.open_folder_btn],
        )

        # Check Approve tab order
        panel._set_stage(Stage.APPROVE)
        QtWidgets.QApplication.processEvents()
        self.assertEqual(
            _tab_chain(panel.valid_days_spin, 3),
            [panel.valid_days_spin, panel.reason_edit, panel.approve_btn],
        )

    def test_resumable_run_enables_resume_button_and_failed_run_explains_block(self) -> None:
        svc = FakeCalibrationService(active_curve=_sample_active_curve(), outcome_quality=Quality.FAIL)
        panel, _ = self._make_panel(svc)
        panel.show()
        panel.probe_id_edit.setText("Hirst-05")
        plan = panel._current_plan
        assert plan is not None

        # Seed a resumable cancelled run matching current plan
        partial_pt, atts = svc.build_point_and_attempts(plan, plan.points[0])
        cancelled_report = RunReport(
            run_id="run-resumable-1",
            plan=plan,
            started_utc=datetime.now(timezone.utc).isoformat(),
            completed_utc=datetime.now(timezone.utc).isoformat(),
            state=RunState.CANCELLED,
            quality=Quality.FAIL,
            meter=_sample_meter(),
            points=(partial_pt,),
            attempts=tuple(atts),
            checks=(QualityCheck("incomplete_or_unsafe", Quality.FAIL, None, None, "", None, None, "Sweep stopped."),),
            fit=None,
            proposal=None,
            evidence_path=svc.evidence_root / "run-resumable-1" / "evidence.jsonl",
            artifact_path=None,
            safe_state_confirmed=True,
            safety_record_ids=("station-1",),
            error="Sweep stopped.",
        )
        svc.seed_report(cancelled_report, resumable=True)
        panel.refresh_all()
        QtWidgets.QApplication.processEvents()
        self.assertTrue(panel.resume_btn.isVisible())
        self.assertTrue(panel.resume_btn.isEnabled())

        def accept_resume(dlg_self: MountConfirmationDialog) -> int:
            self.assertEqual(dlg_self.confirm_btn.accessibleName(), "Resume sweep")
            dlg_self.mounted_check.setChecked(True)
            dlg_self.cooling_check.setChecked(True)
            dlg_self.area_check.setChecked(True)
            return QtWidgets.QDialog.DialogCode.Accepted

        with mock.patch.object(MountConfirmationDialog, "exec", new=accept_resume):
            panel.resume_btn.click()
        self.assertTrue(_wait_until(lambda: not panel.is_active() and panel.current_stage == Stage.REVIEW))
        self.assertEqual(svc.run_calls[-1][2], "run-resumable-1")
        self.assertIn("ERROR", panel.review_quality_chip.text())

        # Failed run explains why approval is unavailable while keeping evidence reachable
        panel._set_stage(Stage.APPROVE)
        self.assertFalse(panel.approve_btn.isEnabled())
        self.assertIn("Failed runs cannot be approved", panel.approve_unavailable_label.text())
        self.assertIn("evidence.jsonl", panel.approve_evidence_label.text())


if __name__ == "__main__":
    unittest.main(verbosity=2)
