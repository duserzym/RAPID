"""AF-specific policy applied at both registry and operator service boundaries."""
from collections import defaultdict
from dataclasses import asdict
from datetime import datetime, timedelta
from pathlib import Path
from statistics import mean

from rapid_main.calibration_registry import CalibrationRegistryError
from rapid_main.config import AppConfig
from rapidpy_common.adwin_af import AdwinRampResult
from rapidpy_common.af_readback_guard import accepted_guard

from .af import canonical_json, digest, effective_config, finite, matches_config_digest, reduce_point, station_profile
from .evidence import CURVE_SCHEMA, INTENT_SCHEMA, Journal, decoded, file_digest, read_object, write_object
from .meter import MeterQualification
from .model import (AttemptStatus, Coil, CoilRecords, MeterInfo, Mode, ProcedureId,
                    Quality, RecordView, RepeatAttempt, RunState, Sweep)
from .runner import artifact_payload, classify_peak, replay_points, run_report, validate_sample


CURVE_IDS = frozenset(p.value for p in ProcedureId if not p.verifies)
def _refuse(message):
    raise CalibrationRegistryError(message)


def _validate_committed_points(journal, plan, manifest, points):
    """Tie each committed statistic to a qualified batch and its ramp evidence."""
    af = manifest["effective_config"]["af_demag"]
    ceiling = af[f"{plan.coil.value.lower()}_ramp_max_v"] / (2 if plan.coil == Coil.TRANSVERSE else 1)
    prepared = {}
    attempts = defaultdict(list)
    drive_curve = []
    for row in journal.rows:
        kind, data, session = row["kind"], row["payload"], row["session_id"]
        if kind == "meter_prepared":
            qualification = decoded(MeterQualification, data.get("policy"))
            if qualification.info != decoded(MeterInfo, data.get("meter")):
                _refuse("AF meter identity does not match its qualification.")
            if qualification.info.backend.strip().casefold() == "simulation":
                _refuse("AF approval requires a live meter profile.")
            prepared[session] = qualification
        elif kind == "attempt_finished":
            attempts[session, data["point_index"]].append(data)
        elif kind == "point_committed":
            point_index = data["point"]["point_index"]
            point = plan.points[point_index - 1]
            committed = points[point_index - 1]
            qualification = prepared.get(session)
            batch = attempts[session, point_index][-plan.request.repeats:]
            if qualification is None or len(batch) != plan.request.repeats:
                _refuse("An AF point is missing its qualified meter or complete repeat batch.")
            qualification.validate_field_cap(plan.field_limit_mT)
            info = qualification.info
            meter_range = next((r for r in info.ranges if r.index == committed.range_index), None)
            if meter_range is None:
                _refuse("AF point uses an unqualified meter range.")
            repeats = []
            for index, reading in enumerate(batch, 1):
                repeat = decoded(RepeatAttempt, reading["attempt"])
                proof = reading.get("field_off")
                if (repeat.repeat_index != index or repeat.status != AttemptStatus.ACCEPTED
                        or repeat.baseline is None or repeat.peak is None or not repeat.outputs_off_verified
                        or not isinstance(proof, dict) or proof.get("simulated") is not False
                        or proof.get("safe_state_confirmed") is not True or proof.get("outputs_zero_confirmed") is not True):
                    _refuse("An accepted AF repeat is missing live outputs-off proof.")
                ramp = decoded(AdwinRampResult, reading.get("adwin"))
                if (ramp.ramp_peak_v, ramp.monitor_peak_v) != (repeat.ramp_peak_v, repeat.monitor_peak_v):
                    _refuse("AF repeat readings do not match their ramp evidence.")
                try:
                    validate_sample(repeat.baseline, info, meter_range, baseline=True)
                    status = classify_peak(plan, point, info, qualification, meter_range,
                                           repeat.baseline, repeat.peak, ramp, ceiling)
                except ValueError as exc:
                    raise CalibrationRegistryError(f"Ineligible AF repeat: {exc}") from exc
                if status != AttemptStatus.ACCEPTED:
                    _refuse("AF point includes a rejected or out-of-range repeat.")
                repeats.append(repeat)
            matched = points[point.pair_index - 1] if point.pair_index else None
            if committed != reduce_point(plan, point, meter_range, repeats, matched):
                _refuse("AF point statistics differ from the qualified repeat evidence.")
            if point.sweep == Sweep.UP:
                drive_curve.append([mean(repeat.ramp_peak_v for repeat in repeats),
                                    committed.monitor_mean_v, committed.field_mean_mT])
    return drive_curve


def validate_artifact(payload, source):
    if (payload.get("schema") != CURVE_SCHEMA or payload.get("procedure_id") not in CURVE_IDS
            or payload.get("mode") != "LIVE" or payload.get("simulated") is not False
            or payload.get("state") != "COMPLETE" or payload.get("status") not in {"PASS", "WARN"}
            or payload.get("passed") is not True or payload.get("safe_state_confirmed") is not True
            or payload.get("evidence_path") != "evidence.jsonl"):
        _refuse("AF approval requires a complete, passed live AF curve with verified safe-state evidence.")
    journal = Journal(source.parent.parent, payload.get("run_id"))
    if source.parent.resolve() != journal.folder.resolve():
        _refuse("AF evidence directory identity does not match its run.")
    manifest, plan = journal.manifest()
    journal.load()
    points = replay_points(journal, plan)
    if (file_digest(journal.manifest_path) != payload.get("manifest_sha256")
            or file_digest(journal.path) != payload.get("journal_sha256")
            or len(points) != len(plan.points)):
        _refuse("AF artifact evidence is incomplete or differs from the recorded hashes.")
    if not journal.rows or journal.rows[-1]["kind"] != "session_finished":
        _refuse("AF artifact is missing terminal station proof.")
    final = journal.rows[-1]["payload"]
    mount = manifest["mount_confirmation"]
    if (plan.mode != Mode.LIVE or plan.request.procedure_id.verifies or not mount.get("probe_id")
            or not all(mount.get(key) is True for key in ("probe_mounted_aligned", "cooling_active", "work_area_clear"))
            or not plan.operator or final.get("state") != "COMPLETE"
            or final.get("safe_state_confirmed") is not True or final.get("error") or final.get("cleanup_errors")
            or final.get("simulated") is not False
            or not str(final.get("safety_record_id", "")).startswith("station-")):
        _refuse("AF artifact is missing live mount confirmation or verified native cleanup.")
    for attempt in journal.attempts():
        if attempt.status.value == "ACCEPTED" and (not attempt.outputs_off_verified or attempt.peak is None):
            _refuse("AF artifact includes accepted repeats without safe acquisition evidence.")
    try:
        drive_curve = _validate_committed_points(journal, plan, manifest, points)
    except (ValueError, KeyError, TypeError, IndexError) as exc:
        raise CalibrationRegistryError(f"Invalid AF point evidence: {exc}") from exc
    meter = decoded(MeterInfo, final.get("meter"))
    if meter.backend.strip().casefold() == "simulation":
        _refuse("AF approval requires a live meter profile.")
    report = run_report(journal, plan, state=RunState.COMPLETE, meter=meter,
                        safe=True, error="", completed=journal.rows[-1]["utc"])
    if canonical_json(payload) != canonical_json(artifact_payload(report, journal)):
        _refuse("AF artifact does not match the journal's recomputed result and quality.")
    proposal = payload.get("proposal")
    if not isinstance(proposal, dict) or proposal.get("coil") != plan.coil:
        _refuse("AF artifact has no eligible proposal for this coil.")
    knots = proposal["knots"]
    if (len(knots) < 3 or any(len(k) != 2 or not all(finite(v) and v > 0 for v in k) for k in knots)
            or any(b[0] <= a[0] or b[1] <= a[1] for a, b in zip(knots, knots[1:]))
            or proposal["min_mT"] != knots[0][1]
            or not proposal["min_mT"] < proposal["max_mT"] <= min(plan.field_limit_mT, knots[-1][1])):
        _refuse("AF proposal knots and limits must be finite, positive and increasing.")
    return manifest, plan, drive_curve


def validate_approval(payload, source, *, activate, acknowledge_warn, notes):
    if activate:
        _refuse("AF records require a persisted apply intent before activation.")
    validate_artifact(payload, source)
    if payload["status"] == Quality.WARN and (acknowledge_warn is not True or not notes.strip()):
        _refuse("WARN approval requires explicit acknowledgement and a reason.")


def load_config(path):
    """Read the saved config strictly for apply, including the first-run default."""
    try:
        return AppConfig._from_dict(read_object(path))
    except FileNotFoundError:
        return AppConfig()
    except (TypeError, AttributeError, ValueError) as exc:
        raise CalibrationRegistryError(f"Invalid persisted RAPID settings: {exc}") from exc


def applied_matches(config, record, proposal):
    name = Coil(proposal["coil"]).value.lower()
    af = config.af_demag
    return (getattr(af, f"{name}_calibration_record_id") == record.record_id
            and getattr(af, f"{name}_calibrated") is True
            and getattr(af, f"{name}_calibration") == proposal["knots"]
            and getattr(af, f"{name}_min_mT") == proposal["min_mT"]
            and getattr(af, f"{name}_max_mT") == proposal["max_mT"])


def read_snapshot(registry, record):
    path = registry.root / record.artifact_path
    if file_digest(path) != record.artifact_sha256:
        _refuse("The AF approval snapshot failed its integrity check.")
    return read_object(path)


def validate_activation(registry, record, *, config_path, operator, reason, now):
    root = registry.root.parent / "autocal"
    try:
        intent = read_object(root / "apply-intent.json")
    except FileNotFoundError as exc:
        raise CalibrationRegistryError("AF activation requires a persisted apply intent.") from exc
    payload = read_snapshot(registry, record)
    _, plan, drive_curve = validate_artifact(payload, Path(record.source_artifact_path))
    disk = load_config(config_path)
    if (intent.get("schema") != INTENT_SCHEMA or intent.get("record_id") != record.record_id
            or intent.get("procedure_id") != record.procedure_id or intent.get("coil") != plan.coil
            or intent.get("operator") != operator or intent.get("reason") != reason
            or not matches_config_digest(disk, intent.get("new_config_sha256"))
            or not applied_matches(disk, record, payload["proposal"])
            or getattr(disk.af_demag, f"{plan.coil.value.lower()}_drive_calibration") != drive_curve
            or registry.state_for(record.record_id, now=now).status not in {"inactive", "active"}):
        _refuse("AF activation requires matching saved settings, intent and eligible registry record.")


class AfRegistry:
    def __init__(self, registry, config_path, root, *, clock):
        self.registry, self.config_path, self.root, self.clock = registry, config_path, root, clock
        self.intent_path = root / "apply-intent.json"
        self.lock = registry.af_operation_lease

    def now(self):
        return datetime.fromisoformat(self.clock.utc_now())

    def active_source(self, config, coil, record_id, knots, low, high):
        try:
            record = self.registry.get(record_id)
            if not self.registry.state_for(record_id, now=self.now()).active:
                return None
            payload = read_snapshot(self.registry, record)
            _, plan, _ = validate_artifact(payload, Path(record.source_artifact_path))
            if plan.coil != coil or not applied_matches(config, record, payload["proposal"]):
                return None
            return f"Registry {record_id}"
        except (OSError, CalibrationRegistryError, ValueError):
            return None

    def predict(self, plan, point):
        if plan.active is None or plan.active.registry_id is None:
            return None
        record = self.registry.get(plan.active.registry_id)
        payload = read_snapshot(self.registry, record)
        source = Path(record.source_artifact_path)
        _, original, _ = validate_artifact(payload, source)
        if plan.station_sha256 != original.station_sha256:
            return None
        journal = Journal(source.parent.parent, payload["run_id"])
        journal.load()
        up = [result for result in replay_points(journal, original) if result.sweep == Sweep.UP]
        for lower, upper in zip(up, up[1:]):
            # Extend the last measured segment for the pre-fire limit check.
            # Legacy monitor-to-field knots carry no fixed-drive observations.
            if (lower.target_drive_v <= point.target_drive_v and
                    (point.target_drive_v <= upper.target_drive_v or upper == up[-1])):
                fraction = ((point.target_drive_v - lower.target_drive_v)
                            / (upper.target_drive_v - lower.target_drive_v))
                return lower.field_mean_mT + fraction * (upper.field_mean_mT - lower.field_mean_mT)
        return None

    def applied_reason(self, config, coil=None):
        for selected_coil in (coil,) if coil is not None else Coil:
            name = selected_coil.value.lower()
            record_id = getattr(config.af_demag, f"{name}_calibration_record_id")
            if record_id is not None and self.active_source(config, selected_coil, record_id, None, None, None) is None:
                return f"The applied {name} AF record is ineligible. Apply an eligible replacement and restart RAPID."
        return ""

    def views(self, coil, config, identity):
        procedure = next(p for p in ProcedureId if p.coil == coil and not p.verifies)
        records = [r for r in self.registry.records() if r.procedure_id == procedure]
        records.sort(key=lambda record: record.record_id)
        records.sort(key=lambda record: record.approved_at_iso, reverse=True)
        ever_active = {event.record_id for event in self.registry.events() if event.event_type == "activated"}
        applied = getattr(config.af_demag, f"{coil.value.lower()}_calibration_record_id")
        active, awaiting, prior, index = None, [], [], []
        for record in records:
            payload = read_snapshot(self.registry, record)
            state = self.registry.state_for(record.record_id, now=self.now())
            _, plan, _ = validate_artifact(payload, Path(record.source_artifact_path))
            index.append((payload["run_id"], record.record_id))
            if plan.coil != coil:
                _refuse("AF registry record coil does not match its procedure.")
            view = RecordView(record.record_id, payload["run_id"], record.approved_at_iso,
                              record.expires_at_iso or None, Quality(payload["status"]), state.status != "invalidated")
            if state.active and applied == record.record_id and applied_matches(config, record, payload["proposal"]):
                active = view
            elif state.status == "inactive":
                former = record.record_id in ever_active
                if self.compatible(config, identity, plan, payload["proposal"], rollback=former):
                    (prior if former else awaiting).append(view)
        return CoilRecords(coil, tuple(awaiting), active, tuple(prior), tuple(index))

    def approve(self, report, operator, notes, acknowledge_warn, valid_days):
        if report.artifact_path is None:
            _refuse("This AF run has no terminal approval artifact.")
        if valid_days is not None and (type(valid_days) is not int or valid_days <= 0):
            raise ValueError("Validity must be a positive integer or null.")
        if report.quality == Quality.WARN:
            if not notes.strip():
                raise ValueError("A WARN approval reason is required.")
            if acknowledge_warn is not True:
                _refuse("WARN approval must be acknowledged explicitly.")
        payload = read_object(report.artifact_path)
        validate_approval(payload, report.artifact_path, activate=False, acknowledge_warn=acknowledge_warn, notes=notes)
        expected = file_digest(report.artifact_path)
        for record in self.registry.records():
            if (record.artifact_sha256 == expected and record.procedure_id == report.plan.request.procedure_id
                    and record.approved_by == operator and record.notes == notes.strip()
                    and self.registry.state_for(record.record_id, now=self.now()).status in {"inactive", "active"}):
                valid_for = (datetime.fromisoformat(record.expires_at_iso) - datetime.fromisoformat(record.approved_at_iso)
                             if record.expires_at_iso else None)
                if valid_for == (None if valid_days is None else timedelta(days=valid_days)):
                    return record
        return self.registry.approve(report.artifact_path, approved_by=operator, activate=False,
                                     acknowledge_warn=acknowledge_warn, valid_days=valid_days,
                                     notes=notes, now=self.now())

    @staticmethod
    def compatible(config, identity, plan, proposal, *, rollback):
        cap = config.af_demag.hardware_field_cap(plan.coil.value.lower())
        return (cap > 0 and proposal["max_mT"] <= cap and all(point[1] <= cap for point in proposal["knots"])
                and digest(station_profile(config, plan.request, cap, identity)) == plan.station_sha256
                and (rollback or digest(effective_config(config, plan.coil, cap)) == proposal["base_config_sha256"]))

    def prepare_apply(self, record_id, *, config, identity, operator, reason, rollback):
        if not reason.strip():
            raise ValueError("An apply reason is required.")
        if self.intent_path.exists():
            _refuse("An AF apply intent already awaits reconciliation.")
        record = self.registry.get(record_id)
        if record.procedure_id not in CURVE_IDS or self.registry.state_for(record_id, now=self.now()).status != "inactive":
            _refuse("Select an eligible inactive AF curve record.")
        previously_applied = any(event.record_id == record_id and event.event_type == "activated"
                                 for event in self.registry.events())
        if rollback != previously_applied:
            _refuse("The selected record does not match the requested apply or rollback action.")
        payload = read_snapshot(self.registry, record)
        _, plan, drive_curve = validate_artifact(payload, Path(record.source_artifact_path))
        saved = load_config(self.config_path)
        current_hash = digest(asdict(saved))
        proposal = payload["proposal"]
        name = plan.coil.value.lower()
        cap = saved.af_demag.hardware_field_cap(name)
        current_cap = config.af_demag.hardware_field_cap(name)
        if (digest(effective_config(saved, plan.coil, cap)) != digest(effective_config(config, plan.coil, current_cap))
                or not self.compatible(saved, identity, plan, proposal, rollback=rollback)):
            _refuse("The approved curve no longer matches the station, hardware limits or settings.")
        af = saved.af_demag
        for field, value in (
            ("hardware_field_cap_mT", cap), ("calibration", proposal["knots"]), ("calibrated", True),
            ("min_mT", proposal["min_mT"]), ("max_mT", proposal["max_mT"]), ("calibration_record_id", record_id),
            ("drive_calibration", drive_curve),
        ):
            setattr(af, f"{name}_{field}", value)
        # Validate the measured drive/monitor/field transfer before any settings are staged.
        accepted_guard(asdict(af), name, getattr(af, f"{name}_frequency_hz"))
        write_object(self.intent_path, {
            "schema": INTENT_SCHEMA, "record_id": record_id, "procedure_id": record.procedure_id, "coil": plan.coil,
            "operator": operator, "reason": reason.strip(), "created_utc": self.clock.utc_now(),
            "old_config_sha256": current_hash, "new_config_sha256": digest(asdict(saved)),
        })
        return saved

    def reconcile(self, persisted_config):
        if not self.intent_path.exists():
            return "none"
        intent = read_object(self.intent_path)
        if intent.get("schema") != INTENT_SCHEMA:
            _refuse("The AF apply intent is invalid.")
        saved = load_config(self.config_path)
        actual = digest(asdict(saved))
        if actual != digest(asdict(persisted_config)):
            _refuse("AF apply reconciliation requires the current on-disk settings.")
        if matches_config_digest(saved, intent.get("old_config_sha256")):
            self.intent_path.unlink()
            return "cancelled"
        if not matches_config_digest(saved, intent.get("new_config_sha256")):
            _refuse("The saved RAPID settings match neither side of the AF apply intent.")
        record = self.registry.get(intent.get("record_id"))
        operator, reason = intent["operator"], intent["reason"]
        validate_activation(self.registry, record, config_path=self.config_path,
                            operator=operator, reason=reason, now=self.now())
        if not self.registry.state_for(record.record_id, now=self.now()).active:
            self.registry.activate(record.record_id, operator=operator, reason=reason, now=self.now(),
                                   af_config_path=self.config_path)
        if not self.registry.state_for(record.record_id, now=self.now()).active:
            _refuse("The saved AF selection could not be verified in the registry.")
        self.intent_path.unlink()
        return "activated"
