"""Guard RAPID installation while instruments or helper processes are in use."""


def _running(process) -> bool:
    return process is not None and getattr(process, "poll", lambda: None)() is None


def track_external_process(window, process) -> None:
    """Track helpers launched through the common launcher, including lease-free tools."""
    running = [
        child for child in getattr(window, "_update_external_processes", ()) if _running(child)
    ]
    window._update_external_processes = [*running, process]


def install_in_progress(window) -> bool:
    state = getattr(getattr(window, "_updater", None), "state", None)
    return getattr(state, "status", None) == "installing"


def busy_reason(window) -> str | None:
    measurement = getattr(window, "_measurement", None)
    if getattr(measurement, "is_active", lambda: False)():
        return "Stop the active measurement before updating."
    if getattr(window, "_has_active_automation", lambda: False)():
        return "Wait for RAPID automation to finish before updating."
    calibration_reason = getattr(window, "_calibration_admission_reason", lambda: "")()
    if calibration_reason:
        return calibration_reason
    if getattr(window, "_owned_dialog_leases", {}):
        return "Close the open hardware dialog before updating."
    if (any(_running(child) for child in getattr(window, "_update_external_processes", ()))
            or any(_running(child) for child, _, _ in getattr(window, "_external_process_leases", {}).values())
            or _running(getattr(window, "_data_viewer_proc", None))):
        return "Close running RAPID helper tools before updating."
    backups = getattr(measurement, "_backups", None)
    if getattr(backups, "_active", None) is not None or getattr(backups, "_pending", ()):
        return "Wait for measurement backups to finish before updating."
    monitor = getattr(window, "_instrument_panel", None)
    if getattr(monitor, "baseline_status", dict)().get("state") in {"recording", "stopping"}:
        return "Wait for baseline logging to finish before updating."
    ownership = getattr(window, "_ownership", None)
    if ownership is not None:
        with ownership._lock:
            if ownership._owners:
                return "Release the devices currently in use before updating."
    sequence = getattr(window, "_sequence", None)
    if getattr(sequence, "has_unsaved_changes", lambda: False)():
        return "Save or discard the unsaved sequence before updating."
    return None
