"""Record real RAPID Companion protocol messages for the RAPID Mobile contract tests.

Drives the desktop ``CompanionBridge`` over a loopback WebSocket with a scripted
workflow and writes each server message verbatim, one JSON file per case, plus the
QR pairing link, so the iPhone/iPad app is tested against exactly what the desktop sends.

    .venv\\Scripts\\python.exe tools\\export_companion_fixtures.py <output-dir>
"""

from __future__ import annotations

import argparse
from dataclasses import replace
from itertools import count
import json
import sys
from pathlib import Path
from uuid import UUID

if sys.platform == "win32":
    import ctypes
    ctypes.windll.kernel32.SetErrorMode(0x8003)

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "RapidPy" / "rapid_main"))
sys.path.insert(0, str(ROOT / "RapidPy"))

from PySide6 import QtCore, QtNetwork, QtTest, QtWebSockets  # noqa: E402

from rapid_main.companion import PATH, CompanionBridge, pairing_link  # noqa: E402
from rapid_main.twin.companion_payload import encode_twin  # noqa: E402
from rapid_main.twin.model import Axis, Provenance, Source, Stamp, VacuumReading, ValueKind  # noqa: E402
from rapid_main.twin.physics import render_state  # noqa: E402
from rapid_main.twin.simulation import make_twin_view  # noqa: E402


class _Station:
    def __init__(self) -> None:
        self.phase = "measuring"
        self.mode = "hardware"
        self.telemetry = False
        self.logging = False
        self.twin = None

    def read(self):
        allowed = {"measuring": ["pause", "halt"], "paused": ["resume", "halt"]}
        state = {
            "station": "IRM RAPID",
            "mode": self.mode,
            "phase": self.phase,
            "sample": "BC-12A",
            "step": "Step 3 of 8",
            "treatment": "AF 20 mT",
            "elapsed": "00:01:23",
            "allowed_commands": allowed.get(self.phase, []),
            "diagnostics": [
                {"name": "SQUID", "state": "connected"},
                {"name": "Vacuum", "state": "connected"},
                {"name": "AF Demag", "state": "fault"},
                {"name": "DC Motors", "state": "disconnected"},
            ],
        }
        if self.telemetry:
            state["allowed_commands"] = [*state["allowed_commands"], "stop_baseline" if self.logging else "start_baseline"]
            state["source_cup"] = {"number": 12, "specimen": "BC-12A"}
            state["instrument"] = {
                "motion": {"lift_fraction": 0.88, "turn_degrees": 90., "tray_mode": "xy", "tray_xy": [0.2, -0.3],
                           "clearance_slot": 46},
                "squid": {"timestamp": "2026-11-30T12:00:00+00:00", "source": "measurement", "simulated": False,
                          "volts": [0.1, -0.2, 0.3], "moment_emu": [1e-6, -2e-6, 3e-6], "stale": False},
                "baseline": {"state": "recording" if self.logging else "idle", "samples": 0},
                "af_calibration": None,
            }
            if self.phase == "idle":
                state["source_cup"] = None
                state["allowed_commands"] = []
                state["instrument"]["af_calibration"] = {"coil": "transverse", "state": "review", "simulated": False,
                                                         "point": 3, "total": 3,
                                                         "points": [[0.1, 0.2, 2.], [0.2, 0.4, 4.], [0.3, 0.6, 6.]]}
            if self.twin is not None:
                state["instrument"]["twin"] = self.twin
        return 1, state

    def dispatch(self, action: str) -> None:
        if action in ("start_baseline", "stop_baseline"):
            self.logging = action == "start_baseline"
            return
        self.phase = {"pause": "paused", "resume": "measuring", "halt": "returning"}[action]


def _until(predicate, timeout_ms: int = 3000) -> None:
    deadline = QtCore.QDeadlineTimer(timeout_ms)
    while not predicate():
        if deadline.hasExpired():
            raise TimeoutError("RAPID Companion bridge did not respond")
        QtTest.QTest.qWait(10)


def record(output: Path) -> list[Path]:
    app = QtCore.QCoreApplication.instance() or QtCore.QCoreApplication([])
    station = _Station()
    bridge = CompanionBridge(station.read, station.dispatch, app)
    bridge.token = "rapid-companion-fixture-pairing"
    bridge.start(0)
    bridge._timer.stop()
    requests = count(1)

    def connect():
        peer = QtWebSockets.QWebSocket()
        frames: list[str] = []
        peer.textMessageReceived.connect(frames.append)
        peer.open(QtCore.QUrl(f"ws://127.0.0.1:{bridge.port}{PATH}"))
        _until(lambda: peer.state() == QtNetwork.QAbstractSocket.SocketState.ConnectedState)
        return peer, frames

    socket, raw = connect()

    def send(**fields) -> None:
        socket.sendTextMessage(json.dumps(dict(v=1, **fields)))

    def latest(kind: str) -> dict:
        return next(json.loads(text) for text in reversed(raw) if json.loads(text)["type"] == kind)

    cases: dict[str, str] = {}
    send(type="hello", token=bridge.token)
    _until(lambda: raw)
    cases["snapshot-read-only"] = raw[-1]

    bridge.control_enabled = True
    bridge.publish()
    _until(lambda: latest("snapshot")["snapshot"]["control_enabled"])
    cases["snapshot-control"] = next(t for t in reversed(raw) if '"control_enabled":true' in t)
    revision = latest("snapshot")["snapshot"]["revision"]

    def command(action: str, at: int) -> str:
        request = str(UUID(int=next(requests)))
        send(type="command", id=request, action=action, revision=at)
        _until(lambda: any(json.loads(t).get("id") == request for t in raw))
        return next(t for t in raw if json.loads(t).get("id") == request)

    cases["ack-accepted"] = command("pause", revision)
    cases["ack-stale-revision"] = command("halt", revision)

    station.telemetry = True
    station.phase = "measuring"
    bridge.publish()
    _until(lambda: "instrument" in latest("snapshot")["snapshot"])
    snapshot = latest("snapshot")["snapshot"]
    cases["snapshot-instrument"] = next(t for t in reversed(raw) if json.loads(t)["type"] == "snapshot")
    cases["ack-baseline"] = command("start_baseline", snapshot["revision"])
    station.phase = "idle"
    bridge.publish()
    _until(lambda: latest("snapshot")["snapshot"]["instrument"]["af_calibration"] is not None)
    cases["snapshot-calibration"] = next(t for t in reversed(raw) if json.loads(t)["type"] == "snapshot")

    def hello():
        socket.sendTextMessage(json.dumps(dict(v=1, type="hello", token=bridge.token)))
        _until(lambda: raw)
        return raw[-1]

    def publish():
        before = len(raw)
        bridge.publish()
        _until(lambda: len(raw) > before)
        return raw[-1]

    def project(view):
        payload = encode_twin(view)
        if payload is None:
            raise ValueError("Twin fixture could not be encoded")
        return payload

    live = make_twin_view("live")
    station.phase = "measuring"
    station.twin = project(live)
    socket.abort()
    socket, raw = connect()
    cases["snapshot-twin-initial"] = hello()
    tick = replace(live, axes=tuple(
        replace(axis, position=-20.5, age_s=.4) if axis.axis is Axis.LIFT else axis for axis in live.axes))
    station.twin = project(tick)
    station.twin["axes"][0]["future_axis_detail"] = {"example": True}
    cases["snapshot-twin-tick"] = publish()
    changed = replace(tick.snapshot.geometry, revision=2)
    station.twin = project(replace(tick, snapshot=replace(tick.snapshot, geometry=changed)))
    cases["snapshot-twin-geometry-change"] = publish()
    socket.abort()
    socket, raw = connect()
    cases["snapshot-twin-reconnect"] = hello()

    simulated = make_twin_view("simulated_stale")
    station.mode = "simulation"
    station.twin = project(replace(simulated, snapshot=replace(simulated.snapshot, epoch=2)))
    cases["snapshot-twin-simulated"] = publish()
    empty = make_twin_view("no_data")
    stamp = Stamp(3, Source.VACUUM, "fixture", 1, 9.75, Provenance.LIVE, ValueKind.OBSERVED)
    vacuum = VacuumReading(stamp, connected=True, pump_on=True, pressure_telemetry_available=False)
    station.mode = "hardware"
    station.twin = project(render_state(replace(empty.snapshot, epoch=3, vacuum=vacuum), now_s=10.))
    cases["snapshot-twin-no-data"] = publish()
    cases["ack-twin-command"] = command("stop_baseline", latest("snapshot")["snapshot"]["revision"])
    station.twin = dict(station.twin, schema=2)
    cases["snapshot-twin-unsupported"] = publish()

    link = pairing_link("rapid-station.example.org:8443", bridge.token)
    socket.abort()
    bridge.stop()
    output.mkdir(parents=True, exist_ok=True)
    written = []
    for name, text in cases.items():
        path = output / f"{name}.json"
        path.write_text(text + "\n", encoding="utf-8")
        written.append(path)
    path = output / "pairing-link.txt"
    path.write_text(link + "\n", encoding="utf-8")
    written.append(path)
    return written


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("output", type=Path, help="Directory for the recorded JSON messages")
    for path in record(parser.parse_args().output):
        print(path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
