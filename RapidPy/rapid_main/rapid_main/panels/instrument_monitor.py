"""Instrument twin card, source cup and SQUID baseline controls."""

from datetime import datetime, timezone
from pathlib import Path
import time
from typing import Callable
from uuid import uuid4

from PySide6 import QtCore, QtGui, QtWidgets

from rapid_main.instrument_monitor import legacy_companion_motion
from rapid_main.panels.twin_page import InstrumentTwinPage, TwinCompactCard
from rapid_main.panels.twin_presenter import TwinPresenter
from rapid_main.twin.store import TwinReader
from rapidpy_common.sample_tray import (
    TRAY_CENTER_DROP_HOLE, TRAY_GRID_COLS, TRAY_GRID_ROWS, tray_logical_position,
)


class SourceCup(QtWidgets.QWidget):
    """A fixed top view of the specimen's original cup, independent of stage travel."""

    def __init__(self, parent):
        super().__init__(parent)
        self.setFixedSize(79, 81)
        self.setAccessibleName("Source cup")
        self._centers = {}
        for hole in range(1, TRAY_GRID_COLS * TRAY_GRID_ROWS + 1):
            x, y = tray_logical_position(hole)
            self._centers[hole] = QtCore.QPointF(7 + 6.1 * x, 21 + 6.2 * y)
        self._cups = QtGui.QPolygonF(list(self._centers.values()))
        self._state = None

    def show_state(self, cup, phase, station):
        xy = station.use_xy_table is not False
        drop = station.hole_slot or TRAY_CENTER_DROP_HOLE
        state = (cup, phase if cup else "", xy, drop, station.controller.get("slot_max"))
        if state != self._state:
            self._state = state
            if cup:
                number, specimen = cup
                description = f"Cup {number} · {specimen} · {phase.replace('_', ' ').capitalize()}"
            else:
                description = "No active queue cup"
            self.setAccessibleDescription(description)
            self.setToolTip(description)
            self.update()

    def paintEvent(self, event):
        if self._state is None:
            return
        cup, _, xy, drop, chain_slots = self._state
        number = cup[0] if cup else None
        p = QtGui.QPainter(self)
        p.setRenderHint(QtGui.QPainter.RenderHint.Antialiasing)
        color = QtGui.QColor
        p.setPen(color("#496578"))
        p.setBrush(color("#1f374a"))
        p.drawRoundedRect(0, 0, 77, 79, 5, 5)
        font = p.font()
        font.setPixelSize(11)
        font.setBold(True)
        p.setFont(font)
        p.setPen(color("#ffe2a2" if cup else "#abc2d3"))
        p.drawText(QtCore.QRect(0, 2, 78, 16), QtCore.Qt.AlignmentFlag.AlignCenter,
                   f"Cup {number}" if cup else "Cup —")
        selected = None
        if xy:
            cup_pen = QtGui.QPen(color("#90aabc"), 2.8)
            cup_pen.setCapStyle(QtCore.Qt.PenCapStyle.RoundCap)
            p.setPen(cup_pen)
            p.drawPoints(self._cups)
            if drop in self._centers:
                p.setPen(color("#6d899b"))
                p.setBrush(color("#152935"))
                p.drawEllipse(self._centers[drop], 2.2, 2.2)
            selected = self._centers.get(number)
        else:
            p.setPen(color("#718d9f"))
            p.drawLine(11, 47, 67, 47)
            p.setBrush(color("#293f50"))
            for x in (11, 25, 39, 53, 67):
                p.drawEllipse(QtCore.QPointF(x, 47), 4, 4)
            if number is not None:
                selected = QtCore.QPointF(39, 47)
                if chain_slots and 1 <= number <= chain_slots:
                    font.setPixelSize(9)
                    font.setBold(False)
                    p.setFont(font)
                    p.setPen(color("#abc2d3"))
                    for x, neighbor in ((25, number - 2), (53, number)):
                        p.drawText(QtCore.QRect(x - 14, 54, 28, 13), QtCore.Qt.AlignmentFlag.AlignCenter,
                                   str(int(neighbor % chain_slots + 1)))
        if selected is not None:
            p.setPen(color("#fff0c8"))
            p.setBrush(color("#ffc56d"))
            p.drawEllipse(selected, 2.4, 2.4)


class InstrumentMonitorPanel(QtWidgets.QFrame):
    def __init__(
        self,
        monitor,
        config,
        workflow,
        source_cup,
        parent=None,
        *,
        twin_reader: TwinReader | None = None,
        now: Callable[[], float] = time.monotonic,
    ):
        super().__init__(parent)
        self._monitor, self._config, self._workflow = monitor, config, workflow
        self._source_cup = source_cup
        self._now = now
        self._last = None
        self._log = None
        self._last_log = None
        self._twin_page: InstrumentTwinPage | None = None
        self._presenter = TwinPresenter(twin_reader, now=now, parent=self)

        outer = QtWidgets.QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        # Shared baseline & idle-SQUID controls.
        self.idle_watch = QtWidgets.QCheckBox("Watch idle SQUID")
        self.idle_watch.setAccessibleName("Watch idle SQUID")
        self.idle_watch.setMinimumHeight(28)
        self.idle_watch.setToolTip("Take occasional, exclusive SQUID readings while no instrument workflow owns the port.")
        self.idle_watch.toggled.connect(self._on_baseline_control_changed)

        self._record = QtWidgets.QPushButton("Record baseline")
        self._record.setAccessibleName("Record baseline")
        self._record.setMinimumHeight(28)
        self._record.setToolTip("Record incoming SQUID samples to a CSV without changing the measurement baseline.")
        self._record.clicked.connect(self._toggle_recording)

        self._values = QtWidgets.QLabel()
        self._values.setAccessibleName("SQUID X Y Z readings in DVM volts and magnetic moment in emu")
        self._values.setTextInteractionFlags(QtCore.Qt.TextInteractionFlag.TextSelectableByMouse)
        self._values.setWordWrap(True)

        self._status = QtWidgets.QLabel()
        self._status.setTextFormat(QtCore.Qt.TextFormat.PlainText)
        self._status.setSizePolicy(QtWidgets.QSizePolicy.Policy.Ignored, QtWidgets.QSizePolicy.Policy.Preferred)
        self._status.setWordWrap(True)
        self._status.setStyleSheet("font-size: 10px;")

        self._twin_card = TwinCompactCard(self._presenter, parent=self)
        self._twin_card.open_full_requested.connect(self.open_twin_page)
        self._card_source_cup = SourceCup(self._twin_card)
        self._twin_card.baseline_host.addWidget(self._card_source_cup)
        self._twin_card.baseline_host.addWidget(self.idle_watch)
        self._twin_card.baseline_host.addWidget(self._record)
        self._twin_card.baseline_host.addWidget(self._status, 1)
        outer.addWidget(self._twin_card)
        outer.addWidget(self._values)
        self._values.setVisible(twin_reader is None)
        self._presenter.unavailable_changed.connect(
            lambda unavailable, _: self._values.setVisible(unavailable or twin_reader is None))
        self._settings_pending = QtWidgets.QLabel("Settings pending restart")
        self._settings_pending.hide()
        outer.addWidget(self._settings_pending)

        self._presenter.baseline_refresh_requested.connect(self._refresh_monitor_and_baseline)
        self._presenter.register_surface(self)
        self.refresh()

    @property
    def presenter(self) -> TwinPresenter:
        return self._presenter

    @property
    def twin_card(self) -> TwinCompactCard:
        return self._twin_card

    @property
    def twin_page(self) -> InstrumentTwinPage | None:
        return self._twin_page

    @property
    def source_cup_widget(self) -> SourceCup:
        return self._card_source_cup

    def open_twin_page(self) -> InstrumentTwinPage:
        """Open or raise the single nonmodal InstrumentTwinPage sharing this panel's presenter."""
        if self._twin_page is None:
            self._twin_page = InstrumentTwinPage(
                self._presenter,
                parent=self.window(),
                on_toggle_idle_watch=self.idle_watch.setChecked,
                on_toggle_baseline=self.set_baseline_recording,
                baseline_state_provider=self._baseline_page_state,
            )
            self._twin_page.destroyed.connect(self._on_twin_page_destroyed)
        self._twin_page.sync_baseline_controls()
        self._twin_page.show()
        self._twin_page.raise_()
        self._twin_page.activateWindow()
        return self._twin_page

    def close_twin_page(self) -> None:
        if self._twin_page is not None:
            self._twin_page.close()

    def _on_twin_page_destroyed(self, _obj=None) -> None:
        self._twin_page = None

    def _baseline_page_state(self) -> tuple[bool, dict, str]:
        return self.idle_watch.isChecked(), self.baseline_status(), self._status.text()

    def _on_baseline_control_changed(self, _checked: bool = False) -> None:
        if self._twin_page is not None:
            self._twin_page.sync_baseline_controls()

    def refresh(self):
        self._presenter.refresh(force=False)

    def set_settings_pending(self, pending: bool) -> None:
        self._settings_pending.setVisible(pending)

    def _refresh_monitor_and_baseline(self):
        cfg = self._config()
        phase, _ = self._workflow()
        reading, _ = self._monitor.snapshot()
        self._card_source_cup.show_state(self._source_cup(), phase, cfg.motor_station)
        stale = reading is not None and self._now() - reading[0] > 3
        state = (reading, stale)
        if state != self._last:
            self._last = state
            if reading:
                _, sample = reading
                self._values.setText(f"DVM V   {self._format(sample.volts)}\nMoment emu   {self._format(sample.moment_emu)}")
                self._values.setToolTip(f"{sample.timestamp} · {sample.source}\nInstrument-axis moment before holder and background correction.")
            else:
                self._values.setText("DVM V   X —   Y —   Z —\nMoment emu   X —   Y —   Z —")
        if self._log is not None:
            if self._log.thread.is_alive():
                self._status.setText(self._log.error or f"Recording · {self._log.count} samples")
                if self._twin_page is not None:
                    self._twin_page.sync_baseline_controls()
                return
            log, self._log = self._log, None
            self._last_log = log
            self._record.setEnabled(True)
            self._record.setText("Record baseline")
            result = log.error or f"Saved {log.count} samples · {log.path.name}"
            self._status.setText(result)
            self._status.setToolTip(str(log.path))
            if self._twin_page is not None:
                self._twin_page.sync_baseline_controls()
            return
        if self._status.toolTip():
            if self._twin_page is not None:
                self._twin_page.sync_baseline_controls()
            return
        if self._monitor.idle_error and (not reading or stale):
            self._status.setText(self._monitor.idle_error)
        elif reading:
            sample = reading[1]
            self._status.setText(("Last reading · " if stale else "") +
                                 ("Simulated · " if sample.simulated else "") + sample.source)
        else:
            self._status.setText("Waiting for SQUID readings")
        if self._twin_page is not None:
            self._twin_page.sync_baseline_controls()

    @staticmethod
    def _format(values):
        return "   ".join(f"{axis}\u00a0{value:+.4g}" for axis, value in zip("XYZ", values)) if values else "X —   Y —   Z —"

    def _toggle_recording(self):
        self.set_baseline_recording(self._log is None)

    def baseline_status(self):
        log = self._log or self._last_log
        if log is None:
            return {"state": "idle", "samples": 0}
        if log.error:
            state = "error"
        elif log.thread.is_alive():
            state = "stopping" if log.stopping else "recording"
        else:
            state = "saved"
        return {"state": state, "samples": log.count}

    def companion_motion(self, positions):
        return legacy_companion_motion(self._config(), positions)

    def baseline_action(self):
        if self._log is None:
            return "start_baseline" if self._config().general.data_dir.strip() else None
        if self._log.thread.is_alive() and not self._log.stopping:
            return "stop_baseline"
        return None

    def set_baseline_recording(self, enabled):
        cfg = self._config().general
        if not enabled:
            if self.baseline_action() != "stop_baseline":
                return False
            self._log.stop()
            self._record.setEnabled(False)
            if self._twin_page is not None:
                self._twin_page.sync_baseline_controls()
            return True
        if self.baseline_action() != "start_baseline":
            if not cfg.data_dir.strip():
                self._status.setText("Set a data folder in Settings before recording.")
            if self._twin_page is not None:
                self._twin_page.sync_baseline_controls()
            return False
        directory = Path(cfg.data_dir) / "SQUID baseline"
        if cfg.nocomm:
            directory /= "SIMULATED"
        timestamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
        self._log = self._monitor.record(directory / f"baseline-{timestamp}-{uuid4().hex[:8]}.csv")
        if not cfg.nocomm:
            self.idle_watch.setChecked(True)
        self._status.setToolTip("")
        self._record.setText("Stop baseline")
        if self._twin_page is not None:
            self._twin_page.sync_baseline_controls()
        return True

    def stop_recording(self):
        if self._log is not None:
            self._log.stop()
            return self._log.thread.is_alive()
        return False
