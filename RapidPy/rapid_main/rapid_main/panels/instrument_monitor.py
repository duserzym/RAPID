"""Compact raster schematic and always-visible SQUID readout."""

from datetime import datetime, timezone
import math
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

    def __init__(self, parent, *, standalone: bool = False):
        super().__init__(parent)
        self._standalone = standalone
        if standalone:
            self.setFixedSize(79, 81)
        else:
            self.setGeometry(207, 24, 79, 81)
        self.setAccessibleName("Source cup")
        self._centers = {}
        for hole in range(1, TRAY_GRID_COLS * TRAY_GRID_ROWS + 1):
            x, y = tray_logical_position(hole)
            self._centers[hole] = QtCore.QPointF(7 + 6.1 * x, 21 + 6.2 * y)
        self._cups = QtGui.QPolygonF(list(self._centers.values()))
        self._state = None
        self._frame = 10
        self._pulse = QtCore.QElapsedTimer()

    def show_state(self, cup, phase, station):
        xy = station.use_xy_table is not False
        drop = station.hole_slot or TRAY_CENTER_DROP_HOLE
        state = (cup, phase if cup else "", xy, drop, station.controller.get("slot_max"))
        if state != self._state:
            previous = self._state
            self._state = state
            if cup and (previous is None or previous[0] != cup
                        or phase == "measuring" and previous[1] != phase):
                self._pulse.start()
            if cup:
                number, specimen = cup
                description = f"Cup {number} · {specimen} · {phase.replace('_', ' ').capitalize()}"
            else:
                self._pulse.invalidate()
                description = "No active queue cup"
            self.setAccessibleDescription(description)
            self.setToolTip(description)
            self.update()
        frame = min(10, self._pulse.elapsed() // 75) if self._pulse.isValid() else 10
        if frame != self._frame:
            self._frame = frame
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
            if self._frame < 10:
                halo = color("#ffd084")
                halo.setAlpha(180 - 15 * self._frame)
                p.setPen(halo)
                p.setBrush(QtCore.Qt.BrushStyle.NoBrush)
                radius = 3.3 + .38 * self._frame
                p.drawEllipse(selected, radius, radius)


class InstrumentSchematic(QtWidgets.QWidget):
    _TRAY, _SUSCEPTIBILITY, _AF, _SQUID, _FLOOR = 46, 64, 80, 98, 106

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFixedSize(294, 112)
        self.setAccessibleName("Instrument schematic")
        self.setToolTip("Instrument cutaway · XY sample tray, rotating sample rod, susceptibility coil, "
                        "AF coils and three-axis SQUID. The gold marker is the specimen. Vertical distances are schematic.")
        self.source_cup = SourceCup(self)
        self._layout = None
        self._preview = None
        self._animation = (time.monotonic(), self._TRAY, self._TRAY)
        self._xy_positions = None
        self._xy_bounds = None
        # The ten rows of cups and the center clearance hole on the Berkeley XY tray.
        self._cups = QtGui.QPolygonF([QtCore.QPointF(39 + col * 6 + row * 1.12, 39.5 + row * 1.45)
                                    for row in range(10) for col in range(10) if (row, col) != (4, 5)])

    @classmethod
    def motion_levels(cls, cfg):
        return ((0, 38), (cfg.motion.sample_bottom, cls._TRAY),
                (cfg.susceptibility.coil_position, cls._SUSCEPTIBILITY),
                (cfg.af_demag.coil_position, cls._AF),
                (cfg.motion.measurement_position(), cls._SQUID),
                (cfg.motor_station.lift_floor_counts, cls._FLOOR))

    def tray_bounds(self, station):
        if self._xy_positions is not station.xy_positions:
            self._xy_positions = station.xy_positions
            points = [pair for pair in self._xy_positions.values() if len(pair) == 2]
            self._xy_bounds = tuple((min(axis), max(axis)) for axis in zip(*points)) if points else None
        return self._xy_bounds

    @staticmethod
    def tray_fraction(positions, bounds):
        changer = [positions.get(axis) for axis in ("ChangerX", "ChangerY")]
        if bounds and None not in changer:
            return tuple(max(-1., min(1., 2 * (count - lo) / (hi - lo) - 1)) if lo != hi else 0.
                         for count, (lo, hi) in zip(changer, bounds))
        return None

    def show_state(self, state, label, positions, cfg):
        station = cfg.motor_station
        levels = self.motion_levels(cfg)
        rotation = station.controller.get("turning_motor_full_rotation")
        layout = (state, label, positions, levels, rotation, cfg.general.nocomm,
                  station.use_xy_table is not False, self.tray_bounds(station))
        is_af = state == "treating" and label.upper().startswith(("AF", "ARM", "ATAF", "UAF", "RR"))
        preview = None
        if cfg.general.nocomm:
            now = time.monotonic()
            started, start, target = self._animation
            y = self._preview[0] if self._preview else self._TRAY
            if self._layout is None or not self._layout[5] or self._layout[:2] != layout[:2]:
                target = {"idle": self._TRAY, "loading": self._TRAY, "treating": self._AF if is_af else y,
                          "positioning": 88, "measuring": self._SQUID, "returning": self._TRAY}.get(state, y)
                started, start = now, y
                self._animation = (started, start, target)
            progress = min(1., (now - started) / .45)
            y = round(start + (target - start) * progress * progress * (3 - 2 * progress), 1)
            turn = 90 * min(4, max(0, (now - started - .45) / .26)) if state == "measuring" else 0.
            travel = round(6 * (1 - progress), 1) if state == "loading" else 0.
            preview = (y, round(turn % 360), travel)
        if layout != self._layout:
            self._layout = layout
            mode = "Simulation" if cfg.general.nocomm else "Instrument"
            counts = ", ".join(f"{key} {value}" for key, value in positions.items())
            self.setAccessibleDescription(f"{mode}. {state}. {label}. {counts}")
            self.update()
        elif preview != self._preview:
            self.update()
        self._preview = preview

    @staticmethod
    def _height(lift, levels):
        # Ignore absent or out-of-order landmarks from partial station profiles.
        if lift is None:
            return None
        counts, height = levels[0]
        for lower, next_height in levels[1:]:
            if lower is None or lower >= counts:
                continue
            if lift >= lower:
                return height + (next_height - height) * max(0., (counts - lift) / (counts - lower))
            counts, height = lower, next_height
        return height if counts else None

    def paintEvent(self, event):
        del event
        if self._layout is None:
            return
        phase, label, positions, levels, rotation, simulated, xy, bounds = self._layout
        lift, turn = positions.get("UpDown"), positions.get("Turning")
        sample_y = self._height(lift, levels)
        angle = (turn / -rotation * 360) % 360 if turn is not None and rotation else None
        tray = self.tray_fraction(positions, bounds)
        dx, dy = 0., 0.
        if tray is not None:
            x, y = tray
            dx, dy = x * 9 + y * 3, y * 2.5
        if self._preview:
            preview_y, preview_angle, travel = self._preview
            sample_y = preview_y if sample_y is None else sample_y
            angle = preview_angle if angle is None else angle
            if tray is None:
                dx = travel

        p = QtGui.QPainter(self)
        p.setRenderHint(QtGui.QPainter.RenderHint.Antialiasing)
        color = QtGui.QColor
        light, muted = color("#eff6fd"), color("#a2b8c9")
        p.setPen(color("#486478"))
        p.setBrush(color("#172a39"))
        p.drawRoundedRect(1, 1, 291, 109, 9, 9)
        font = p.font()
        font.setPixelSize(12)
        font.setBold(True)
        p.setFont(font)
        p.setPen(light)
        p.drawText(10, 17, f"{'Simulation' if simulated else 'Instrument'} · {phase.replace('_', ' ').capitalize()}")
        font.setBold(False)
        font.setPixelSize(11)
        p.setFont(font)
        if label and label != "—":
            step = p.fontMetrics().elidedText(label, QtCore.Qt.TextElideMode.ElideRight, 103)
            p.setPen(muted)
            p.drawText(282 - p.fontMetrics().horizontalAdvance(step), 17, step)

        # Cutaway bore, with windings outside the sample rod's travel path.
        p.save()
        p.translate(-16, 0)
        p.setPen(color("#627a8e"))
        p.setBrush(color("#20384a"))
        p.drawRoundedRect(60, 28, 15, 79, 4, 4)
        p.setPen(color("#496578"))
        p.setBrush(color("#314a5d"))
        p.drawRoundedRect(54, 90, 27, 16, 5, 5)

        # The tray can translate independently of the lift and rotary motor.
        p.save()
        p.translate(dx, dy)
        p.setPen(color("#8aa4b8"))
        p.setBrush(color("#3e6078"))
        if xy:
            corners = QtGui.QPolygonF([QtCore.QPointF(x, y) for x, y in ((34, 38), (97, 38), (109, 53), (44, 53))])
            p.drawPolygon(corners)
            p.setPen(QtGui.QPen(color("#b7cad4"), 1.1))
            p.drawPoints(self._cups)
            p.setPen(color("#223e50"))
            p.setBrush(color("#142632"))
            p.drawEllipse(QtCore.QPointF(73.5, 45.4), 2.5, 2.1)
        else:
            p.drawEllipse(36, 37, 64, 17)
            p.setPen(QtGui.QPen(color("#bacbd6"), 2.))
            for slot in range(12):
                theta = math.tau * slot / 12
                p.drawPoint(QtCore.QPointF(68 + 27 * math.cos(theta), 45.5 + 5 * math.sin(theta)))
        p.restore()

        is_af = phase == "treating" and label.upper().startswith(("AF", "ARM", "ATAF", "UAF", "RR"))
        near_susc = sample_y is not None and abs(sample_y - self._SUSCEPTIBILITY) <= 6
        susc = color("#d2e282" if phase == "measuring" and near_susc else "#8cab73")
        af = color("#ffc071" if is_af else "#b68863")
        squid = color("#76f2d0" if phase == "measuring" and not near_susc else "#80adaf")
        p.setPen(susc)
        p.setBrush(color("#334b40"))
        p.drawRoundedRect(51, 61, 10, 7, 2, 2)
        p.drawRoundedRect(74, 61, 10, 7, 2, 2)
        p.drawLine(54, 64, 60, 64)
        p.drawLine(75, 64, 81, 64)
        p.setPen(af)
        p.setBrush(color("#574332"))
        for x in (44, 75):
            p.drawRoundedRect(x, 75, 16, 10, 3, 3)
            for y in (77, 80, 83):
                p.drawLine(x + 3, y, x + 13, y)
        p.setPen(squid)
        p.setBrush(color("#264354"))
        p.drawEllipse(48, 94, 12, 8)
        p.drawEllipse(75, 94, 12, 8)
        p.drawEllipse(60, 100, 15, 6)

        if sample_y is not None:
            p.setPen(QtGui.QPen(color("#f4e1b3"), 2.))
            p.drawLine(QtCore.QPointF(67.5, 31), QtCore.QPointF(67.5, sample_y))
            p.setPen(color("#fff0cb"))
            p.setBrush(color("#e4b24f"))
            p.drawRoundedRect(QtCore.QRectF(64, sample_y - 3, 7, 6), 1.5, 1.5)
        p.setPen(color("#a4bcd0"))
        p.setBrush(color("#425c74"))
        p.drawRoundedRect(58, 23, 19, 14, 3, 3)
        p.setPen(light)
        p.setBrush(color("#223645"))
        p.drawEllipse(QtCore.QPointF(67.5, 30), 5, 5)
        if angle is not None:
            radians = math.radians(angle)
            p.drawLine(QtCore.QPointF(67.5, 30), QtCore.QPointF(67.5 + 4 * math.sin(radians), 30 - 4 * math.cos(radians)))
        p.restore()

        turn_label = f"Turn motor {angle:.0f}°" if angle is not None else "Turn motor"
        for y, name, ink in ((30, turn_label, light), (self._TRAY, "XY sample tray" if xy else "Sample carousel", light),
                             (self._SUSCEPTIBILITY, "Susceptibility coil", susc), (self._AF, "AF coils", af),
                             (self._SQUID, "SQUID X / Y / Z", squid)):
            p.setPen(ink)
            p.drawText(104, y + 4, name)
        font.setPixelSize(10)
        p.setFont(font)
        p.setPen(muted)
        lift_label = f"Lift {lift:,}" if lift is not None else "Lift —"
        p.drawText(145, 84, p.fontMetrics().elidedText(lift_label, QtCore.Qt.TextElideMode.ElideRight, 58))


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
        self._twin_reader = twin_reader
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

        # Legacy schematic remains reachable until step 6a deletes it; active when twin_reader is absent.
        self._legacy_container = QtWidgets.QWidget(self)
        legacy_layout = QtWidgets.QHBoxLayout(self._legacy_container)
        legacy_layout.setContentsMargins(8, 4, 8, 4)
        self._diagram = InstrumentSchematic(self._legacy_container)
        legacy_layout.addWidget(self._diagram)
        self._legacy_readout = QtWidgets.QVBoxLayout()
        self._legacy_readout.setSpacing(2)
        self._legacy_title = QtWidgets.QHBoxLayout()
        self._legacy_title.addWidget(QtWidgets.QLabel("SQUID"), 1)
        self._legacy_readout.addLayout(self._legacy_title)
        legacy_layout.addLayout(self._legacy_readout, 1)

        # Compact twin card with reparented SourceCup child, active when twin_reader is injected.
        self._twin_card = TwinCompactCard(self._presenter, parent=self)
        self._twin_card.open_full_requested.connect(self.open_twin_page)
        self._card_source_cup = SourceCup(self._twin_card, standalone=True)
        self._twin_card.baseline_host.addWidget(self._card_source_cup)

        if twin_reader is not None:
            self._twin_card.baseline_host.addWidget(self.idle_watch)
            self._twin_card.baseline_host.addWidget(self._record)
            self._twin_card.baseline_host.addWidget(self._status, 1)
            self._legacy_container.hide()
            outer.addWidget(self._twin_card)
        else:
            self._legacy_title.addWidget(self.idle_watch)
            self._legacy_title.addWidget(self._record)
            self._legacy_readout.addWidget(self._values)
            self._legacy_readout.addWidget(self._status)
            self._twin_card.hide()
            outer.addWidget(self._legacy_container)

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
        return self._card_source_cup if self._twin_reader is not None else self._diagram.source_cup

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
        self._refresh_monitor_and_baseline()

    def _refresh_monitor_and_baseline(self):
        if not self.isVisible() and self._last is not None:
            return
        cfg = self._config()
        phase, label = self._workflow()
        reading, positions = self._monitor.snapshot()
        if self._twin_reader is None:
            self._diagram.show_state(phase, label, positions, cfg)
            self._diagram.source_cup.show_state(self._source_cup(), phase, cfg.motor_station)
        else:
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
