"""Compact raster schematic and always-visible SQUID readout."""

from datetime import datetime, timezone
import math
from pathlib import Path
import time
from uuid import uuid4

from PySide6 import QtCore, QtGui, QtWidgets


class InstrumentSchematic(QtWidgets.QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFixedSize(244, 92)
        self.setAccessibleName("Instrument schematic")
        self._layout = ("idle", "", {}, None, None, False)

    def show_state(self, state, label, positions, lift_range, rotation, simulated):
        layout = (state, label, positions, lift_range, rotation, simulated)
        if layout != self._layout:
            self._layout = layout
            self.setAccessibleDescription(f"{state}. {label}. " + ", ".join(f"{key} {value}" for key, value in positions.items()))
            self.update()

    def paintEvent(self, event):
        del event
        phase, label, positions, lift_range, rotation, simulated = self._layout
        p = QtGui.QPainter(self)
        p.setRenderHint(QtGui.QPainter.RenderHint.Antialiasing)
        p.setPen(QtGui.QColor("#d0dbe5"))
        p.setBrush(QtGui.QColor("#243645"))
        p.drawRoundedRect(2, 2, 239, 87, 9, 9)
        p.drawText(11, 18, f"{'Simulation' if simulated else 'Instrument'} · {phase.replace('_', ' ').capitalize()}")
        p.setPen(QtGui.QColor("#91a9bb"))
        p.drawLine(35, 28, 35, 74)
        p.drawLine(11, 41, 60, 41)
        is_af = phase == "treating" and label.upper().startswith(("AF", "ARM", "ATAF", "UAF"))
        p.setBrush(QtGui.QColor("#dcaa62" if is_af else "#425868"))
        p.drawRoundedRect(20, 49, 30, 9, 3, 3)
        p.setBrush(QtGui.QColor("#55caad" if phase == "measuring" else "#425868"))
        p.drawRoundedRect(20, 64, 30, 9, 3, 3)
        lift = positions.get("UpDown")
        turn = positions.get("Turning")
        if lift is not None and lift_range and lift_range[0] != lift_range[1]:
            top, bottom = lift_range
            position = max(0, min(1, (lift - top) / (bottom - top)))
            p.setBrush(QtGui.QColor("#f5d079"))
            p.drawEllipse(QtCore.QPointF(35, 30 + 43 * position), 4, 4)
        elif simulated and phase in ("loading", "positioning", "treating", "measuring", "returning"):
            target = {"loading": 34, "positioning": 39, "treating": 53, "measuring": 69, "returning": 32}[phase]
            p.setBrush(QtGui.QColor("#f5d079"))
            p.drawEllipse(QtCore.QPointF(35, target), 4, 4)
        if turn is not None and rotation:
            angle = 2 * math.pi * turn / rotation
            p.drawEllipse(QtCore.QPointF(58, 71), 7, 7)
            p.drawLine(QtCore.QPointF(58, 71), QtCore.QPointF(58 + 6 * math.sin(angle), 71 - 6 * math.cos(angle)))
        p.setPen(QtGui.QColor("#d0dbe5"))
        p.drawText(73, 39, f"Lift {lift if lift is not None else '—'}")
        p.drawText(148, 39, f"Turn {turn if turn is not None else '—'}")
        changer = " / ".join(str(positions[name]) for name in ("ChangerX", "ChangerY") if name in positions)
        p.drawText(73, 57, f"Changer {changer or '—'}")
        p.drawText(73, 75, f"Step · {label[:22]}" if label and label != "—" else "AF coil / SQUID")


class InstrumentMonitorPanel(QtWidgets.QFrame):
    def __init__(self, monitor, config, workflow, parent=None):
        super().__init__(parent)
        self._monitor, self._config, self._workflow = monitor, config, workflow
        self._last = None
        self._log = None
        layout = QtWidgets.QHBoxLayout(self)
        layout.setContentsMargins(8, 4, 8, 4)
        self._diagram = InstrumentSchematic(self)
        layout.addWidget(self._diagram)
        readout = QtWidgets.QVBoxLayout()
        readout.setSpacing(2)
        title = QtWidgets.QHBoxLayout()
        title.addWidget(QtWidgets.QLabel("SQUID"), 1)
        self.idle_watch = QtWidgets.QCheckBox("Watch idle")
        self.idle_watch.setToolTip("Take occasional, exclusive SQUID readings while no instrument workflow owns the port.")
        title.addWidget(self.idle_watch)
        self._record = QtWidgets.QPushButton("Log baseline")
        self._record.setToolTip("Record incoming SQUID samples to a CSV without changing the measurement baseline.")
        self._record.clicked.connect(self._toggle_recording)
        title.addWidget(self._record)
        readout.addLayout(title)
        self._values = QtWidgets.QLabel()
        self._values.setAccessibleName("SQUID X Y Z readings in DVM volts and magnetic moment in emu")
        self._values.setTextInteractionFlags(QtCore.Qt.TextInteractionFlag.TextSelectableByMouse)
        readout.addWidget(self._values)
        self._status = QtWidgets.QLabel()
        self._status.setTextFormat(QtCore.Qt.TextFormat.PlainText)
        self._status.setSizePolicy(QtWidgets.QSizePolicy.Policy.Ignored, QtWidgets.QSizePolicy.Policy.Preferred)
        self._status.setWordWrap(True)
        self._status.setStyleSheet("font-size: 10px;")
        readout.addWidget(self._status)
        layout.addLayout(readout, 1)
        self._timer = QtCore.QTimer(self)
        self._timer.setInterval(100)
        self._timer.timeout.connect(self.refresh)
        self._timer.start()
        self.refresh()

    def refresh(self):
        if not self.isVisible() and self._last is not None:
            return
        cfg = self._config()
        phase, label = self._workflow()
        reading, positions = self._monitor.snapshot()
        lift = (0, cfg.motor_station.lift_floor_counts or cfg.motion.meas_pos)
        rotation = cfg.motor_station.controller.get("turning_motor_full_rotation")
        self._diagram.show_state(phase, label, positions, lift, rotation,
                                 cfg.general.nocomm)
        stale = reading is not None and time.monotonic() - reading[0] > 3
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
                return
            log, self._log = self._log, None
            self._record.setEnabled(True)
            self._record.setText("Log baseline")
            result = log.error or f"Saved {log.count} samples · {log.path.name}"
            self._status.setText(result)
            self._status.setToolTip(str(log.path))
            return
        if self._status.toolTip():
            return
        if self._monitor.idle_error and (not reading or stale):
            self._status.setText(self._monitor.idle_error)
        elif reading:
            sample = reading[1]
            self._status.setText(("Last reading · " if stale else "") +
                                 ("Simulated · " if sample.simulated else "") + sample.source)
        else:
            self._status.setText("Waiting for SQUID readings")

    @staticmethod
    def _format(values):
        return "   ".join(f"{axis} {value:+.4g}" for axis, value in zip("XYZ", values)) if values else "X —   Y —   Z —"

    def _toggle_recording(self):
        if self._log is not None:
            self._log.stop()
            self._record.setEnabled(False)
            return
        cfg = self._config().general
        if not cfg.data_dir.strip():
            self._status.setText("Set a data folder in Settings before recording.")
            return
        directory = Path(cfg.data_dir) / "SQUID baseline"
        if cfg.nocomm:
            directory /= "SIMULATED"
        timestamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
        self._log = self._monitor.record(directory / f"baseline-{timestamp}-{uuid4().hex[:8]}.csv")
        if not cfg.nocomm:
            self.idle_watch.setChecked(True)
        self._status.setToolTip("")
        self._record.setText("Stop logging")

    def stop_recording(self):
        if self._log is not None:
            self._log.stop()
            return self._log.thread.is_alive()
        return False
