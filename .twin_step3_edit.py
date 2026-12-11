from pathlib import Path
root = Path('RapidPy/rapid_main/rapid_main')
shared = Path('RapidPy/rapidpy_common')
def edit(path, changes):
    data = path.read_bytes()
    newline = b'\r\n' if b'\r\n' in data else b'\n'
    text = data.decode('utf-8').replace('\r\n', '\n')
    for old, new in changes:
        if old not in text:
            raise ValueError((path, old))
        text = text.replace(old, new, 1)
    path.write_bytes(text.replace('\n', newline.decode()).encode('utf-8'))
p = shared / 'hardware.py'
edit(p, [
('        trace: Callable[[str, str, str], None] | None = None,\n', '        trace: Callable[[str, str, str], None] | None = None,\n        twin_observer: Callable | None = None,\n'),
('        self._trace = trace\n', '        self._trace = trace\n        self._twin_observer = twin_observer\n'),
('    def _emit_trace(', '''    def set_twin_observer(self, observer: Callable | None) -> None:
        self._twin_observer = observer

    def _observe_twin(self, event, axis, *values) -> None:
        observer = self._twin_observer
        if observer is not None:
            try:
                observer(event, axis, *values)
            except Exception:
                pass

    def _emit_trace('''),
('        return MotorTelemetry(\n','        telemetry = MotorTelemetry(\n'),
('            actual_torque=torque_reading,\n        )\n','            actual_torque=torque_reading,\n        )\n        self._observe_twin("telemetry", axis, telemetry)\n        return telemetry\n'),
('        self._last_position[axis.motor_id] = pos\n        return pos\n','        self._last_position[axis.motor_id] = pos\n        self._observe_twin("position", axis, pos)\n        return pos\n'),
('        return self.query_ascii(f"{self._address(axis)}2")','        reply = self.query_ascii(f"{self._address(axis)}2")\n        self._observe_twin("halt_requested", axis)\n        return reply'),
('        return self.query_ascii(f"{self._address(axis)}3 0")','        reply = self.query_ascii(f"{self._address(axis)}3 0")\n        self._observe_twin("stop_requested", axis)\n        return reply'),
('        self.query_ascii(f"{self._address(axis)}145")\n        self.read_position(axis)','        self.query_ascii(f"{self._address(axis)}145")\n        position = self.read_position(axis)\n        self._observe_twin("reference_reset", axis, position)'),
('        if wait_for_stop:\n            self.wait_for_motor_stop(axis)\n        final_pos = self.read_position(axis)', '        self._observe_twin("request", axis, target, relative_mode, velocity, use_accel)\n        if wait_for_stop:\n            self.wait_for_motor_stop(axis)\n        final_pos = self.read_position(axis)'),
('        self.stop(axis)\n\n    def convert_hole_to_pos','        self.stop(axis)\n        self._observe_twin("stopped", axis, pos)\n\n    def convert_hole_to_pos'),
('        return MoveResult(target=result.target, final_position=result.final_position, success=angle_delta <= 5.0)','        outcome = MoveResult(target=result.target, final_position=result.final_position, success=angle_delta <= 5.0)\n        self._observe_twin("result", axis, outcome)\n        return outcome'),
('        return MoveResult(target=target, final_position=curpos, success=(abs(curpos - target) <= 150 or target == 0))','        outcome = MoveResult(target=target, final_position=curpos, success=(abs(curpos - target) <= 150 or target == 0))\n        self._observe_twin("result", axis, outcome)\n        return outcome'),
('            if abs(current - pos) < tolerance:\n                return','            if abs(current - pos) < tolerance:\n                if moved_reference:\n                    self._observe_twin("reference_reset", axis, current)\n                return'),
('        for _ in range(max_cycles):\n            self._check_motion_cancel()', '        moved_reference = False\n        for _ in range(max_cycles):\n            self._check_motion_cancel()'),
('            self.query_ascii(f"{self._address(axis)}165 1802")','            self.query_ascii(f"{self._address(axis)}165 1802")\n            moved_reference = True'),
('            return MoveResult(target=0, final_position=pos, success=True)\n\n        up_pos', '            self._observe_twin("homed", updown_axis, pos)\n            return MoveResult(target=0, final_position=pos, success=True)\n\n        up_pos'),
('        self.zero_target_pos(updown_axis)\n        return MoveResult(target=0', '        self.zero_target_pos(updown_axis)\n        self._observe_twin("homed", updown_axis)\n        return MoveResult(target=0'),
])
