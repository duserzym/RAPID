"""Runtime, frame-cap, static-cache, vertex-cap, and memory-budget tests (T7)."""
from __future__ import annotations

from dataclasses import replace
import math
import time
import tracemalloc
import unittest

from PySide6 import QtCore, QtGui, QtWidgets

from rapid_main.panels.twin_cutaway import (
    MAX_TRACE_VERTICES,
    STATIC_CACHE_MAX_BYTES,
    STATIC_CACHE_MAX_ENTRIES,
)
from rapid_main.panels.twin_page import InstrumentTwinPage, TwinCompactCard
from rapid_main.panels.twin_presenter import (
    ANIMATING_INTERVAL_MS,
    IDLE_INTERVAL_MS,
    TwinPresenter,
)
from rapid_main.twin.model import (
    Axis,
    AxisSample,
    AxisTrack,
    FieldKind,
    FieldPhase,
    FieldReading,
    MotionPhase,
    MoveIntent,
    MoveMode,
    Provenance,
    Source,
    Stamp,
    TwinSnapshot,
    ValueKind,
)
from rapid_main.twin.simulation import make_twin_view


class _MutableReader:
    def __init__(self, snapshot: TwinSnapshot) -> None:
        self._snapshot = snapshot

    def set_snapshot(self, snapshot: TwinSnapshot) -> None:
        self._snapshot = snapshot

    def snapshot(self) -> TwinSnapshot:
        return self._snapshot


class _InjectedClock:
    def __init__(self, t_s: float = 10.0) -> None:
        self.t_s = float(t_s)

    def __call__(self) -> float:
        return self.t_s

    def advance(self, dt_s: float) -> float:
        self.t_s += dt_s
        return self.t_s


class TwinRenderBudgetTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.app = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])

    def _cleanup(self, *widgets: QtWidgets.QWidget) -> None:
        for w in widgets:
            try:
                w.close()
                w.deleteLater()
            except RuntimeError:
                pass
        self.app.processEvents()

    def test_zero_hidden_paints_and_ticks(self) -> None:
        view = make_twin_view("live", now_s=10.0)
        clock = _InjectedClock(10.0)
        presenter = TwinPresenter(_MutableReader(view.snapshot), now=clock)
        card = TwinCompactCard(presenter)
        page = InstrumentTwinPage(presenter)
        presenter.register_surface(card)
        try:
            # Both hidden -> timer must NOT be active.
            self.assertFalse(presenter.timer_active)
            base_paints = page.cutaway.paint_count
            base_ticks = presenter.tick_count
            presenter._on_timer_tick()
            self.app.processEvents()
            self.assertEqual(presenter.tick_count, base_ticks)
            self.assertEqual(page.cutaway.paint_count, base_paints)

            # Show then hide -> timer stops immediately.
            page.show()
            self.app.processEvents()
            self.assertTrue(presenter.timer_active)
            page.hide()
            self.app.processEvents()
            self.assertFalse(presenter.timer_active)
        finally:
            self._cleanup(page, card)

    def test_high_rate_feed_respects_20fps_cap_and_single_shared_render_per_tick(self) -> None:
        base = make_twin_view("live", now_s=10.0)
        # Start at 9.80 s (active UP ramp of AF field -> view.animating is True).
        clock = _InjectedClock(9.80)
        reader = _MutableReader(base.snapshot)
        presenter = TwinPresenter(reader, now=clock)
        card = TwinCompactCard(presenter)
        page = InstrumentTwinPage(presenter)
        presenter.register_surface(card)
        try:
            card.show()
            page.show()
            self.app.processEvents()

            self.assertTrue(presenter.view.animating)
            self.assertEqual(presenter.timer_interval_ms, ANIMATING_INTERVAL_MS)
            self.assertLessEqual(1000.0 / presenter.timer_interval_ms, 20.0)

            start_renders = presenter.render_count
            # Simulate 250 input events/s over 2 virtual seconds, advancing GUI ticks at 20 Hz.
            dt_event = 1.0 / 250.0
            next_tick = clock.t_s + ANIMATING_INTERVAL_MS / 1000.0
            ticks_fired = 0
            for idx in range(500):
                t = clock.advance(dt_event)
                z_raw = -2000.0 - 2.0 * idx
                snap = replace(
                    base.snapshot,
                    revision=idx + 2,
                    axes=tuple(
                        AxisTrack(
                            Axis.LIFT,
                            last=AxisSample(
                                Stamp(1, Source.MOTOR, "budget", idx + 1, t, Provenance.LIVE, ValueKind.OBSERVED),
                                Axis.LIFT,
                                z_raw,
                                MotionPhase.MOVING,
                                operation_id="1:budget:1",
                            ),
                            intent=MoveIntent(
                                Stamp(1, Source.MOTOR, "budget", 1, 10.0, Provenance.LIVE, ValueKind.REQUESTED),
                                Axis.LIFT,
                                "1:budget:1",
                                start_raw=-2000.0,
                                target_raw=-3000.0,
                                command_raw=-3000.0,
                                move_mode=MoveMode.ABSOLUTE,
                            ),
                        )
                        if ax.axis is Axis.LIFT
                        else ax
                        for ax in base.snapshot.axes
                    ),
                )
                reader.set_snapshot(snap)
                if t + 1e-9 >= next_tick:
                    presenter._on_timer_tick()
                    ticks_fired += 1
                    next_tick += ANIMATING_INTERVAL_MS / 1000.0

            renders_done = presenter.render_count - start_renders
            self.assertEqual(renders_done, ticks_fired)
            self.assertLessEqual(renders_done / 2.0, 20.0)

            # Switch to idle (stopped lift, off verified field): idle cap <= 2 ticks/s.
            idle_snap = replace(
                base.snapshot,
                revision=999,
                axes=tuple(
                    AxisTrack(
                        Axis.LIFT,
                        last=AxisSample(
                            Stamp(1, Source.MOTOR, "budget", 999, clock.t_s, Provenance.LIVE, ValueKind.OBSERVED),
                            Axis.LIFT,
                            -3000.0,
                            MotionPhase.STOPPED,
                        ),
                    )
                    if ax.axis is Axis.LIFT
                    else ax
                    for ax in base.snapshot.axes
                ),
                fields=(
                    FieldReading(
                        Stamp(1, Source.AF, "budget", 1000, clock.t_s, Provenance.LIVE, ValueKind.OBSERVED),
                        FieldKind.AF_AXIAL,
                        FieldPhase.OFF,
                        "1:budget:off",
                        output_off_verified=True,
                        ok=True,
                    ),
                ),
            )
            reader.set_snapshot(idle_snap)
            presenter.refresh(force=True)
            self.assertEqual(presenter.timer_interval_ms, IDLE_INTERVAL_MS)
            self.assertLessEqual(1000.0 / presenter.timer_interval_ms, 2.0)
        finally:
            self._cleanup(page, card)

    def test_static_cache_single_rasterization_across_600_frames_and_invalidation(self) -> None:
        base = make_twin_view("live", now_s=10.0)
        clock = _InjectedClock(10.0)
        reader = _MutableReader(base.snapshot)
        presenter = TwinPresenter(reader, now=clock)
        page = InstrumentTwinPage(presenter)
        try:
            page.resize(1080, 720)
            page.show()
            self.app.processEvents()

            cutaway = page.cutaway
            cutaway.static_cache.clear()
            cutaway.static_cache.rasterization_count = 0

            # 600 animated frames with identical geometry, size, DPR, and palette.
            for frame in range(600):
                t = clock.advance(0.05)
                z_raw = -1000.0 - 1500.0 * (0.5 + 0.5 * math.sin(frame * 0.05))
                snap = replace(
                    base.snapshot,
                    revision=frame + 2,
                    axes=tuple(
                        AxisTrack(
                            Axis.LIFT,
                            last=AxisSample(
                                Stamp(1, Source.MOTOR, "anim", frame + 1, t, Provenance.LIVE, ValueKind.OBSERVED),
                                Axis.LIFT,
                                z_raw,
                                MotionPhase.MOVING,
                                operation_id="1:anim:1",
                            ),
                        )
                        if ax.axis is Axis.LIFT
                        else ax
                        for ax in base.snapshot.axes
                    ),
                )
                reader.set_snapshot(snap)
                presenter.refresh(force=False)
                cutaway.repaint()

            self.assertEqual(cutaway.static_cache.rasterization_count, 1)
            self.assertLessEqual(cutaway.static_cache.entry_count, STATIC_CACHE_MAX_ENTRIES)
            self.assertLessEqual(cutaway.static_cache.total_bytes, STATIC_CACHE_MAX_BYTES)

            # Invalidation 1: geometry revision change.
            geom2 = replace(base.snapshot.geometry, revision=2)
            reader.set_snapshot(replace(base.snapshot, revision=700, geometry=geom2))
            presenter.refresh(force=True)
            cutaway.repaint()
            self.assertEqual(cutaway.static_cache.rasterization_count, 2)
            self.assertLessEqual(cutaway.static_cache.entry_count, STATIC_CACHE_MAX_ENTRIES)

            # Invalidation 2: palette change (evicts oldest so entry_count stays <= 2).
            dark = QtGui.QPalette()
            dark.setColor(QtGui.QPalette.ColorRole.Window, QtGui.QColor("#1B1E26"))
            page.setPalette(dark)
            self.app.processEvents()
            cutaway.repaint()
            self.assertEqual(cutaway.static_cache.rasterization_count, 3)
            self.assertLessEqual(cutaway.static_cache.entry_count, STATIC_CACHE_MAX_ENTRIES)

            # Invalidation 3: size change.
            page.resize(960, 680)
            self.app.processEvents()
            cutaway.repaint()
            self.assertGreaterEqual(cutaway.static_cache.rasterization_count, 4)
            self.assertLessEqual(cutaway.static_cache.entry_count, STATIC_CACHE_MAX_ENTRIES)
            self.assertLessEqual(cutaway.static_cache.total_bytes, STATIC_CACHE_MAX_BYTES)
        finally:
            self._cleanup(page)

    def test_trace_vertex_budget_and_gui_cpu_p95_and_15min_memory_bound(self) -> None:
        base = make_twin_view("live", now_s=10.0)
        clock = _InjectedClock(10.0)
        reader = _MutableReader(base.snapshot)
        presenter = TwinPresenter(reader, now=clock)
        page = InstrumentTwinPage(presenter)
        try:
            page.resize(1080, 720)
            page.show()
            self.app.processEvents()

            # Verify <= 160 vertices per trace even with dense input.
            dense_trace = tuple((i / 400.0, 5.0 * math.sin(i * 0.2)) for i in range(400))
            dense_field = replace(base.fields[0], trace_mT=dense_trace, specimen_trace_mT=dense_trace)
            dense_view = replace(base, fields=(dense_field, *base.fields[1:]))
            presenter.set_fixture_view(dense_view, now_s=10.0)
            page.field_trace.repaint()
            page.pickup_trace.repaint()
            self.assertTrue(page.field_trace.last_vertex_counts)
            for count in page.field_trace.last_vertex_counts:
                self.assertLessEqual(count, MAX_TRACE_VERTICES)
            for count in page.pickup_trace.last_vertex_counts:
                self.assertLessEqual(count, MAX_TRACE_VERTICES)

            # Warm up on steady-state moving lift frames then measure snapshot-to-paint CPU.
            steady_snap = replace(base.snapshot, fields=())
            for i in range(15):
                t = clock.advance(0.05)
                reader.set_snapshot(replace(steady_snap, revision=i + 2))
                presenter.refresh(force=True)
                page.cutaway.repaint()

            wall_ms: list[float] = []
            refresh_s = 0.0
            paint_s = 0.0
            cpu_start = time.thread_time()
            n_frames = 120
            for i in range(n_frames):
                t = clock.advance(0.05)
                snap = replace(
                    steady_snap,
                    revision=i + 20,
                    axes=tuple(
                        AxisTrack(
                            Axis.LIFT,
                            last=AxisSample(
                                Stamp(1, Source.MOTOR, "perf", i + 1, t, Provenance.LIVE, ValueKind.OBSERVED),
                                Axis.LIFT,
                                -1500.0 - 5.0 * i,
                                MotionPhase.MOVING,
                                operation_id="1:perf:1",
                            ),
                        )
                        if ax.axis is Axis.LIFT
                        else ax
                        for ax in steady_snap.axes
                    ),
                )
                reader.set_snapshot(snap)
                t0 = time.perf_counter()
                presenter.refresh(force=False)
                t_mid = time.perf_counter()
                page.cutaway.repaint()
                t1 = time.perf_counter()
                refresh_s += t_mid - t0
                paint_s += t1 - t_mid
                wall_ms.append((t1 - t0) * 1000.0)
            cpu_mean_ms = ((time.thread_time() - cpu_start) * 1000.0) / n_frames
            wall_ms.sort()
            p95_wall_ms = wall_ms[int(len(wall_ms) * 0.95)]
            self.assertLessEqual(
                cpu_mean_ms,
                5.0,
                f"mean CPU {cpu_mean_ms:.2f} ms (refresh={refresh_s*1000/n_frames:.2f} ms, paint={paint_s*1000/n_frames:.2f} ms, p95={p95_wall_ms:.2f} ms)",
            )
            self.assertLessEqual(p95_wall_ms, 5.0, f"p95 snapshot-to-paint {p95_wall_ms:.2f} ms exceeded 5 ms budget")

            # 15 virtual minutes replay (900 s at 1 Hz virtual steps) -> retained heap growth <= 4 MiB.
            tracemalloc.start()
            try:
                before = tracemalloc.take_snapshot()
                for sec in range(900):
                    t = clock.advance(1.0)
                    snap = replace(
                        base.snapshot,
                        revision=1000 + sec,
                        axes=tuple(
                            AxisTrack(
                                Axis.LIFT,
                                last=AxisSample(
                                    Stamp(1, Source.MOTOR, "mem", sec + 1, t, Provenance.LIVE, ValueKind.OBSERVED),
                                    Axis.LIFT,
                                    -1000.0 - 1500.0 * ((sec % 30) / 30.0),
                                    MotionPhase.MOVING,
                                    operation_id="1:mem:1",
                                ),
                            )
                            if ax.axis is Axis.LIFT
                            else ax
                            for ax in base.snapshot.axes
                        ),
                    )
                    reader.set_snapshot(snap)
                    presenter.refresh(force=False)
                after = tracemalloc.take_snapshot()
                growth_bytes = sum(stat.size_diff for stat in after.compare_to(before, "lineno") if stat.size_diff > 0)
                self.assertLessEqual(
                    growth_bytes,
                    4 * 1024 * 1024,
                    f"15-minute virtual replay grew heap by {growth_bytes / (1024 * 1024):.2f} MiB (>4 MiB)",
                )
            finally:
                tracemalloc.stop()
        finally:
            self._cleanup(page)


if __name__ == "__main__":
    unittest.main()
