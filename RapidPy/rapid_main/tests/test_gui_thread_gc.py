"""Cyclic Qt garbage is freed on the GUI thread, never in a queue/measurement worker.

Regression for the intermittent access violation in
test_native_queue_window.test_ui_shutdown_retry_settles_original_close_without_replaying_outputs:
the queue command worker crossed the allocation threshold, CPython ran the cyclic
collector on that worker thread, and it destroyed pyqtgraph items left over by
earlier tests off the GUI thread.
"""
import gc
import json
import os
import sys
import threading
import unittest
from pathlib import Path

from hardware_guard import run_guarded_python
from rapidpy_common import gui_gc

RAPIDPY = Path(gui_gc.__file__).resolve().parents[1]

# A worker allocates far past the gen-0 threshold while cyclic widgets and
# pyqtgraph plots wait to be freed.  Before gui_gc.install() the worker ran the
# collector and the process aborted; now the GUI thread's timer frees them.
CHILD = r'''
import gc, json, sys, threading, weakref
from PySide6 import QtCore, QtWidgets
import pyqtgraph as pg
from rapidpy_common import gui_gc

app = QtWidgets.QApplication([])
install = sys.argv[1] == 'install'
if install:
    gui_gc.install(app, interval_ms=20)
gc.collect()
freed = []

class Cycle:
    pass

for _ in range(20):
    holder = Cycle()
    holder.self = holder
    holder.widget = QtWidgets.QWidget()
    holder.widget.holder = holder
    holder.plot = pg.PlotWidget()
    holder.plot.plot([1, 2, 3], [3, 1, 2])
    holder.plot.holder = holder
    weakref.finalize(holder, lambda: freed.append(threading.current_thread().name))
del holder

def allocate():
    for _ in range(50):
        keep = [[index] for index in range(10000)]
        del keep
    automatic.append(gc.isenabled())

automatic = []
worker = threading.Thread(target=allocate, name='queue-worker')
worker.start()
worker.join()
deadline = QtCore.QDeadlineTimer(5000)
while len(freed) < 20 and not deadline.hasExpired():
    app.processEvents()
    QtCore.QThread.msleep(5)
print(json.dumps({'freed': freed, 'worker_saw_automatic_gc': automatic[0],
                  'installed': gui_gc.installed()}))
'''


class GuiThreadGarbageCollectionTests(unittest.TestCase):
    def run_child(self, mode):
        env = dict(os.environ, PYTHONPATH=str(RAPIDPY), QT_QPA_PLATFORM='offscreen')
        return run_guarded_python(['-c', CHILD, mode], env=env, capture_output=True, text=True, timeout=120)

    def test_worker_allocations_never_free_cyclic_qt_garbage_off_the_gui_thread(self):
        result = self.run_child('install')
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        report = json.loads(result.stdout.strip().splitlines()[-1])
        self.assertTrue(report['installed'])
        self.assertFalse(report['worker_saw_automatic_gc'])
        self.assertEqual(report['freed'], ['MainThread'] * 20)

    def test_collect_due_refuses_to_run_on_a_worker_thread(self):
        errors = []

        def collect():
            try:
                gui_gc.collect_due()
            except RuntimeError as exc:
                errors.append(str(exc))

        worker = threading.Thread(target=collect)
        worker.start()
        worker.join()
        self.assertEqual(len(errors), 1)
        self.assertIn('worker thread', errors[0])

    def test_collect_due_frees_young_cycles_once_the_threshold_is_passed(self):
        was_enabled = gc.isenabled()
        gc.disable()
        try:
            gc.collect()
            freed = []

            class Cycle:
                def __del__(self):
                    freed.append(True)

            item = Cycle()
            item.self = item
            del item
            self.assertEqual(freed, [])
            filler = [[index] for index in range(gc.get_threshold()[0] + 10)]
            gui_gc.collect_due()
            del filler
            self.assertEqual(freed, [True])
        finally:
            if was_enabled:
                gc.enable()

    @unittest.skipUnless(Path(sys.argv[0]).name == 'test_rapid_main.py', 'only under the RAPID test runner')
    def test_regression_runner_keeps_automatic_collection_off(self):
        self.assertFalse(gc.isenabled())


if __name__ == '__main__':
    unittest.main()
