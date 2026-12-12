"""NoComm queue through the real panel, workers and transactional writers."""
import hashlib
import json
from pathlib import Path
import tempfile
import threading
import time
import unittest
from unittest.mock import patch

from PySide6 import QtCore, QtWidgets

from rapid_main.app import MainWindow
from rapid_main.offline_profile import offline_profile


class TrayNRMTest(unittest.TestCase):
    def test_halt_during_last_read_then_rerun_remaining_rows(self):
        app = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])
        root = self.enterContext(tempfile.TemporaryDirectory())
        config = self.enterContext(offline_profile(Path(root)))
        config.vacuum.auto_pump = True
        config.save()
        data = Path(config.general.data_dir)
        window = MainWindow()
        queue = window._sample_queue
        backend = window.measurement_backend()
        self.assertTrue(backend.simulated and window._vacuum_backend.simulated)
        names = [f'Tray-{slot:02}' for slot in range(1, 9)]
        for slot, name in enumerate(names, 1):
            queue.add_sample(position=str(slot), name=name, treatment='NRM')
        finished = []
        window._measurement.sample_run_finished.connect(lambda aborted, name: finished.append((name, aborted)))
        reading, resume = threading.Event(), threading.Event()
        read = backend.read_squid
        calls = []

        def hold_fourth_read():
            calls.append(True)
            if len(calls) == 4:
                reading.set()
                if not resume.wait(15):
                    raise TimeoutError('Halt never arrived')
            return read()

        def wait_for(condition):
            deadline = time.monotonic() + 30
            while not condition():
                app.processEvents()
                if time.monotonic() > deadline:
                    self.fail(window._sb_status.text())
                QtCore.QThread.msleep(5)

        def idle():
            return not window._has_active_automation()

        try:
            with patch.object(backend, 'read_squid', hold_fourth_read):
                queue._run_btn.click()
                wait_for(reading.is_set)
                queue._halt_btn.click()
                resume.set()
                wait_for(idle)
            self.assertEqual(finished, [(name, False) for name in names[:3]] + [(names[3], True)])
            stopped = data / names[3] / 'SIMULATED'
            self.assertFalse((stopped / 'measurements.txt').exists())
            self.assertTrue(json.loads((stopped / 'workflow_summary.json').read_bytes())['aborted'])
            self.assertEqual(queue.rerun_failed_samples(), 1)
            queue._run_btn.click()
            wait_for(idle)
            self.assertEqual(finished[4:], [(name, False) for name in names[3:]])
            self.assertEqual([row['status'] for row in queue.row_snapshot()], ['Done'] * 8)
            for name in names:
                with self.subTest(name=name):
                    self.verify_bundle(data / name / 'SIMULATED', name)
        finally:
            resume.set()
            if not idle():
                window.halt_measurement()
                wait_for(idle)
            window._confirm_shutdown(prompt=False)
            window.deleteLater()
            app.processEvents()

    def verify_bundle(self, folder, name):
        provenance, summary, index = [
            json.loads((folder / filename).read_bytes())
            for filename in ('provenance.json', 'workflow_summary.json', 'artifact_index.json')]
        self.assertEqual(provenance['specimen'], name)
        self.assertEqual(provenance['labels'], ['NRM'])
        self.assertEqual(summary['completed_labels'], ['NRM'])
        self.assertEqual(summary['errors'], [])
        self.assertTrue(provenance['simulated'])
        for record in (summary, index):
            self.assertEqual(record['sample'], name)
            self.assertEqual(record['run_id'], provenance['run_id'])
            self.assertTrue(record['simulated'])
            self.assertFalse(record['aborted'])
        self.assertFalse(index.get('diagnostics_pending'))
        self.assertTrue((folder / 'SIMULATION.txt').is_file())
        self.assertEqual(len((folder / 'measurements.txt').read_bytes().splitlines()[2:]), 1)
        verified = set()
        for entry in index['artifacts']:
            if entry['required'] or entry['exists']:
                self.assertTrue(entry['exists'])
                content = (folder / entry['relative_path']).read_bytes()
                self.assertTrue(content)
                self.assertEqual(hashlib.sha256(content).hexdigest(), entry['sha256'])
                verified.add(entry['relative_path'])
        self.assertLessEqual({name, f'{name}.rmg', 'measurements.txt', 'specimens.txt',
                              'provenance.json', 'workflow_summary.json', 'communication.tsv'}, verified)
