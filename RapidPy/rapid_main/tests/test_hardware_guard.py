"""Exercise the guard in isolated processes so deliberate violations stay local."""

import json
import os
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
from textwrap import dedent
import unittest

import hardware_guard


PROBE = dedent('''
    import ctypes
    import importlib
    import subprocess
    import sys
    from pathlib import Path
    from types import SimpleNamespace
    from unittest import TestCase
    from unittest.mock import patch

    import cv2
    import pyvisa
    import serial
    from serial.tools import list_ports
    from PySide6 import QtCore, QtMultimedia, QtPrintSupport, QtWidgets
    from hardware_guard import HardwareAccessBlocked
    from rapidpy_common import gaussmeter

    check = TestCase()
    check.assertEqual(list_ports.comports(), [])
    check.assertEqual(list(list_ports.grep('.*')), [])
    check.assertEqual(QtMultimedia.QMediaDevices.videoInputs(), [])
    app = QtWidgets.QApplication([])
    check.assertEqual(app.platformName(), 'offscreen')

    def blocked(operation, target):
        with check.assertRaises(HardwareAccessBlocked) as error:
            operation()
        check.assertIn('guard self-test', str(error.exception))
        check.assertIn(target, str(error.exception))

    blocked(lambda: serial.Serial('COM3'), 'COM3')
    blocked(lambda: serial.Serial(port='COM4'), 'COM4')
    connection = serial.Serial()
    connection.port = 'COM5'
    blocked(connection.open, 'COM5')
    for url in ('COM6', 'socket://127.0.0.1:7000', 'rfc2217://127.0.0.1:7000',
                'hwgrep://.*', 'cp2110://', 'spy://COM3', 'custom://'):
        blocked(lambda: serial.serial_for_url(url, do_not_open=True), url)
    with serial.serial_for_url('loop://', timeout=0.1) as loop:
        loop.write(b'loop')
        check.assertEqual(loop.read(4), b'loop')

    blocked(lambda: ctypes.CDLL(Path('C:/Windows/ADwinCustom.DLL')), 'ADwinCustom.DLL')
    blocked(lambda: ctypes.cdll.LoadLibrary('cbw64.dll'), 'cbw64.dll')
    blocked(lambda: ctypes.cdll.gm0, 'gm0')
    blocked(lambda: ctypes.CDLL('usb5100.dll'), 'usb5100.dll')
    if hasattr(ctypes, 'WinDLL'):
        blocked(lambda: ctypes.WinDLL('adwin32.dll'), 'adwin32.dll')
        blocked(lambda: ctypes.windll.LoadLibrary('cbw32.dll'), 'cbw32.dll')
        blocked(lambda: ctypes.windll.adwin64, 'adwin64')
        blocked(lambda: gaussmeter._GaussmeterDriver(Path('renamed-driver.dll')), 'renamed-driver.dll')
        ctypes.WinDLL('kernel32.dll')

    for package in ('ADwin', 'mcculw.ul', 'uldaq'):
        blocked(lambda: importlib.import_module(package), package.split('.')[0])
    fake = SimpleNamespace(ADwin=object())
    with patch.dict(sys.modules, ADwin=fake):
        check.assertIs(importlib.import_module('ADwin'), fake)

    blocked(lambda: subprocess.run(['usb5100_probe.exe', 'probe']), 'usb5100_probe.exe')
    blocked(lambda: subprocess.run(['gm0_probe.exe']), 'gm0_probe.exe')
    with patch.object(gaussmeter, 'find_usb5100_helper', return_value=Path('renamed-helper.exe')):
        blocked(lambda: gaussmeter._run_fwbell_helper('probe'), 'renamed-helper.exe')
    blocked(lambda: subprocess.run([sys.executable, '-c', 'pass']), 'unguarded Python subprocess')

    blocked(lambda: cv2.VideoCapture(0), 'VideoCapture')
    blocked(cv2.VideoCapture, 'VideoCapture')
    blocked(QtMultimedia.QCamera, 'default camera')
    blocked(lambda: QtMultimedia.QCamera(QtMultimedia.QCameraDevice()), 'QCamera')
    player = QtMultimedia.QMediaPlayer()
    blocked(lambda: player.setSource(QtCore.QUrl('rtsp://camera.example/stream')), 'camera.example')
    player.setSource(QtCore.QUrl())
    blocked(QtPrintSupport.QPrinter, 'native printer backend')

    blocked(pyvisa.ResourceManager, 'default VISA backend')
    resource = 'ASRL3::INSTR'
    blocked(lambda: pyvisa.ResourceManager.open_resource(object(), resource), resource)
    blocked(lambda: pyvisa.ResourceManager.open_bare_resource(object(), resource), resource)
''')


class HardwareGuardTests(unittest.TestCase):
    def probe(self, script, *arguments):
        tools = Path(hardware_guard.__file__).resolve().parent
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            log = root / 'attempts.jsonl'
            env = {**os.environ, 'RAPID_ALLOW_HARDWARE': '1', 'QT_QPA_PLATFORM': 'windows',
                   'PYTHONPATH': os.pathsep.join([temporary, str(tools), *filter(None, sys.path)])}
            (root / 'cv2.py').write_text('def VideoCapture(*args):\n    raise AssertionError("capture reached")\n')
            (root / 'pyvisa.py').write_text('class ResourceManager:\n    pass\n')
            result = subprocess.run(
                [sys.executable, str(tools / 'hardware_guard.py'), str(log), 'guard self-test',
                 '-c', script, temporary, *arguments],
                env=env, capture_output=True, text=True, timeout=45,
            )
            entries = [json.loads(line) for line in log.read_text(encoding='utf-8').splitlines()] if log.exists() else []
        return result, entries

    def test_device_entry_points_block_before_the_backend_and_keep_loopback(self):
        result, attempts = self.probe(PROBE)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertTrue(attempts)
        self.assertEqual({entry['test'] for entry in attempts}, {'guard self-test'})

    def test_swallowed_attempts_fail_the_runner_and_name_discovery_test_and_child(self):
        fixture = dedent(r'''
            import unittest
            from threading import Thread
            from serial import Serial
            from hardware_guard import HardwareAccessBlocked, run_guarded_python

            def stale_open(port):
                try:
                    Serial(port)
                except HardwareAccessBlocked:
                    pass

            stale_open('COM3')

            class Fixture(unittest.TestCase):
                def test_stale_worker(self):
                    worker = Thread(target=stale_open, args=('COM4',))
                    worker.start()
                    worker.join()

                def test_child_crash(self):
                    code = 'import os, serial\ntry: serial.Serial("COM5")\nexcept RuntimeError: os._exit(73)'
                    self.assertEqual(run_guarded_python(['-c', code]).returncode, 73)
        ''')
        result, attempts = self.probe(dedent('''
            from argparse import Namespace
            from pathlib import Path
            import sys
            import hardware_guard
            import test_rapid_main

            root = Path(sys.argv[1])
            test_rapid_main.ROOT = root
            tests = root / 'RapidPy' / 'rapid_main' / 'tests'
            tests.mkdir(parents=True)
            (tests / 'test_stale.py').write_text(sys.argv[2], encoding='utf-8')
            hardware_guard.install().active_test = None
            args = Namespace(suite='rapid_main', pattern='test*.py', exclude_pattern=[],
                             verbose=False, stall_trace=False, allow_hardware=False)
            sys.exit(test_rapid_main.run_suite(args))
        '''), fixture)
        self.assertEqual(result.returncode, 1, result.stdout + result.stderr)
        self.assertIn('FAIL: hardware guard blocked 3 attempt(s)', result.stderr)
        self.assertIn('test_stale.', result.stderr)
        self.assertIn('test_stale.Fixture.test_stale_worker: serial.Serial (COM4)', result.stderr)
        self.assertIn('test_stale.Fixture.test_child_crash: serial.Serial (COM5)', result.stderr)
        self.assertEqual({entry['target'] for entry in attempts}, {'COM3', 'COM4', 'COM5'})
