import unittest
from unittest.mock import patch

from rapid_main.dialogs.about import start_system_information


class WindowsSystemInformationTest(unittest.TestCase):
    def test_launches_windows_tool_via_injected_process_only(self):
        with (patch("rapid_main.dialogs.about.platform.system", return_value="Windows"),
              patch("rapid_main.dialogs.about.QtCore.QStandardPaths.findExecutable",
                    return_value=r"C:\Windows\System32\msinfo32.exe"),
              patch("rapid_main.dialogs.about.QtCore.QProcess.startDetached", return_value=(True, 1)) as start):
            self.assertTrue(start_system_information())
            start.assert_called_once_with(r"C:\Windows\System32\msinfo32.exe", [])

    def test_reports_missing_tool_without_launching(self):
        with (patch("rapid_main.dialogs.about.platform.system", return_value="Windows"),
              patch("rapid_main.dialogs.about.QtCore.QStandardPaths.findExecutable", return_value=""),
              patch("rapid_main.dialogs.about.QtCore.QProcess.startDetached") as start):
            self.assertFalse(start_system_information())
            start.assert_not_called()
