"""The compiled ADwin sine process is found from source, from a packaged exe, and by override."""
from __future__ import annotations

import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from rapidpy_common.adwin_af import default_sineout_process_file

REPO = Path(__file__).resolve().parents[3]


class SineoutProcessFileTests(unittest.TestCase):
    def test_source_checkout_finds_repository_copy(self):
        with mock.patch.dict(os.environ, {"RAPID_ADWIN_PROCESS_FILE": ""}):
            self.assertEqual(Path(default_sineout_process_file()), REPO / "VB6" / "ADwin" / "sineout.T91")

    def test_packaged_exe_installs_bundled_copy_at_a_fixed_path(self):
        with tempfile.TemporaryDirectory() as bundle, tempfile.TemporaryDirectory() as station:
            source = Path(bundle) / "VB6" / "ADwin" / "sineout.T91"
            source.parent.mkdir(parents=True)
            source.write_bytes(b"T91-v1")
            env = {"RAPID_ADWIN_PROCESS_FILE": "", "RAPID_STATION_DATA_DIR": station}
            with mock.patch.dict(os.environ, env), mock.patch.object(sys, "_MEIPASS", bundle, create=True):
                first = default_sineout_process_file()
            expected = Path(station) / "adwin" / "sineout.T91"
            self.assertEqual(Path(first), expected)
            self.assertEqual(expected.read_bytes(), b"T91-v1")
            self.assertNotIn(bundle, first)

    def test_path_is_stable_across_launches_and_updated_with_the_bundle(self):
        with tempfile.TemporaryDirectory() as station:
            env = {"RAPID_ADWIN_PROCESS_FILE": "", "RAPID_STATION_DATA_DIR": station}
            paths = []
            for content in (b"T91-v1", b"T91-v1", b"T91-v2"):
                with tempfile.TemporaryDirectory() as bundle:  # each launch unpacks somewhere new
                    source = Path(bundle) / "VB6" / "ADwin" / "sineout.T91"
                    source.parent.mkdir(parents=True)
                    source.write_bytes(content)
                    with mock.patch.dict(os.environ, env), mock.patch.object(sys, "_MEIPASS", bundle, create=True):
                        paths.append(default_sineout_process_file())
            self.assertEqual(len(set(paths)), 1)
            self.assertEqual(Path(paths[0]).read_bytes(), b"T91-v2")

    def test_override_wins(self):
        with tempfile.TemporaryDirectory() as folder:
            target = Path(folder) / "custom.T91"
            target.write_bytes(b"T91")
            with mock.patch.dict(os.environ, {"RAPID_ADWIN_PROCESS_FILE": str(target)}):
                self.assertEqual(Path(default_sineout_process_file()), target)

    def test_the_suite_spec_bundles_the_process(self):
        # One shared-runtime bundle serves the tester, AF Tuner and AF Clip Test.
        text = (REPO / "installer" / "rapidpy_suite.spec").read_text(encoding="utf-8")
        self.assertIn('"VB6/ADwin/sineout.T91"), "VB6/ADwin")', text)


if __name__ == "__main__":
    unittest.main()


class AdwinDllSearchTests(unittest.TestCase):
    def test_dll_search_runs_to_the_path_fallback_without_error(self):
        from unittest import mock
        from rapidpy_common import adwin_af
        with mock.patch.object(adwin_af, "_find_adwin_btl_folder", return_value=""), \
                mock.patch.object(adwin_af.shutil, "which", return_value=None) as which:
            self.assertIsInstance(adwin_af._find_adwin_dll(), str)
        which.assert_called_once()
