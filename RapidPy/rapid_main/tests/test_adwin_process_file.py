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

    def test_packaged_exe_prefers_bundled_copy(self):
        with tempfile.TemporaryDirectory() as bundle:
            target = Path(bundle) / "VB6" / "ADwin" / "sineout.T91"
            target.parent.mkdir(parents=True)
            target.write_bytes(b"T91")
            with mock.patch.dict(os.environ, {"RAPID_ADWIN_PROCESS_FILE": ""}), \
                    mock.patch.object(sys, "_MEIPASS", bundle, create=True):
                self.assertEqual(Path(default_sineout_process_file()), target)

    def test_override_wins(self):
        with tempfile.TemporaryDirectory() as folder:
            target = Path(folder) / "custom.T91"
            target.write_bytes(b"T91")
            with mock.patch.dict(os.environ, {"RAPID_ADWIN_PROCESS_FILE": str(target)}):
                self.assertEqual(Path(default_sineout_process_file()), target)

    def test_each_adwin_spec_bundles_the_process(self):
        for spec in ("rapid_adwin_comms", "rapid_af_tuner", "rapid_af_clip_test"):
            text = (REPO / "installer" / f"{spec}.spec").read_text(encoding="utf-8")
            self.assertIn('"sineout.T91"), "VB6/ADwin")', text, spec)


if __name__ == "__main__":
    unittest.main()
