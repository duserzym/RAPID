from pathlib import Path
import tempfile
import unittest

from rapid_main.rockmag_legacy import LegacyRockmagStep, load_legacy_routine, plan_anisotropy_af, save_legacy_routine
from test_af_treatment import configured_af


class LegacyRockmagTest(unittest.TestCase):
    def test_vb6_csv_round_trip_preserves_step_parameters_and_independent_flags(self):
        with tempfile.TemporaryDirectory() as directory:
            source, output = [Path(directory) / name for name in ("legacy.csv", "out.csv")]
            source.write_bytes(b"Level,Bias Field (G)\r\nUAFZ,40,0,0,2.5,1E-9,0,0,0,0\r\n"
                               b"aTAFY,100,0,0,0,0,0,0,1,0")
            steps = load_legacy_routine(source)
            self.assertEqual(steps, (LegacyRockmagStep("UAFZ1", 40, 0, 0, 2.5, True, False),
                                     LegacyRockmagStep("aTAFY", 100, 0, 0, 0, False, True)))
            save_legacy_routine(output, steps)
            self.assertTrue(output.read_bytes().endswith(b"\r\n"))
            self.assertEqual(load_legacy_routine(output), steps)

    def test_legacy_pass_order_and_ataf_interlock(self):
        cfg = configured_af()
        x = plan_anisotropy_af("UAFX2 500 G", cfg, 200)
        self.assertEqual([(p.angle_deg, p.ramp.coil, p.ramp.field_mT) for p in x.passes],
                         [(0, "transverse", 0), (90, "transverse", 50)])
        with self.assertRaisesRegex(ValueError, "mounting"):
            plan_anisotropy_af("aTAFX20", cfg, 200)
        a = plan_anisotropy_af("aTAFX20", cfg, 200, orientation_confirmed=True)
        self.assertEqual([(p.angle_deg, p.ramp.coil, p.ramp.field_mT) for p in a.passes], [(0, "axial", 20)])
