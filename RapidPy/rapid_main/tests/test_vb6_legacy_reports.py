from datetime import datetime, timedelta
import json
from pathlib import Path
import tempfile
import unittest
from xml.etree import ElementTree as ET

from rapid_main.data_model import MeasurementStep, SpecimenMeta
from rapid_main.legacy_reports import (
    af_ramp_xml, export_measurement_reports, measurement_report_sections, write_af_xml_log,
    write_paginated_report, write_stat_table,
)
from rapid_main.io.specimen_writer import append_step, write_header
from rapid_main.measurement_progress import MeasurementProgress
from rapidpy_common.adwin_af import AdwinBoardConfig, AdwinCoilLimits, AdwinRampRequest, AdwinRampResult
from test_block_statistics import block
from test_measurement_progress import capture


class LegacyReportTest(unittest.TestCase):
    def test_export_reads_published_specimen_and_accepted_captures(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            progress = MeasurementProgress(root, run_id="run", specimen="A", labels=["NRM"])
            progress.begin()
            capture(progress)
            progress.accept()
            provenance = root / "provenance.json"
            provenance.write_text(json.dumps({
                "schema": "rapidpy.measurement.provenance.v1", "specimen": "A",
                "acquisition_progress": progress.reference,
            }), encoding="utf-8")
            write_header(root / "A", SpecimenMeta(name="A", volume=1))
            append_step(root / "A", MeasurementStep("NRM", 1, 2, 3, 4, 1e-6, 8, 5, 6, 0, 0, 0))
            report = root / "report.txt"
            self.assertEqual(export_measurement_reports(provenance, report), 1)
            self.assertIn("Measurement:", report.read_text())
            self.assertTrue((root / "report-stats" / "001.stat").is_file())

    def test_vb6_stats_and_form_feed_pagination(self):
        meta = SpecimenMeta(name="A01", volume=1)
        step = MeasurementStep("NRM", 1, 2, 3, 4, 1e-6, 8, 5, 6, 0, 0, 0)
        sections = measurement_report_sections(meta, step, [block()])
        with tempfile.TemporaryDirectory() as directory:
            report, stats = (Path(directory) / name for name in ("report.txt", "NRM.stat"))
            write_paginated_report(report, sections * 4)
            pages = report.read_text().split("\f")
            self.assertEqual(len(pages), 2)
            self.assertTrue(all(len(page.splitlines()) <= 80 for page in pages))
            self.assertEqual(sum(page.count("Measurement:") for page in pages), 4)
            write_stat_table(stats, [("A01", dict(sig_drift=1, sig_holder=2, sig_induced=3, sig_noise=4,
                                                   fischer_sd_deg=5, error_horizontal_deg=-6, up_to_down=0.5))])
            self.assertEqual(stats.read_text().splitlines()[1].split(),
                             ["A01", "001.0", "002.0", "003.0", "004.0", "005.0", "-06.0", "0.500"])

    def test_xml_carries_exact_parameter_numbers_and_escapes_fields(self):
        start = datetime(2026, 12, 10)
        entry = af_ramp_xml(AdwinRampRequest(1, 1, 1, 100, 1, "axial"),
                            AdwinRampResult(20, 20, 5, 10, 1, 1, 1, 0.001, 20),
                            AdwinBoardConfig(monitor_adc_chan=3), AdwinCoilLimits(),
                            started=start, ended=start + timedelta(seconds=1.5),
                            field='Axial & "test"', successful=True)
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "af.xml"
            write_af_xml_log(path, [entry], created=start)
            root = ET.parse(path).getroot()
        self.assertEqual(root.tag, "logs")
        self.assertEqual(root.find("./af_ramp_log/peak_values").get("field"), 'Axial & "test"')
        self.assertEqual(root.find("./af_ramp_log/inputs/PORT_ACCUR").text, "3")
        self.assertEqual(root.find("./af_ramp_log/inputs/PORT_ACCUR").get("number"), "33")
        self.assertEqual(root.find("./af_ramp_log/outputs/MonitorMax").get("type"), "FPAR")
