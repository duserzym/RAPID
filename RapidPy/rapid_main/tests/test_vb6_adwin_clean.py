from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, call, patch

from rapid_main.af_clean_coils import CleanCoilsService
from rapid_main.config import AppConfig
from rapid_main.diagnostic_services import AfDemagBackendAdapter
from rapid_main.legacy_ini import import_vb6_ini
from rapidpy_common.adwin_af import (
    AdwinAFController, AdwinBoardConfig, AdwinCoilLimits, AdwinRampRequest, AdwinRampResult,
)
from rapidpy_common.hardware_safety import HardwareSafetyStore
from tests.af_fakes import configured_af, confirmed_relay_wiring


class LegacyAdwinTest(unittest.TestCase):
    def setUp(self):
        self.enterContext(confirmed_relay_wiring())

    def test_clean_coils_uses_axial_then_transverse_and_shared_cleanup(self):
        cfg = configured_af()
        controller = Mock()
        controller.board, controller.limits = AdwinBoardConfig.for_station(), AdwinCoilLimits()
        controller.test_version.return_value = 1
        controller.run_ramp.return_value = AdwinRampResult(20, 20, 5, 10, 1, 1, 1, 0.001, 20)
        adapter = AfDemagBackendAdapter(cfg, controller=controller)
        with tempfile.TemporaryDirectory() as root:
            store = HardwareSafetyStore(Path(root) / "safety.json")
            record = CleanCoilsService(adapter, store=store).run(
                operator="Test", cancelled=lambda: False, progress=lambda text: None)
            self.assertIsNone(store.pending())
        requests = [item.args[0] for item in controller.run_ramp.call_args_list]
        self.assertEqual([(item.active_coil, item.hold_ms, item.ramp_mode) for item in requests],
                         [("axial", 100, 1), ("transverse", 100, 1)])
        self.assertEqual([item["coil"] for item in record.observations], ["axial", "transverse"])
        controller.recover_safe_field.assert_called_once()

    def test_station_channels_and_legacy_process_pauses(self):
        cfg = AppConfig()
        ini = Path(__file__).resolve().parents[3] / "VB6" / "settings" / "Paleomag_v3.INI"
        import_vb6_ini(cfg, ini)
        self.assertEqual((cfg.af_demag.ramp_dac_chan, cfg.af_demag.monitor_adc_chan), (1, 1))
        controller = object.__new__(AdwinAFController)
        controller.board = AdwinBoardConfig.for_station(monitor_adc_chan=3)
        controller.limits = AdwinCoilLimits()
        controller._dll = Mock()
        controller._dll.ADB_Start.return_value = 0
        controller._dll.Set_DAC.return_value = 0
        controller._dll.ADGetErrorCode.return_value = 0
        for name in ("boot_board", "set_af_relays", "clear_all_processes", "load_process",
                     "set_fpar", "set_par", "get_fpar"):
            setattr(controller, name, Mock())
        controller.set_af_relays.return_value = controller.board.axial_relay_mask
        controller.get_digout = Mock(return_value=controller.board.axial_relay_mask)
        controller.get_par = Mock(side_effect=[7, 30, 30, 5, 10])
        request = AdwinRampRequest(1, 1, 1, 100, 1, "axial")
        with patch("rapidpy_common.adwin_af.time.sleep") as sleep:
            controller.run_ramp(request)
        self.assertEqual(sleep.call_args_list, [call(0.3), call(0.3), call(0.1), call(0.2),
                                               call(0.3), call(0.2), call(0.3)])
        controller.set_par.assert_any_call(33, 3)
        cfg.af_demag.ramp_dac_chan = 2
        native = Mock()
        native.test_version.return_value = 1
        adapter = AfDemagBackendAdapter(cfg.af_demag, controller=native)
        with self.assertRaisesRegex(RuntimeError, "DAC 1"):
            adapter._run_protected_ramp(request)
        native.run_ramp.assert_not_called()
