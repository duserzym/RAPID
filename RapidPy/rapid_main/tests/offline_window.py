"""Build RAPID main's window for tests without opening any instrument.

MainWindow() loads RAPID_CONFIG and, unless that config is No-Comm, builds
live diagnostic backends (vacuum, IRM/ARM and AF on the ADwin, SQUID...).
The runner's RAPID_CONFIG is shared by the whole suite, so a module that
relied on it passed only when an earlier module had saved a No-Comm config;
run alone it made the hardware guard block adwin64.dll.  Tests that need a
hardware-mode window inject fakes or set ``config.general.nocomm`` after
construction, as before.
"""
from unittest.mock import patch

from rapid_main.config import AppConfig


def offline_config() -> AppConfig:
    config = AppConfig()
    config.general.nocomm = True
    return config


def offline_main_window(window_type=None):
    if window_type is None:
        from rapid_main.app import MainWindow as window_type
    with patch.object(AppConfig, 'load', return_value=offline_config()):
        return window_type()
