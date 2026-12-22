"""1.0.6 免激活启动的回归：入口不再走授权校验，菜单不再有许可证状态。"""
from __future__ import annotations

import inspect
import unittest
from unittest.mock import MagicMock, patch

import main
from src import __version__
from src.gui.main_window import MainWindow


class NoActivationGate(unittest.TestCase):
    def test_version_106(self):
        self.assertEqual(__version__, "1.0.6")

    def test_entry_has_no_activation_gate(self):
        src = inspect.getsource(main)
        self.assertNotIn("check_license", src)
        self.assertNotIn("LicenseDialog", src)
        self.assertNotIn("from src.utils import license", src)

    def test_main_starts_without_license_check(self):
        fake_app = MagicMock()
        fake_app.exec.return_value = 0
        fake_window = MagicMock()
        with patch.object(main, "QApplication", return_value=fake_app), \
             patch.object(main, "MainWindow", return_value=fake_window), \
             patch.object(main, "apply_theme"), \
             patch.object(main, "_set_macos_process_name"), \
             patch.object(main, "_parse_cli_args", return_value=(None, None, None)), \
             patch.object(main, "QTimer") as timer, \
             patch("src.utils.license.check_license", side_effect=AssertionError("must not check license")):
            self.assertEqual(main.main(), 0)
            fake_window.show.assert_called_once()
            self.assertTrue(timer.singleShot.called)

    def test_no_license_menu(self):
        src = inspect.getsource(MainWindow)
        self.assertNotIn("action_license", src)
        self.assertNotIn("show_license_status", src)
        self.assertNotIn("许可证状态", src)


if __name__ == "__main__":
    unittest.main()
