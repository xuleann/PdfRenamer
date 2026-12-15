# -*- coding: utf-8 -*-
"""回归：合同模式显示名改为「劳务/劳动合同」，老配置自动升级。"""
from __future__ import annotations

import json
import os
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from pdfrenamer.presets import MODES


class TestModeLabel(unittest.TestCase):
    def test_contract_label(self):
        self.assertEqual(MODES["contract"]["label"], "劳务/劳动合同")
        # 其它模式不受影响
        self.assertEqual(MODES["paper"]["label"], "论文")
        self.assertEqual(MODES["economic"]["label"], "经济合同")

    def test_old_config_label_upgraded(self):
        tmp = Path(tempfile.mkdtemp())
        old_appdata = os.environ.get("APPDATA")
        os.environ["APPDATA"] = str(tmp)
        try:
            from pdfrenamer import config as cfgmod
            cfg = cfgmod.load_config()
            # 模拟老配置：label 是旧的「合同」
            cfg["modes"]["contract"]["label"] = "合同"
            cfgmod.save_config(cfg)
            loaded = cfgmod.load_config()
            self.assertEqual(loaded["modes"]["contract"]["label"], "劳务/劳动合同")
        finally:
            if old_appdata is None:
                os.environ.pop("APPDATA", None)
            else:
                os.environ["APPDATA"] = old_appdata

    def test_custom_label_kept(self):
        tmp = Path(tempfile.mkdtemp())
        old_appdata = os.environ.get("APPDATA")
        os.environ["APPDATA"] = str(tmp)
        try:
            from pdfrenamer import config as cfgmod
            cfg = cfgmod.load_config()
            cfg["modes"]["contract"]["label"] = "我的合同"
            cfgmod.save_config(cfg)
            loaded = cfgmod.load_config()
            self.assertEqual(loaded["modes"]["contract"]["label"], "我的合同")
        finally:
            if old_appdata is None:
                os.environ.pop("APPDATA", None)
            else:
                os.environ["APPDATA"] = old_appdata


if __name__ == "__main__":
    unittest.main()
