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

    def test_old_economic_description_upgraded(self):
        """经济合同旧描述（含「按编码 名称改名」）应自动升级，自定义描述保留。"""
        tmp = Path(tempfile.mkdtemp())
        old_appdata = os.environ.get("APPDATA")
        os.environ["APPDATA"] = str(tmp)
        try:
            from pdfrenamer import config as cfgmod
            cfg = cfgmod.load_config()
            cfg["modes"]["economic"]["description"] = \
                "经济类合同审批单：合同名称、对方单位、中心合同编码，按「编码 名称」改名并生成汇总表"
            cfgmod.save_config(cfg)
            loaded = cfgmod.load_config()
            self.assertEqual(loaded["modes"]["economic"]["description"],
                             MODES["economic"]["description"])
            self.assertNotIn("改名", loaded["modes"]["economic"]["description"])
            # 自定义描述不动
            cfg = cfgmod.load_config()
            cfg["modes"]["economic"]["description"] = "我的自定义说明"
            cfgmod.save_config(cfg)
            self.assertEqual(cfgmod.load_config()["modes"]["economic"]["description"],
                             "我的自定义说明")
        finally:
            if old_appdata is None:
                os.environ.pop("APPDATA", None)
            else:
                os.environ["APPDATA"] = old_appdata

    def test_missing_value_unknown_upgraded(self):
        """缺失值占位符旧值「未知」自动升级为「待核」，用户自定义值保留。"""
        tmp = Path(tempfile.mkdtemp())
        old_appdata = os.environ.get("APPDATA")
        os.environ["APPDATA"] = str(tmp)
        try:
            from pdfrenamer import config as cfgmod
            cfg = cfgmod.load_config()
            cfg["missing_value"] = "未知"
            cfgmod.save_config(cfg)
            self.assertEqual(cfgmod.load_config()["missing_value"], "待核")
            # 自定义占位符不动
            cfg = cfgmod.load_config()
            cfg["missing_value"] = "N/A"
            cfgmod.save_config(cfg)
            self.assertEqual(cfgmod.load_config()["missing_value"], "N/A")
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
