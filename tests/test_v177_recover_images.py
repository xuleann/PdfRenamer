# -*- coding: utf-8 -*-
"""V1.7.7 回归：Excel 占用恢复后，手写原图应像正常扫描一样全部补齐。"""
from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from pdfrenamer.excel import _recover_field_images, result_col_name  # noqa: E402

SIX = ["乙方", "身份证号", "开始日期", "结束日期", "签订日期", "用工部门"]


class TestRecoverImages(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="pdfr_recovimg_"))
        # 造一个占位 PDF，_recover_field_images 只用它判断存在性，截图被 mock
        (self.tmp / "a.pdf").write_bytes(b"%PDF-1.4 fake")

    def test_recover_requests_all_fields_not_only_suspicious(self):
        """关键回归：值正常的字段也必须截图（旧逻辑只截可疑字段导致图片大量缺失）。"""
        row = {
            "原文件名": "a.pdf", "新文件名": "劳动合同_01_张三.pdf",
            result_col_name("乙方"): "张三",            # 正常值
            result_col_name("身份证号"): "110101199001011234",  # 正常值
            result_col_name("开始日期"): "2023-01-01",  # 正常值
            result_col_name("结束日期"): "2026-01-01",
            result_col_name("签订日期"): "2023-01-01",
            result_col_name("用工部门"): "财务室",      # 正常值
        }
        seen = {}

        def fake_crop(path, fields, **kwargs):
            seen["fields"] = list(fields)
            seen["kwargs"] = kwargs
            return {f: b"img" for f in fields}

        with patch("pdfrenamer.extractor.field_crop.crop_field_images", side_effect=fake_crop), \
             patch("pdfrenamer.extractor.ocr_rapid.find_contract_start_page", return_value=0), \
             patch("pdfrenamer.extractor.ocr_rapid.rapid_available", return_value=False):
            got = _recover_field_images(self.tmp, row, SIX, "未知")

        self.assertEqual(set(seen.get("fields", [])), set(SIX),
                         "恢复时应请求全部六字段截图，而不是只截可疑字段")
        self.assertEqual(set(got), set(SIX))
        # 页限定参数应与正常扫描一致
        kw = seen.get("kwargs", {})
        self.assertEqual(kw.get("field_pages", {}).get("乙方"), [0])
        self.assertEqual(kw.get("field_pages", {}).get("签订日期"), [-1])


if __name__ == "__main__":
    unittest.main()
