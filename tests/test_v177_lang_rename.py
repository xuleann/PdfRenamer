# -*- coding: utf-8 -*-
"""V1.7.7 回归：部门 OCR 漏检时的截图兜底 + 二次改名重定位 + 幂等。"""
from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from pdfrenamer.excel import read_current_filenames, update_excel_after_rename
from pdfrenamer.renamer import RenameEngine
from pdfrenamer.extractor.field_crop import crop_field_images


class TestDeptCropFallback(unittest.TestCase):
    def test_dept_crop_when_ocr_misses_anchor(self):
        """部门行被 OCR 整行漏检时，仍能从第二条~第三条区域截到图。"""
        sample = Path(__file__).resolve().parents[1] / "samples" / "user" / "Test" / "劳动合同_2025_01_郎小龙.pdf"
        if not sample.exists():
            self.skipTest("本机无郎小龙样本")
        from pdfrenamer.extractor.ocr_rapid import clear_page_cache
        clear_page_cache()
        imgs = crop_field_images(str(sample), ["用工部门"],
                                 field_pages={"用工部门": [0, 1]}, start_page=0)
        self.assertIn("用工部门", imgs, "部门截图不应因 OCR 漏检而为空")
        self.assertGreater(len(imgs["用工部门"]), 1000)


class TestRenameRelocate(unittest.TestCase):
    def test_read_current_filenames(self):
        d = Path(tempfile.mkdtemp())
        from pdfrenamer.excel import ExcelWriter
        w = ExcelWriter(d, "contract", "合同汇总", "合同", ["乙方"], "未知", "overwrite")
        w.prepare()
        w.append_row({"模式": "合同", "原文件名": "原名字.pdf", "新文件名": "原名字.pdf",
                      "乙方（复核）": "张三", "乙方（识别结果）": ""})
        w.finish()
        update_excel_after_rename(d / "信息汇总.xlsx", "合同汇总", {"原名字.pdf": "新名字.pdf"})
        cur = read_current_filenames(d / "信息汇总.xlsx", "合同汇总")
        self.assertEqual(cur.get("原名字.pdf"), "新名字.pdf")

    def test_execute_idempotent_same_path(self):
        """二次改名目标==当前文件 → unchanged，不报「目标已占用」假失败。"""
        from pdfrenamer.models import RenameRecord
        d = Path(tempfile.mkdtemp())
        f = d / "劳动合同_01_张三.pdf"
        f.write_bytes(b"x")
        rec = RenameRecord(str(f), str(f), f.name, f.name, "planned")
        ren = RenameEngine("{乙方}", "未知", 200)
        ren.execute([rec])
        self.assertEqual(rec.status, "unchanged")


if __name__ == "__main__":
    unittest.main()
