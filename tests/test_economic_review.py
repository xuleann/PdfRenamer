# -*- coding: utf-8 -*-
"""V1.8.4 经济合同：复核表 → 复核 → 汇总表（全程不改名）全流程测试。"""
from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from openpyxl import load_workbook

from pdfrenamer.economic import (ECONOMIC_REVIEW_NAME, ECONOMIC_SHEET,
                                 ECONOMIC_FILE_NAME, ECONOMIC_HEADER)
from pdfrenamer.excel import (write_economic_review, read_economic_reviewed,
                              write_economic_summary)
from pdfrenamer.models import ExtractResult, FieldResult, DOC_OK, ST_OK


def _result(name, code, title, party, pages):
    r = ExtractResult(name, name, "economic", doc_status=DOC_OK)
    r.fields = {
        "中心合同编码": FieldResult("中心合同编码", code, code, ST_OK),
        "合同名称": FieldResult("合同名称", title, title, ST_OK),
        "对方单位": FieldResult("对方单位", party, party, ST_OK),
        "页数": FieldResult("页数", pages, pages, ST_OK),
    }
    return r


class TestEconomicReviewFlow(unittest.TestCase):
    def setUp(self):
        self.d = Path(tempfile.mkdtemp())
        self.results = [
            _result("a0031.pdf", "26-HT-131", "草坪更换工程施工合同",
                    "上梅苑（北京）园林科技有限公司", "13"),
            _result("a0032.pdf", "26-HT-26", "院内集水坑修复工程施工合同",
                    "北京施图美达装饰工程有限公司", "1"),
            _result("a0033.pdf", "26-HT-14", "行政楼维修改造工程合同",
                    "北京金晟源建筑工程有限公司", "1"),
        ]

    def test_review_table_columns_and_order(self):
        out = write_economic_review(self.d, self.results)
        self.assertEqual(out.name, ECONOMIC_REVIEW_NAME)
        wb = load_workbook(out)
        ws = wb[ECONOMIC_SHEET]
        header = [c.value for c in ws[1]]
        self.assertEqual(header[:2], ["件号", "文件名"])
        for f in ("合同编码", "合同名称", "甲方", "乙方"):
            self.assertIn(f + "（复核）", header)
            self.assertIn(f + "（识别结果）", header)
        self.assertEqual(header[-1], "原文件名")
        self.assertTrue(ws.column_dimensions["O"].hidden)
        # v1.8.4：文件名列填原文件名（不改名）
        ni = header.index("文件名") + 1
        self.assertEqual(ws.cell(row=2, column=ni).value, "a0033.pdf")
        # 按编码升序：14 < 26 < 131
        names = [ws.cell(row=r, column=15).value for r in range(2, 5)]
        self.assertEqual(names, ["a0033.pdf", "a0032.pdf", "a0031.pdf"])
        wb.close()

    def test_read_reviewed(self):
        write_economic_review(self.d, self.results)
        wb = load_workbook(self.d / ECONOMIC_REVIEW_NAME)
        ws = wb[ECONOMIC_SHEET]
        hdr = [c.value for c in ws[1]]
        bi = hdr.index("乙方（复核）") + 1
        ki = hdr.index("原文件名") + 1
        for row in range(2, ws.max_row + 1):
            if ws.cell(row=row, column=ki).value == "a0031.pdf":
                ws.cell(row=row, column=bi).value = "上海苑（北京）园林科技有限公司"
        wb.save(self.d / ECONOMIC_REVIEW_NAME)
        wb.close()
        rv = read_economic_reviewed(self.d / ECONOMIC_REVIEW_NAME)
        self.assertEqual(rv["a0031.pdf"]["乙方"], "上海苑（北京）园林科技有限公司")

    def test_summary_normalizes_legacy_code(self):
        # 旧复核表残留 01-HT-6 / 11-HT-1 等错误年份，导出汇总表时统一归一化为 26-HT-N
        old = _result("a0031.pdf", "01-HT-6", "草坪更换工程施工合同",
                      "上梅苑（北京）园林科技有限公司", "13")
        write_economic_review(self.d, [old])
        out = write_economic_summary(self.d, [old])
        rows = list(load_workbook(out).active.iter_rows(values_only=True))
        self.assertEqual(rows[1][2], "26-HT-6")

    def test_summary_bad_code_falls_back_to_placeholder(self):
        """复核表填了无法归一化的乱码，汇总表回落为占位符，不出现非标准格式/未知。"""
        old = _result("a0031.pdf", "见附件/待定", "草坪更换工程施工合同",
                      "某公司", "13")
        write_economic_review(self.d, [old])
        out = write_economic_summary(self.d, [old], missing_value="待核")
        rows = list(load_workbook(out).active.iter_rows(values_only=True))
        self.assertEqual(rows[1][2], "待核")

    def test_summary_uses_reviewed_and_sorts(self):
        write_economic_review(self.d, self.results)
        # 改复核表：把 a0031 合同名称改掉、乙方改掉
        wb = load_workbook(self.d / ECONOMIC_REVIEW_NAME)
        ws = wb[ECONOMIC_SHEET]
        hdr = [c.value for c in ws[1]]
        ki = hdr.index("原文件名") + 1
        for row in range(2, ws.max_row + 1):
            if ws.cell(row=row, column=ki).value == "a0031.pdf":
                ws.cell(row=row, column=hdr.index("合同名称（复核）") + 1).value = "草坪更换工程（已复核）"
                ws.cell(row=row, column=hdr.index("乙方（复核）") + 1).value = "上海苑公司"
        wb.save(self.d / ECONOMIC_REVIEW_NAME)
        wb.close()
        out = write_economic_summary(self.d, self.results)
        wb = load_workbook(out)
        ws = wb.active
        self.assertEqual([c.value for c in ws[1]], ECONOMIC_HEADER)
        rows = [[c.value for c in ws[r]] for r in range(2, 5)]
        # 件号 1,2,3；按文件名数字升序 a0031/a0032/a0033（非合同编号）
        self.assertEqual([r[0] for r in rows], [1, 2, 3])
        self.assertEqual([r[1] for r in rows], ["a0031", "a0032", "a0033"])
        self.assertEqual([r[2] for r in rows], ["26-HT-131", "26-HT-26", "26-HT-14"])
        # 汇总表文件名列 = 原文件名去 .pdf；其它字段用复核值
        first = rows[0]
        self.assertEqual(first[1], "a0031")
        self.assertEqual(first[3], "草坪更换工程（已复核）")
        self.assertEqual(first[5], "上海苑公司")
        # 表头统一同色
        colors = {ws.cell(row=1, column=c).fill.fgColor.rgb for c in range(1, 11)}
        self.assertEqual(len(colors), 1)
        wb.close()


if __name__ == "__main__":
    unittest.main()
