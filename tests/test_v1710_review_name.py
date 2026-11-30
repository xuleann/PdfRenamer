# -*- coding: utf-8 -*-
"""回归：复核值三重匹配 + final 文件名一致性校正（xxN/错字→复核姓名）。"""
from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path
from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from pdfrenamer.excel import (FILE_NAME, FINAL_FILE_NAME, result_col_name,
                              read_reviewed_rows, read_reviewed_values,
                              write_final_excel, _recalc_name_person)

SHEET = "合同汇总"
FIELDS = ["合同类型", "乙方"]
NAMES = ["合同类型", "乙方"]
TPL = "{合同类型}_{签订年份}_{序号}_{乙方}"


class TestRecalcName(unittest.TestCase):
    def test_recalc_xxN_and_wrong_char(self):
        self.assertEqual(_recalc_name_person("劳动合同_2019_01_xx1.pdf", TPL, "石萌萌"),
                         "劳动合同_2019_01_石萌萌.pdf")
        self.assertEqual(_recalc_name_person("劳动合同_2019_02_未知.pdf", TPL, "韦志勇"),
                         "劳动合同_2019_02_韦志勇.pdf")
        # 错字也能修正
        self.assertEqual(_recalc_name_person("劳动合同_2019_04_通律包.pdf", TPL, "许桂艳"),
                         "劳动合同_2019_04_许桂艳.pdf")

    def test_no_recalc_without_trust(self):
        # 乙方占位/空 → 不替换
        self.assertEqual(_recalc_name_person("劳动合同_2019_01_xx1.pdf", TPL, "xx1"),
                         "劳动合同_2019_01_xx1.pdf")
        self.assertEqual(_recalc_name_person("劳动合同_2019_01_xx1.pdf", TPL, ""),
                         "劳动合同_2019_01_xx1.pdf")


class TestReadReviewedRows(unittest.TestCase):
    def test_read_by_new_name(self):
        d = Path(tempfile.mkdtemp())
        wb = Workbook(); ws = wb.active; ws.title = SHEET
        ws.append(["模式", "原文件名", "新文件名", result_col_name("乙方"), "PDF 类型"])
        ws.append(["合同", "原始扫描名.pdf", "劳动合同_2019_02_xx1.pdf", "石萌萌", "合同"])
        wb.save(d / FILE_NAME); wb.close()
        rows = read_reviewed_rows(d / FILE_NAME, SHEET, ["乙方"])
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["原文件名"], "原始扫描名.pdf")
        self.assertEqual(rows[0]["新文件名"], "劳动合同_2019_02_xx1.pdf")
        self.assertEqual(rows[0]["fields"]["乙方"], "石萌萌")
        # 旧函数仍只按原文件名索引（验证根因）
        rv = read_reviewed_values(d / FILE_NAME, SHEET, ["乙方"])
        self.assertNotIn("劳动合同_2019_02_xx1.pdf", rv)


class TestFinalConsistency(unittest.TestCase):
    def test_final_fixes_xxN_name(self):
        d = Path(tempfile.mkdtemp())
        wb = Workbook(); ws = wb.active; ws.title = SHEET
        ws.append(["模式", "原文件名", "新文件名", result_col_name("合同类型"),
                   result_col_name("乙方"), "处理时间", "PDF 类型"])
        ws.append(["合同", "原始.pdf", "劳动合同_2019_02_xx1.pdf", "劳动合同",
                   "石萌萌", "2026-01-01", "合同"])
        wb.save(d / FILE_NAME); wb.close()
        out = write_final_excel(d, [], [], sheet_name=SHEET, mode_label="合同",
                                field_names=NAMES, template=TPL)
        wb = load_workbook(out); ws = wb[SHEET]
        self.assertEqual(ws.cell(row=2, column=1).value, "劳动合同_2019_02_石萌萌.pdf")
        self.assertNotIn("xx1", ws.cell(row=2, column=1).value)
        wb.close()

    def test_final_fixes_wrong_char(self):
        d = Path(tempfile.mkdtemp())
        wb = Workbook(); ws = wb.active; ws.title = SHEET
        ws.append(["模式", "原文件名", "新文件名", result_col_name("合同类型"),
                   result_col_name("乙方"), "处理时间", "PDF 类型"])
        ws.append(["合同", "原始.pdf", "劳动合同_2019_04_通律包.pdf", "劳动合同",
                   "许桂艳", "2026-01-01", "合同"])
        wb.save(d / FILE_NAME); wb.close()
        out = write_final_excel(d, [], [], sheet_name=SHEET, mode_label="合同",
                                field_names=NAMES, template=TPL)
        wb = load_workbook(out); ws = wb[SHEET]
        self.assertEqual(ws.cell(row=2, column=1).value, "劳动合同_2019_04_许桂艳.pdf")
        wb.close()


class TestFinalFormatV1711(unittest.TestCase):
    def test_new_columns_and_term(self):
        """v1.7.11：合同名+字段，起止合并为期限（X 至 Y），表头全绿。"""
        d = Path(tempfile.mkdtemp())
        from pdfrenamer.excel import result_col_name
        full = ["合同类型", "乙方", "身份证号", "开始日期", "结束日期", "签订日期", "用工部门"]
        wb = Workbook(); ws = wb.active; ws.title = SHEET
        ws.append(["模式", "原文件名", "新文件名",
                   result_col_name("合同类型"), result_col_name("乙方"),
                   result_col_name("身份证号"), result_col_name("开始日期"),
                   result_col_name("结束日期"), result_col_name("签订日期"),
                   result_col_name("用工部门"), "处理时间", "PDF 类型"])
        ws.append(["合同", "原始.pdf", "劳动合同_2019_01_张艳东.pdf", "劳动合同",
                   "张艳东", "132623198106180527", "2019-01-01", "2019-12-31",
                   "2019-01-01", "办公室", "2026-01-01", "合同"])
        wb.save(d / FILE_NAME); wb.close()
        out = write_final_excel(d, [], [], sheet_name=SHEET, mode_label="合同",
                                field_names=full, template=TPL)
        wb = load_workbook(out); ws = wb[SHEET]
        header = [c.value for c in ws[1]]
        self.assertEqual(header, ["合同名", "合同类型", "乙方", "身份证号", "期限",
                                  "签订日期", "用工部门"])
        row = [c.value for c in ws[2]]
        self.assertEqual(row[header.index("合同名")], "劳动合同_2019_01_张艳东.pdf")
        self.assertEqual(row[header.index("期限")], "2019-01-01 至 2019-12-31")
        self.assertEqual(row[header.index("签订日期")], "2019-01-01")
        for col in range(1, len(header) + 1):
            self.assertEqual(ws.cell(row=1, column=col).fill.fgColor.rgb[-6:], "E2EFDA")
        wb.close()


if __name__ == "__main__":
    unittest.main()
