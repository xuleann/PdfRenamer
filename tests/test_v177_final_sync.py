# -*- coding: utf-8 -*-
"""V1.7.7 回归：final 必须以复核表为权威源，同步用户在前面批次改过的复核值。"""
from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from pdfrenamer.excel import (FILE_NAME, FINAL_FILE_NAME, ExcelWriter,
                              result_col_name, update_excel_after_rename,
                              write_final_excel)

FIELDS = ["乙方", "身份证号", "用工部门"]
NAMES = ["合同类型"] + FIELDS
SHEET = "合同汇总"


def make_row(orig, new, name, label="合同"):
    r = {
        "模式": label, "原文件名": orig, "新文件名": new, "合同类型": "劳动合同",
        "提取状态": "完整", "缺失字段": "", "PDF 类型": label,
    }
    for f in FIELDS:
        r[result_col_name(f)] = {"乙方": name, "身份证号": "110", "用工部门": "财务室"}[f]
        r[f + "（识别结果）"] = ""
    return r


class TestFinalSyncWithReview(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="pdfr_finalsync_"))

    def _write_review(self, rows):
        w = ExcelWriter(self.tmp, "contract", SHEET, "合同", NAMES, "未知", "append")
        w.prepare()
        for r in rows:
            w.append_row(r)   # 不嵌图，本测试只关心文字值同步
        w.finish()

    def test_review_edits_propagate_to_final_on_later_batch(self):
        # 第一批：复核表 1 行（乙方=张三），改名写回新文件名，出 final
        self._write_review([make_row("a.pdf", "劳动合同_01_张三.pdf", "张三")])
        update_excel_after_rename(self.tmp / FILE_NAME, SHEET,
                                  {"a.pdf": "劳动合同_01_张三.pdf"})
        write_final_excel(self.tmp, [], [], sheet_name=SHEET, mode_label="合同",
                          field_names=NAMES)
        wb = load_workbook(self.tmp / FINAL_FILE_NAME)
        ws = wb[SHEET]
        hdr = [c.value for c in ws[1]]
        self.assertEqual(ws.cell(row=2, column=hdr.index("乙方") + 1).value, "张三")
        wb.close()

        # 用户在复核表把第一批的乙方改成「张三丰」
        wb = load_workbook(self.tmp / FILE_NAME)
        ws = wb[SHEET]
        hdr = [c.value for c in ws[1]]
        ws.cell(row=2, column=hdr.index(result_col_name("乙方")) + 1, value="张三丰")
        wb.save(self.tmp / FILE_NAME)
        wb.close()

        # 第二批：复核表追加 1 行（李四），改名出 final
        w = ExcelWriter(self.tmp, "contract", SHEET, "合同", NAMES, "未知", "append")
        w.prepare()
        w.append_row(make_row("b.pdf", "劳动合同_02_李四.pdf", "李四"))
        w.finish()
        update_excel_after_rename(self.tmp / FILE_NAME, SHEET,
                                  {"b.pdf": "劳动合同_02_李四.pdf"})
        write_final_excel(self.tmp, [], [], sheet_name=SHEET, mode_label="合同",
                          field_names=NAMES)

        wb = load_workbook(self.tmp / FINAL_FILE_NAME)
        ws = wb[SHEET]
        hdr = [c.value for c in ws[1]]
        by_name = {ws.cell(row=i, column=1).value: i for i in range(2, ws.max_row + 1)}
        self.assertEqual(ws.max_row, 3, "两批各一行")  # 表头 + 2
        row_a = by_name["劳动合同_01_张三.pdf"]
        row_b = by_name["劳动合同_02_李四.pdf"]
        self.assertEqual(ws.cell(row=row_a, column=hdr.index("乙方") + 1).value, "张三丰",
                         "前一批在复核表改过的乙方值必须同步到新 final")
        self.assertEqual(ws.cell(row=row_b, column=hdr.index("乙方") + 1).value, "李四")
        self.assertEqual(len(list(self.tmp.glob(FINAL_FILE_NAME))), 1, "始终只有一份 final")
        wb.close()


if __name__ == "__main__":
    unittest.main()
