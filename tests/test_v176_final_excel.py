# -*- coding: utf-8 -*-
"""V1.7.6 测试：改名后输出的最终表（纯文字、无图片、各标签一列）。"""
from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from pdfrenamer.excel import (FINAL_FILE_NAME, _final_columns, image_col_name,
                              result_col_name, write_final_excel)
from pdfrenamer.models import (DOC_OK, ST_MANUAL, ST_OK, ExtractResult,
                               FieldResult, RenameRecord)

FIELDS = ["乙方", "身份证号", "开始日期", "结束日期", "签订日期", "用工部门"]
NAMES = ["合同类型"] + FIELDS


def _result(name="a.pdf"):
    r = ExtractResult("a.pdf", name, "contract")
    r.doc_status = DOC_OK
    for f in FIELDS:
        r.fields[f] = FieldResult(f, "值-" + f, "值-" + f, ST_OK)
    # 模拟人工复核后的最终值
    r.fields["乙方"] = FieldResult("乙方", "张三", "张三", ST_MANUAL, "人工复核")
    return r


class TestFinalExcel(unittest.TestCase):
    def test_final_header_no_images_single_column(self):
        d = Path(tempfile.mkdtemp())
        r = _result()
        rec = RenameRecord("a.pdf", "劳动合同_01_张三.pdf", "a.pdf",
                           "劳动合同_01_张三.pdf", "done")
        out = write_final_excel(d, [r], [rec], sheet_name="合同汇总",
                                mode_label="合同", field_names=NAMES)
        self.assertIsNotNone(out)
        self.assertEqual(out.name, FINAL_FILE_NAME)
        wb = load_workbook(out)
        ws = wb["合同汇总"]
        header = [c.value for c in ws[1]]
        # v1.7.11 新格式：合同名 + 字段（起止合并为期限），无处理时间/PDF类型
        self.assertEqual(header, _final_columns(NAMES))
        self.assertIn("合同名", header)
        self.assertIn("期限", header)
        self.assertNotIn("开始日期", header)
        self.assertNotIn("结束日期", header)
        self.assertNotIn("处理时间", header)
        self.assertNotIn("PDF 类型", header)
        for gone in ("模式", "原文件名", "提取状态", "缺失字段", "备注"):
            self.assertNotIn(gone, header, "最终表不应含「" + gone + "」列")
        self.assertEqual(len(ws._images), 0, "最终表不含任何图片")
        row2 = [c.value for c in ws[2]]
        self.assertEqual(row2[0], "劳动合同_01_张三.pdf")
        self.assertEqual(row2[header.index("乙方")], "张三")
        # 表头统一浅绿色；列宽/行高已设置
        for col in range(1, len(header) + 1):
            self.assertEqual(ws.cell(row=1, column=col).fill.fgColor.rgb[-6:], "E2EFDA")
        self.assertGreater(ws.row_dimensions[1].height, 0)
        wb.close()

    def test_final_skipped_keeps_original(self):
        d = Path(tempfile.mkdtemp())
        r = _result("b.pdf")
        rec = RenameRecord("b.pdf", "b.pdf", "b.pdf", "b.pdf", "skipped", "非合同")
        out = write_final_excel(d, [r], [rec], sheet_name="合同汇总",
                                mode_label="合同", field_names=NAMES)
        wb = load_workbook(out)
        ws = wb["合同汇总"]
        self.assertEqual(ws.cell(row=2, column=1).value, "（未改名）")
        wb.close()

    def test_final_missing_value(self):
        d = Path(tempfile.mkdtemp())
        r = _result("c.pdf")
        r.fields.pop("身份证号")   # 完全缺失
        rec = RenameRecord("c.pdf", "c.pdf", "c.pdf", "c.pdf", "done")
        out = write_final_excel(d, [r], [rec], sheet_name="合同汇总",
                                mode_label="合同", field_names=NAMES)
        wb = load_workbook(out)
        ws = wb["合同汇总"]
        header = [c.value for c in ws[1]]
        self.assertEqual(ws.cell(row=2, column=header.index("身份证号") + 1).value, "未知")
        wb.close()


class TestFinalExcelAppend(unittest.TestCase):
    def test_append_across_batches(self):
        """多次检测/改名：始终只有一份 final 表，后续行追加进去。"""
        d = Path(tempfile.mkdtemp())
        r1 = _result("first.pdf")
        rec1 = RenameRecord("first.pdf", "劳动合同_01_甲.pdf", "first.pdf",
                            "劳动合同_01_甲.pdf", "done")
        out1 = write_final_excel(d, [r1], [rec1], sheet_name="合同汇总",
                                 mode_label="合同", field_names=NAMES)
        # 第二批：不同文件
        r2 = _result("second.pdf")
        rec2 = RenameRecord("second.pdf", "劳动合同_02_乙.pdf", "second.pdf",
                            "劳动合同_02_乙.pdf", "done")
        out2 = write_final_excel(d, [r2], [rec2], sheet_name="合同汇总",
                                 mode_label="合同", field_names=NAMES)
        self.assertEqual(out1, out2)
        self.assertEqual(out2.name, FINAL_FILE_NAME)
        wb = load_workbook(out2)
        ws = wb["合同汇总"]
        self.assertEqual(ws.max_row, 3, "表头 1 行 + 两批各 1 行")
        names = [ws.cell(row=i, column=1).value for i in (2, 3)]
        self.assertIn("劳动合同_01_甲.pdf", names)
        self.assertIn("劳动合同_02_乙.pdf", names)
        wb.close()

    def test_same_batch_not_duplicated(self):
        """同一批重复改名不会刷出重复行（按原文件名+新文件名去重）。"""
        d = Path(tempfile.mkdtemp())
        r = _result("dup.pdf")
        rec = RenameRecord("dup.pdf", "劳动合同_01_张三.pdf", "dup.pdf",
                           "劳动合同_01_张三.pdf", "done")
        write_final_excel(d, [r], [rec], sheet_name="合同汇总",
                          mode_label="合同", field_names=NAMES)
        write_final_excel(d, [r], [rec], sheet_name="合同汇总",
                          mode_label="合同", field_names=NAMES)
        wb = load_workbook(d / FINAL_FILE_NAME)
        ws = wb["合同汇总"]
        self.assertEqual(ws.max_row, 2, "重复执行不应产生第二行")
        wb.close()


if __name__ == "__main__":
    unittest.main()
