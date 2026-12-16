# -*- coding: utf-8 -*-
"""V1.8.0 经济类合同：字段定位 / 编码归一化 / 汇总表输出 测试。"""
from __future__ import annotations

import shutil
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from openpyxl import Workbook, load_workbook  # noqa: E402

from pdfrenamer.economic import (ECONOMIC_HEADER, ECONOMIC_PARTY_A,  # noqa: E402
                                 _row_value, _scan_code_from_pairs,
                                 _scan_code_from_text, extract_economic,
                                 normalize_contract_code)
from pdfrenamer.engine import ExtractEngine  # noqa: E402
from pdfrenamer.excel import _econ_fname_sort_key  # noqa: E402
from pdfrenamer.excel import write_economic_summary  # noqa: E402
from pdfrenamer.models import ExtractResult, FieldResult, RenameRecord, DOC_OK  # noqa: E402
from pdfrenamer.presets import MODE_ECONOMIC, MODES  # noqa: E402
from pdfrenamer.renamer import RenameEngine  # noqa: E402

SAMPLES = Path(r"D:/研究生/pdf识别/经济类合同(1)")


def _sample(stem: str) -> Path:
    """样本可能已被本工具改名为「编码 名称.pdf」，按原文件名或编码兜底查找。"""
    direct = SAMPLES / f"{stem}.pdf"
    if direct.exists():
        return direct
    prefix = {"a0031": "26-HT-131", "a0032": "26-HT-26", "a0033": "26-HT-14"}.get(stem, "")
    if prefix and SAMPLES.is_dir():
        for p in SAMPLES.glob(f"{prefix}*.pdf"):
            return p
    return direct


class CodeNormTests(unittest.TestCase):
    def test_normalize(self):
        self.assertEqual(normalize_contract_code("26-HHT-131"), "26-HT-131")
        self.assertEqual(normalize_contract_code("26-HT-26"), "26-HT-26")
        self.assertEqual(normalize_contract_code("26 - HT — 14"), "26-HT-14")
        self.assertEqual(normalize_contract_code("26HT131"), "26-HT-131")
        self.assertEqual(normalize_contract_code("26-HTT-2O"), "26-HT-20")
        self.assertEqual(normalize_contract_code("乱码"), "")
        # 年份恒为 26：OCR 把「26」认成 11 / 2G / 99 等一律强制回 26
        self.assertEqual(normalize_contract_code("11-HT-14"), "26-HT-14")
        self.assertEqual(normalize_contract_code("11-HHT-131"), "26-HT-131")
        self.assertEqual(normalize_contract_code("2G-HT-26"), "26-HT-26")
        self.assertEqual(normalize_contract_code("16-HT-l3l"), "26-HT-131")
        self.assertEqual(normalize_contract_code("99-HT-O8"), "26-HT-8")
        self.assertEqual(normalize_contract_code("2026-HT-12"), "26-HT-12")
        # HT 被认成 H1（数字1）也要救回，且不能把序号首位 1 吃掉
        self.assertEqual(normalize_contract_code("26-H1-33"), "26-HT-33")
        self.assertEqual(normalize_contract_code("2G-H1-33"), "26-HT-33")
        self.assertEqual(normalize_contract_code("26 HT 131"), "26-HT-131")
        self.assertEqual(normalize_contract_code("２６－ＨＴ－１３１"), "26-HT-131")

    def test_scan_code_fallback(self):
        # 标签误识（码→号）仍能定位
        pairs = [("中心合同编号", (10, 100, 120, 130)),
                 ("26-H1-47", (150, 102, 220, 128)),
                 ("合同存档", (240, 100, 320, 130))]
        self.assertEqual(_row_value(pairs, ("中心合同编码",),
                                    ("合同存档", "含审核附件", "份经办人")),
                         "26-H1-47")
        # 标签完全没认出来：整页行文本兜底仍找到编码
        bare = [("26-H1-33", (110, 2, 200, 24)),
                ("合同存档", (210, 0, 280, 20))]
        self.assertEqual(_scan_code_from_pairs(bare), "26-HT-33")
        self.assertEqual(_scan_code_from_text("中心合同编码 26-H1-33 合同存档 份"),
                         "26-HT-33")
        # 无关正文不误抓
        self.assertEqual(_scan_code_from_text("这是一段没有编码的正文"), "")
        self.assertEqual(
            _scan_code_from_text("根据HT-2026年3月的情况，本公司这是一段很长的正文不会被误抓"),
            "")


class RowValueTests(unittest.TestCase):
    def test_same_row_cell(self):
        pairs = [
            ("合同名称", (207, 466, 348, 516)),
            ("草坪更换工程施工合同", (592, 473, 918, 516)),
            ("文本页数", (1166, 471, 1306, 520)),
            ("12页", (1374, 471, 1465, 524)),
            ("对方单位", (203, 560, 347, 609)),
            ("上梅苑（北京）", (508, 563, 800, 608)),
            ("园林科技有限公司", (810, 563, 999, 608)),
        ]
        self.assertEqual(_row_value(pairs, ("合同名称",), ("文本页数",)),
                         "草坪更换工程施工合同")
        self.assertEqual(_row_value(pairs, ("对方单位",), ("拟盖章份数",)),
                         "上梅苑（北京）园林科技有限公司")


class ExtractFallbackTests(unittest.TestCase):
    """V1.8.4 兜底：文本层残缺仍走 OCR；标签没认出时整页找编码。"""

    SAMPLE = ROOT / "samples" / "经济类合同" / "a0031.pdf"

    def _pairs(self, with_label=True):
        ps = [
            ("合同名称", (200, 460, 348, 516)),
            ("草坪更换工程施工合同", (592, 470, 918, 516)),
            ("文本页数", (1166, 470, 1306, 520)),
            ("对方单位", (200, 560, 347, 609)),
            ("上梅苑（北京）园林科技有限公司", (508, 563, 999, 608)),
            ("拟盖章份数", (1160, 560, 1310, 610)),
            ("合同存档", (800, 650, 900, 700)),
            ("份", (950, 650, 990, 700)),
        ]
        if with_label:
            ps += [("中心合同编号", (200, 650, 348, 700)),
                   ("26-H1-131", (500, 650, 650, 700))]
        else:
            ps += [("26-H1-131", (500, 650, 650, 700))]
        return ps

    def _run(self, with_label=True):
        from unittest.mock import patch
        with patch("pdfrenamer.economic._words_from_text_layer",
                   return_value=[("扫描水印", (1, 1, 50, 20))]), \
             patch("pdfrenamer.extractor.ocr_rapid.rapid_locate_words",
                   return_value=(None, self._pairs(with_label))) as m_ocr:
            out = extract_economic(str(self.SAMPLE))
        return out, m_ocr

    @unittest.skipUnless(SAMPLE.exists(), "缺少仓库内经济合同样本")
    def test_ocr_fallback_and_fuzzy_label(self):
        out, m_ocr = self._run(with_label=True)
        self.assertTrue(m_ocr.called)
        self.assertEqual(out["中心合同编码"], "26-HT-131")
        self.assertEqual(out["合同名称"], "草坪更换工程施工合同")
        self.assertEqual(out["_doc_status"], "ok")

    @unittest.skipUnless(SAMPLE.exists(), "缺少仓库内经济合同样本")
    def test_code_found_without_code_label(self):
        out, _m = self._run(with_label=False)
        # 编码标签完全没识别出来，也靠整页行文本兜底找回
        self.assertEqual(out["中心合同编码"], "26-HT-131")

    @unittest.skipUnless(SAMPLE.exists(), "缺少仓库内经济合同样本")
    def test_crop_ocr_recover_handwriting(self):
        from unittest.mock import patch
        from PIL import Image
        # 标签认出来了，但整页 OCR 没给出编码词框 → 裁剪标签右侧局部重认
        pairs = [p for p in self._pairs(with_label=False)
                 if p[0] != "26-H1-131"]
        pairs.insert(6, ("中心合同编码", (200, 650, 348, 700)))
        img = Image.new("RGB", (1400, 1000), "white")
        with patch("pdfrenamer.economic._words_from_text_layer",
                   return_value=[("扫描水印", (1, 1, 50, 20))]), \
             patch("pdfrenamer.extractor.ocr_rapid.rapid_locate_words",
                   return_value=(img, pairs)), \
             patch("pdfrenamer.extractor.ocr_rapid.rapid_ocr_pil",
                   return_value="26-H1-33") as m_crop:
            out = extract_economic(str(self.SAMPLE))
        self.assertTrue(m_crop.called)
        self.assertEqual(out["中心合同编码"], "26-HT-33")
        self.assertEqual(out["_doc_status"], "ok")


class SummaryTests(unittest.TestCase):
    def test_fname_sort_key_various_formats(self):
        """汇总表按文件名末尾数字排序：兼容 a0031 与 2026-合同-30年-0001。"""
        names = ["2026-合同-30年-0002", "a0031", "2026-合同-30年-0013",
                 "2026-合同-30年-0001", "a0033", "2026-合同-30年-0009"]
        expected = ["2026-合同-30年-0001", "2026-合同-30年-0002",
                    "2026-合同-30年-0009", "2026-合同-30年-0013",
                    "a0031", "a0033"]
        self.assertEqual(sorted(names, key=_econ_fname_sort_key), expected)

    def _mk(self, tmp: Path):
        tmpl = tmp / "汇总表.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "Sheet1"
        ws.append(ECONOMIC_HEADER)
        wb.create_sheet("Sheet2")
        wb.save(tmpl)
        return tmpl

    def test_sort_and_columns(self):
        with tempfile.TemporaryDirectory() as td:
            d = Path(td)
            tmpl = self._mk(d)
            # (文件名, 合同编号, 合同名称, 乙方, 页数)
            specs = [
                ("a0031", "26-HT-131", "草坪更换工程施工合同", "上梅苑（北京）园林科技有限公司", "13"),
                ("a0032", "26-HT-26", "院内集水坑修复工程施工合同", "北京施图美达装饰工程有限公司", "1"),
                ("a0033", "26-HT-14", "行政楼地下一层污水坑及活动室维修改造工程合同", "北京金晟源建筑工程有限公司", "1"),
            ]
            results = []
            for fname, code, name, party, pages in specs:
                r = ExtractResult(str(d / f"{fname}.pdf"), f"{fname}.pdf", MODE_ECONOMIC,
                                  doc_status=DOC_OK)
                r.fields = {
                    "中心合同编码": FieldResult("中心合同编码", code, code, "ok"),
                    "合同名称": FieldResult("合同名称", name, name, "ok"),
                    "对方单位": FieldResult("对方单位", party, party, "ok"),
                    "页数": FieldResult("页数", pages, pages, "ok"),
                }
                results.append(r)

            recs = []
            for r in results:
                rec = RenameRecord(r.path, r.path, r.original_name,
                                   f"{r.fields['中心合同编码'].value} {r.fields['合同名称'].value}.pdf")
                rec.status = "planned"
                recs.append(rec)

            out = write_economic_summary(d, results, records=recs)
            self.assertEqual(out.name, "汇总表.xlsx")
            wb = load_workbook(out)
            ws = wb.active
            rows = list(ws.iter_rows(values_only=True))
            self.assertEqual(list(rows[0]), ECONOMIC_HEADER)
            self.assertEqual(len(rows[0]), 10)
            self.assertEqual(list(rows[0])[1], "文件名")
            self.assertEqual(len(rows), 4)
            self.assertEqual([r[0] for r in rows[1:]], [1, 2, 3])
            # 汇总表按文件名数字升序 a0031/a0032/a0033，而非合同编号
            self.assertEqual([r[1] for r in rows[1:]], ["a0031", "a0032", "a0033"])
            self.assertEqual([r[2] for r in rows[1:]],
                             ["26-HT-131", "26-HT-26", "26-HT-14"])
            self.assertEqual([r[3] for r in rows[1:]], [s[2] for s in specs])
            self.assertEqual(rows[1][4], ECONOMIC_PARTY_A)
            self.assertEqual(rows[1][5], "上梅苑（北京）园林科技有限公司")
            self.assertEqual((rows[1][6], rows[1][7], rows[1][9]), (None, None, None))
            self.assertEqual(rows[1][8], 13)
            self.assertEqual(rows[3][8], 1)
            # v1.8.4：汇总表始终只有一个 sheet（覆盖模板的多余 sheet）
            self.assertEqual(len(wb.sheetnames), 1)
            # 重复运行幂等（不重复追加、不产生多余 sheet）
            write_economic_summary(d, results, records=recs)
            wb2 = load_workbook(out)
            self.assertEqual(len(wb2.sheetnames), 1)
            self.assertEqual(wb2.active.max_row, 4)
            # 未传 records 时文件名退回原文件名
            write_economic_summary(d, results)
            wb3 = load_workbook(out)
            rows3 = list(wb3.active.iter_rows(values_only=True))
            # 按文件名数字排序，第一行数据是 a0031（results[0]）
            self.assertEqual(rows3[1][1], Path(results[0].original_name).stem)

    def test_rename_template(self):
        r = ExtractResult("x/a0031.pdf", "a0031.pdf", MODE_ECONOMIC, doc_status=DOC_OK)
        r.fields = {
            "中心合同编码": FieldResult("中心合同编码", "26-HT-131", "26-HT-131", "ok"),
            "合同名称": FieldResult("合同名称", "草坪更换工程施工合同",
                                    "草坪更换工程施工合同", "ok"),
            "对方单位": FieldResult("对方单位", "上梅苑（北京）园林科技有限公司",
                                    "上梅苑（北京）园林科技有限公司", "ok"),
            "页数": FieldResult("页数", "13", "13", "ok"),
        }
        with tempfile.TemporaryDirectory() as td:
            d = Path(td)
            shutil.copy(r.path, d / "x.pdf") if Path(r.path).exists() else None
            eng = RenameEngine(MODES[MODE_ECONOMIC]["template"], "未知", 120)
            recs = eng.plan([r], d)
            self.assertEqual(recs[0].new_name, "26-HT-131 草坪更换工程施工合同.pdf")


@unittest.skipUnless(SAMPLES.is_dir() and any(SAMPLES.glob("*.pdf")), "缺少经济合同样本")
class SampleExtractTests(unittest.TestCase):
    def _extract(self, name: str):
        eng = ExtractEngine(MODE_ECONOMIC, MODES[MODE_ECONOMIC])
        return eng.extract_file(_sample(name.replace(".pdf", "")))

    def test_a0031(self):
        r = self._extract("a0031.pdf")
        self.assertEqual(r.fields["合同名称"].value, "草坪更换工程施工合同")
        self.assertEqual(r.fields["对方单位"].value, "上梅苑（北京）园林科技有限公司")
        self.assertEqual(r.fields["中心合同编码"].value, "26-HT-131")
        self.assertEqual(r.fields["页数"].value, "13")
        self.assertEqual(r.doc_status, DOC_OK)

    def test_a0032(self):
        r = self._extract("a0032.pdf")
        self.assertEqual(r.fields["合同名称"].value, "院内集水坑修复工程施工合同")
        self.assertEqual(r.fields["对方单位"].value, "北京施图美达装饰工程有限公司")
        self.assertEqual(r.fields["中心合同编码"].value, "26-HT-26")
        self.assertEqual(r.fields["页数"].value, "1")

    def test_a0033(self):
        r = self._extract("a0033.pdf")
        self.assertEqual(r.fields["合同名称"].value,
                         "行政楼地下一层污水坑及活动室维修改造工程合同")
        self.assertEqual(r.fields["对方单位"].value, "北京金晟源建筑工程有限公司")
        self.assertEqual(r.fields["中心合同编码"].value, "26-HT-14")
        self.assertEqual(r.fields["页数"].value, "1")


if __name__ == "__main__":
    unittest.main(verbosity=2)


@unittest.skipUnless(SAMPLES.is_dir() and any(SAMPLES.glob("*.pdf")), "缺少经济合同样本")
class OneClickWorkerTests(unittest.TestCase):
    """V1.8.4：经济合同一键处理 worker（识别→导出汇总表，全程不改名）。"""

    def test_economic_worker_renames_and_writes_summary(self):
        import queue
        from pdfrenamer.ui.main_window import MainWindow

        with tempfile.TemporaryDirectory() as td:
            d = Path(td)
            for stem in ("a0031", "a0032", "a0033"):
                shutil.copy2(_sample(stem), d / f"{stem}.pdf")
            files = sorted(d.glob("*.pdf"))

            class _Fake:
                pass

            fake = _Fake()
            fake.q = queue.Queue()
            snap = {
                "template": MODES[MODE_ECONOMIC]["template"],
                "backend": "pymupdf", "first_pages": 3, "last_pages": 0,
                "missing_value": "未知", "max_len": 120,
                "contract_gate_threshold": 2,
                "scan_ocr_enabled": True, "scan_ocr_max_pages": 2,
                "scan_ocr_include_last_page": True, "scan_ocr_dpi": 200,
                "scan_ocr_max_side": 2400, "scan_ocr_timeout": 60,
                "scan_ocr_lang": "auto", "scan_rapid_enabled": True,
            }
            MainWindow._economic_worker(fake, str(d), files, snap)

            msgs = []
            while not fake.q.empty():
                msgs.append(fake.q.get())
            done = [m for m in msgs if m[0] == "economic_done"]
            errors = [m for m in msgs if m[0] == "error"]
            self.assertFalse(errors, errors[:1])
            self.assertEqual(len(done), 1)

            # v1.8.4：一键处理全程不改名，原文件名仍在，导出汇总表、不生成复核表
            self.assertTrue((d / "a0031.pdf").exists())
            self.assertTrue((d / "a0032.pdf").exists())
            self.assertTrue((d / "a0033.pdf").exists())
            self.assertFalse((d / "复核表.xlsx").exists())
            ws = load_workbook(d / "汇总表.xlsx").worksheets[0]
            rows = list(ws.iter_rows(values_only=True))
            self.assertEqual(list(rows[0]), ECONOMIC_HEADER)
            # 按文件名数字升序 a0031/a0032/a0033（非合同编号）
            self.assertEqual([r[1] for r in rows[1:]], ["a0031", "a0032", "a0033"])
            self.assertEqual([r[2] for r in rows[1:]],
                             ["26-HT-131", "26-HT-26", "26-HT-14"])
            # 文件名列 = 原文件名去 .pdf
            self.assertEqual(rows[1][1], "a0031")
            self.assertEqual(rows[1][8], 13)
