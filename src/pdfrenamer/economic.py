# -*- coding: utf-8 -*-
"""经济类合同（V1.8.0）：审批单首页三字段 + 页数识别，以及汇总表输出。

版式（国家自然科学基金委员会 机关服务中心合同协议（经济类）审核签章审批单）::

    | 合同名称 | 草坪更换工程施工合同          | 文本页数 | 12页  |
    | 对方单位 | 上海梅苑（北京）园林科技有限公司 | 拟盖章份数 | 4份 |
    ...
    | 中心合同编码 | 26-HT-131（手写） | 合同存档 | 份 |

要点：
- 三字段都在首页同一张表里，按「标签词框」的同行右侧区域取文字，
  不去全文做关键词搜索，避免正文/备注里的同名文字误命中。
- 中心合同编码是手写体，且 OCR 常把 HT 认成 HHT/HTT、把数字认成 O/I/L，
  统一归一化为 ``26-HT-131`` 形式后再用于文件名与汇总表。
- 扫描件用 RapidOCR 定位词框；有文本层的电子版直接用 PDF 词坐标，同一套逻辑。
"""
from __future__ import annotations

import re
from pathlib import Path

# 甲方固定填写值（技术要求指定）
ECONOMIC_PARTY_A = "国家自然科学基金委员会机关服务中心"

# 汇总表（模板）固定表头
ECONOMIC_HEADER = ["件号", "文件名", "合同编号", "合同名称", "甲方", "乙方",
                   "丙方", "日期", "页数", "备注"]
ECONOMIC_FILE_NAME = "汇总表.xlsx"

# 三字段的标签 / 结束边界（表格右侧下一列标签）
NAME_LABELS = ("合同名称",)
NAME_STOPS = ("文本页数", "拟盖章份数")
PARTY_LABELS = ("对方单位",)
PARTY_STOPS = ("拟盖章份数", "文本页数")
CODE_LABELS = ("中心合同编码",)
CODE_STOPS = ("合同存档", "含审核附件", "份经办人")


def _norm_label(s: str) -> str:
    """标签归一化：去空白、冒号、括号，便于模糊匹配 OCR 结果。"""
    return re.sub(r"[\s:：()（）]", "", str(s or ""))


def _overlap(a1: float, a2: float, b1: float, b2: float) -> float:
    return max(0.0, min(a2, b2) - max(a1, b1))


def _find_label(pairs, labels):
    """在词框列表中找标签：先精确，再包含。"""
    for want in labels:
        for t, b in pairs:
            if _norm_label(t) == want:
                return b
    for want in labels:
        for t, b in pairs:
            n = _norm_label(t)
            if want in n or (len(n) >= 3 and n in want):
                return b
    return None


def _row_value(pairs, labels, stops) -> str:
    """取标签右侧、下一个列标签之前的同一行文字。"""
    lb = _find_label(pairs, labels)
    if lb is None:
        return ""
    lx1, ly1, lx2, ly2 = lb
    lh = max(1.0, ly2 - ly1)
    stop_set = {_norm_label(s) for s in stops}

    band = []
    for t, b in pairs:
        bx1, by1, bx2, by2 = b
        if bx1 < lx2 - 8:          # 标签左侧（或标签自身）不要
            continue
        if bx2 <= lx2 + 2:
            continue
        bh = max(1.0, by2 - by1)
        if _overlap(by1, by2, ly1, ly2) < 0.35 * min(bh, lh):
            continue
        band.append((t, b))

    # 找到右侧第一个列标签（如「文本页数」）作为截断边界
    limit = None
    for t, b in band:
        n = _norm_label(t)
        if any(n == s or s in n for s in stop_set):
            if limit is None or b[0] < limit:
                limit = b[0]
    vals = [(t, b) for t, b in band
            if limit is None or b[0] < limit - 4]
    vals.sort(key=lambda x: x[1][0])
    return "".join(re.sub(r"\s+", "", t) for t, _ in vals)


# 手写编码常见 OCR 误读归一化
_OCR_DIGIT_FIX = str.maketrans({"O": "0", "Q": "0", "I": "1", "L": "1",
                                "S": "5", "B": "8", "Z": "2"})
_CODE_RE = re.compile(r"(\d{2})[^0-9A-Z]*H+T+[^0-9]*([0-9OQILSBEZ]{1,4})")
_CODE_LOOSE_RE = re.compile(r"(\d{2})[^0-9]*[A-Z]{0,4}[^0-9]*([0-9OQILSBZ]{1,4})")


def normalize_contract_code(raw: str) -> str:
    """把手写/OCR 得到的中心合同编码归一到 ``YY-HT-N`` 形式；失败返回空串。

    例：``26-HHT-131`` → ``26-HT-131``；``26 HT 14`` → ``26-HT-14``。
    """
    s = str(raw or "").upper()
    for ch in ("—", "–", "－", "一", "_", "~"):
        s = s.replace(ch, "-")
    s = re.sub(r"\s+", "", s)
    m = _CODE_RE.search(s)
    if not m:
        # 退化：字母段被认没/认歪，只保留「两位年份 + 数字」的形态
        m2 = re.search(r"(\d{2})-?[A-Z]{0,4}-?([0-9OQILSBZ]{1,4})", s)
        if not m2:
            return ""
        m = m2
    num = m.group(2).translate(_OCR_DIGIT_FIX)
    if not num.isdigit():
        return ""
    return f"{m.group(1)}-HT-{str(int(num))}"


def _words_from_text_layer(page) -> list:
    """电子版 PDF：直接用文本层词坐标，不跑 OCR。"""
    try:
        words = page.get_text("words")
    except Exception:
        return []
    out = []
    for w in words or ():
        if len(w) >= 5 and str(w[4]).strip():
            out.append((str(w[4]).strip(), (float(w[0]), float(w[1]),
                                             float(w[2]), float(w[3]))))
    return out


def extract_economic(pdf_path: str | Path, *, dpi: int = 200,
                     max_side: int = 2400) -> dict:
    """识别经济类合同首页三字段与 PDF 页数。

    返回 dict：合同名称 / 对方单位 / 中心合同编码 / 页数 / _doc_status / _note
    """
    out = {"合同名称": "", "对方单位": "", "中心合同编码": "", "页数": "",
           "_doc_status": "", "_note": ""}
    p = Path(pdf_path)
    try:
        import pymupdf
        with pymupdf.open(str(p)) as doc:
            out["页数"] = str(doc.page_count)
            pairs = _words_from_text_layer(doc.load_page(0)) if doc.page_count else []
    except Exception as exc:
        out["_doc_status"] = "error"
        out["_note"] = f"PDF 读取失败：{type(exc).__name__}: {exc}"
        return out

    if not pairs:
        try:
            from .extractor.ocr_rapid import rapid_locate_words
            _img, pairs = rapid_locate_words(p, dpi=dpi, max_side=max_side,
                                             page_index=0)
        except Exception:
            pairs = []

    if not pairs:
        out["_doc_status"] = "no_text_layer"
        out["_note"] = "首页无可识别文字（OCR 不可用或图片模糊）"
        return out

    out["合同名称"] = _row_value(pairs, NAME_LABELS, NAME_STOPS)
    out["对方单位"] = _row_value(pairs, PARTY_LABELS, PARTY_STOPS)
    raw_code = _row_value(pairs, CODE_LABELS, CODE_STOPS)
    out["中心合同编码"] = normalize_contract_code(raw_code)

    missing = [k for k in ("合同名称", "对方单位", "中心合同编码") if not out[k]]
    if not missing:
        out["_doc_status"] = "ok"
    else:
        out["_doc_status"] = "partial"
        out["_note"] = "未识别到：" + "、".join(missing)
        if raw_code and not out["中心合同编码"]:
            out["_note"] += f"（编码原文：{raw_code}）"
    return out


def economic_sort_key(result) -> tuple:
    """汇总表排序键：按中心合同编码里的序号从小到大。"""
    fr = result.fields.get("中心合同编码")
    code = (fr.value if fr is not None and not fr.is_missing else "") or ""
    m = re.search(r"-(\d+)$", code)
    return (int(m.group(1)) if m else 10 ** 9, code)
