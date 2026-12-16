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
ECONOMIC_FILE_NAME = "汇总表.xlsx"         # 改名后输出的最终表
ECONOMIC_REVIEW_NAME = "复核表.xlsx"       # 扫描阶段输出的复核表（v1.8.3）
ECONOMIC_SHEET = "复核表"                  # 复核表/汇总表的工作表名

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


# ---------------------------------------------------------------------------
# 中心合同编码归一化（v1.8.4 增强）
# 编码固定形态「26-HT-N」，只有末尾序号 N 变化；OCR/手写主要错在：
#   ① 字母段 HT 被认成 HHT / HTT / HTI / H7 / H 等；
#   ② 末尾数字被认成相似字符（O/Q→0、I/l/L→1、Z→2、S→5、G/C→6、t/T→7、B→8、g/q→9）。
# 利用「前缀固定、仅末尾数字变化」的强先验做容错。
# ---------------------------------------------------------------------------
# 数字区误读映射：既覆盖大写，也覆盖小写及常见混淆字符
_OCR_DIGIT_FIX = str.maketrans({
    "O": "0", "Q": "0", "o": "0", "D": "0", "〇": "0", "零": "0",
    "I": "1", "L": "1", "l": "1", "i": "1", "丨": "1", "壹": "1",
    "Z": "2", "z": "2", "贰": "2",
    "E": "3", "e": "3", "叁": "3",
    "A": "4", "肆": "4",
    "S": "5", "s": "5", "伍": "5",
    "G": "6", "C": "6", "陆": "6",
    "T": "7", "t": "7", "柒": "7",
    "B": "8", "b": "8", "捌": "8",
    "g": "9", "q": "9", "玖": "9",
})
# 末尾数字段允许的字符（数字 + 上表所有可能被误读成数字的字母）
_DIGIT_CHARS = r"0-9OQoDIlLlZzSsGgCcTtBbEeAaQq"
# 主正则：两位年份 + 分隔符 + H/T 字母段（容错 H 后 1~3 个 T/I/7）+ 分隔符 + 数字段
_CODE_RE = re.compile(
    rf"(\d{{2}})[^0-9A-Za-z]*[Hh][TtI7l]{{1,3}}[^0-9A-Za-z]*([{_DIGIT_CHARS}]{{1,4}})")
# 退化正则一：HT 整个被认没/认歪，仅保留「两位年份 + 数字段」
_CODE_LOOSE_RE = re.compile(rf"(\d{{2}})[^0-9]*[A-Za-z]{{0,4}}[^0-9]*([{_DIGIT_CHARS}]{{1,4}})")
# 退化正则二：年份与数字之间夹任意字符（含纯数字连写）
_CODE_ANY_RE = re.compile(rf"(\d{{2}})[^0-9]{{0,6}}([{_DIGIT_CHARS}]{{1,4}})")


def _norm_code_num(text: str) -> str:
    """把 OCR 出的末尾数字段修正为纯数字；失败返回空串。"""
    fixed = str(text or "").translate(_OCR_DIGIT_FIX)
    # 映射后若仍残留非数字字符，尝试逐字符再清洗一次
    fixed = "".join(ch for ch in fixed if ch.isdigit())
    if not fixed:
        return ""
    return str(int(fixed))  # 去掉前导 0


# 编码年份固定为 26（合同编号一律 26-HT-N），不信任 OCR 识别的年份：
# 手写「26」常被认成 11 / 2G / 26 之外的任意两位数字，一律丢弃并强制 26。
_CONTRACT_YEAR = "26"
# 正则：直接定位「HT 字母段 + 末尾数字段」，年份不参与匹配（避免年份误读影响）
_HT_NUM_RE = re.compile(
    rf"[Hh][TtI7l]{{1,3}}[^0-9A-Za-z]*([{_DIGIT_CHARS}]{{1,4}})")


def normalize_contract_code(raw: str) -> str:
    """把手写/OCR 得到的中心合同编码归一到固定的 ``26-HT-N`` 形式；失败返回空串。

    编码年份恒为 26，只有末尾序号 N 变化；OCR 把年份认成 11/2G 等一律强制为 26。

    例：``26-HHT-131`` → ``26-HT-131``；``11-HT-14`` → ``26-HT-14``；
        ``26一HT一l3l`` → ``26-HT-131``；``2G-HT-O8`` → ``26-HT-8``。
    """
    s = str(raw or "").upper()
    # 统一各类横杠/连接符/全角字符
    for ch in ("—", "–", "－", "一", "_", "~", "·", "•", "／", "/"):
        s = s.replace(ch, "-")
    s = re.sub(r"\s+", "", s)
    s = s.replace("：", "-").replace(":", "-")

    # 主策略：找 HT 字母段后紧跟的数字段（年份完全不参与，年份认错也不影响）
    m = _HT_NUM_RE.search(s)
    if m:
        num = _norm_code_num(m.group(1))
        if num:
            return f"{_CONTRACT_YEAR}-HT-{num}"

    # 退化：HT 整个被认没/认歪，只能用「两位年份 + 数字段」兜底；年份仍强制 26
    for pattern in (_CODE_LOOSE_RE, _CODE_ANY_RE):
        m = pattern.search(s)
        if not m:
            continue
        num = _norm_code_num(m.group(2))
        if num:
            return f"{_CONTRACT_YEAR}-HT-{num}"
    return ""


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


# ---------------------------------------------------------------------------
# V1.8.3：复核表四个「复核 + 原图」字段的截图。
# 合同编码/合同名称/甲方 取首页审批单相应标签同行右侧值区；
# 乙方取第 1 页「对方单位」值区，并附第 2 页正文「乙方：」行做校对。
# ---------------------------------------------------------------------------
ECONOMIC_IMAGE_FIELDS = ("合同编码", "合同名称", "甲方", "乙方")


def _crop_image(img, box, pad_x=10, pad_y=8):
    """从 PIL 图按框裁剪并压缩成 PNG 字节；越界自动收窄。"""
    from io import BytesIO
    if img is None or not box:
        return b""
    w, h = img.size
    x0, y0, x1, y1 = [float(v) for v in box]
    x0, y0 = max(0, int(x0 - pad_x)), max(0, int(y0 - pad_y))
    x1, y1 = min(w, int(x1 + pad_x)), min(h, int(y1 + pad_y))
    if x1 - x0 < 8 or y1 - y0 < 8:
        return b""
    try:
        buf = BytesIO()
        # 保留彩色原图（不转灰度），PNG 无损压缩，保证文字清晰
        img.crop((x0, y0, x1, y1)).save(buf, format="PNG", optimize=True)
        return buf.getvalue()
    except Exception:
        return b""


def _row_value_box(pairs, labels, stops):
    """与 _row_value 同源，但返回同行右侧值区的整体框（用于截图）。"""
    lb = _find_label(pairs, labels)
    if lb is None:
        return None
    lx1, ly1, lx2, ly2 = lb
    lh = max(1.0, ly2 - ly1)
    stop_set = {_norm_label(s) for s in stops}
    band = []
    for t, b in pairs:
        bx1, by1, bx2, by2 = b
        if bx1 < lx2 - 8 or bx2 <= lx2 + 2:
            continue
        bh = max(1.0, by2 - by1)
        if _overlap(by1, by2, ly1, ly2) < 0.35 * min(bh, lh):
            continue
        band.append((t, b))
    limit = None
    for t, b in band:
        if any(_norm_label(t) == s or s in _norm_label(t) for s in stop_set):
            if limit is None or b[0] < limit:
                limit = b[0]
    vals = [(t, b) for t, b in band if limit is None or b[0] < limit - 4]
    if not vals:
        # 没有值框时至少截标签右侧一段固定宽度，保证有图可看
        return (lx2 + 4, ly1, lx2 + max(220.0, (lx2 - lx1) * 2.2), ly2)
    vals.sort(key=lambda x: x[1][0])
    return (min(b[0] for _, b in vals), min(b[1] for _, b in vals),
            max(b[2] for _, b in vals), max(b[3] for _, b in vals))


def _page_pairs(pdf_path, page_index, dpi=200, max_side=2400):
    """取一页的 (图像, 像素坐标词框)。有文本层用词框×缩放，无则 OCR。"""
    import pymupdf
    from .extractor.ocr_rapid import rapid_locate_words
    try:
        with pymupdf.open(str(pdf_path)) as doc:
            if page_index >= doc.page_count:
                return None, []
            page = doc.load_page(page_index)
            scale = min(dpi / 72.0, max_side / max(page.rect.width, page.rect.height))
            pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale),
                                  colorspace=pymupdf.csRGB, alpha=False)
            from PIL import Image
            img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            # 文本层词框是 PDF 点坐标，乘缩放换成图像像素坐标，坐标系才一致
            words = _words_from_text_layer(page)
            if words:
                pairs = [(t, (b[0] * scale, b[1] * scale, b[2] * scale, b[3] * scale))
                         for t, b in words]
                return img, pairs
    except Exception:
        pass
    # 无文本层：用 OCR 的词框（已是图像像素坐标）
    try:
        img, pairs = rapid_locate_words(pdf_path, dpi=dpi, max_side=max_side,
                                        page_index=page_index)
        return img, pairs
    except Exception:
        return None, []


def capture_economic_images(pdf_path: str | Path, dpi: int = 300,
                            max_side: int = 3600) -> dict[str, bytes]:
    """截四个复核字段原图：合同编码 / 合同名称 / 甲方 / 乙方。

    返回 {字段名: PNG 字节}。乙方含第 1 页「对方单位」与第 2 页「乙方：」两处，
    纵向拼接供人工校对。
    """
    p = Path(pdf_path)
    imgs: dict[str, bytes] = {}
    try:
        img0, pairs0 = _page_pairs(p, 0, dpi, max_side)
        if img0 is not None and pairs0:
            specs = {
                "合同编码": (CODE_LABELS, CODE_STOPS),
                "合同名称": (NAME_LABELS, NAME_STOPS),
                "甲方": (NAME_LABELS, NAME_STOPS),  # 占位，甲方走第2页
            }
            for field in ("合同编码", "合同名称"):
                labels, stops = specs[field]
                box = _row_value_box(pairs0, labels, stops)
                data = _crop_image(img0, box)
                if data:
                    imgs[field] = data

        # 甲方：第 2 页正文「甲方：」行（固定值来源）
        img1, pairs1 = _page_pairs(p, 1, dpi, max_side)
        party_a_box = None
        party_b_box = None
        if img1 is not None and pairs1:
            for t, b in pairs1:
                n = _norm_label(t)
                if n.startswith("甲方") and party_a_box is None:
                    party_a_box = b
                if n.startswith("乙方") and party_b_box is None:
                    party_b_box = b
            if party_a_box is not None:
                # 第2页词框是「甲方：国家自然科学基金委员会机关服务中心」整行，
                # 直接截整个词框（含标签+值）；若文本层把标签与值拆成两个框，
                # 则取标签右边界起的值区。
                a_text = next((t for t, b in pairs1 if b == party_a_box), "")
                if "基金" in a_text or "服务中心" in a_text or len(_norm_label(a_text)) > 10:
                    data = _crop_image(img1, party_a_box, pad_x=6, pad_y=6)
                else:
                    data = _crop_image(img1, (party_a_box[2] - 4, party_a_box[1],
                                              party_a_box[2] + max(420.0, img1.size[0] * 0.6),
                                              party_a_box[3]))
                if data:
                    imgs["甲方"] = data

        # 乙方：第 1 页「对方单位」值区 + 第 2 页「乙方：」行（拼接校对）
        crops = []
        if img0 is not None and pairs0:
            box = _row_value_box(pairs0, PARTY_LABELS, PARTY_STOPS)
            data = _crop_image(img0, box)
            if data:
                crops.append(data)
        if img1 is not None and party_b_box is not None:
            b_text = next((t for t, b in pairs1 if b == party_b_box), "")
            if "公司" in b_text or "中心" in b_text or len(_norm_label(b_text)) > 10:
                data = _crop_image(img1, party_b_box, pad_x=6, pad_y=6)
            else:
                data = _crop_image(img1, (party_b_box[2] - 4, party_b_box[1],
                                          party_b_box[2] + max(420.0, img1.size[1] * 0.6),
                                          party_b_box[3]))
            if data:
                crops.append(data)
        if crops:
            try:
                from io import BytesIO
                from PIL import Image
                parts = [Image.open(BytesIO(c)).convert("RGB") for c in crops]
                width = max(x.width for x in parts)
                height = sum(x.height for x in parts) + 6 * (len(parts) - 1)
                merged = Image.new("RGB", (width, height), (255, 255, 255))
                y = 0
                for part in parts:
                    merged.paste(part, (0, y))
                    y += part.height + 6
                buf = BytesIO()
                merged.save(buf, format="PNG")
                imgs["乙方"] = buf.getvalue()
            except Exception:
                imgs["乙方"] = crops[0]
    except Exception:
        pass
    return imgs
