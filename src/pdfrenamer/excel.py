# -*- coding: utf-8 -*-
"""Excel 汇总：固定输出到用户所选目录的「信息汇总.xlsx」。

- 按模式分 sheet 追加（论文汇总 / 合同汇总），旧数据不丢
- 每处理一个 PDF 都增量写 rows.jsonl，Excel 被占用/中途崩溃后可恢复
"""
from __future__ import annotations

import json
import re
import shutil
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .config import rows_dir
from .models import (DOC_GARBLED, DOC_ENCRYPTED, DOC_ERROR, DOC_NOT_CONTRACT,
                     DOC_NO_TEXT, DOC_OK, DOC_PARTIAL, ExtractResult, RenameRecord,
                     SKIP_DOC_STATUSES)
from .undo import directory_key

FILE_NAME = "信息汇总.xlsx"
# V1.1.1：末尾追加「PDF 类型」标签列（A 列「模式」保留，兼容旧表）
HEADER_TAIL = ["提取状态", "缺失字段", "处理时间", "备注", "PDF 类型"]

# V1.6.0：六个手写敏感字段在表格里都展开为「结果列 + 原件图列」两列，
# 结果列（字段名）存识别/复核结果，图片列紧跟其后放该字段的原件截图。
# 人工复核时直接改结果列，改名阶段再从 Excel 读回这些值。
REVIEW_IMAGE_FIELDS = ("乙方", "身份证号", "开始日期", "结束日期", "签订日期", "用工部门")
# V1.6.5：表头改为「结果列（复核）」+「图片列（识别结果）」
IMAGE_COL_SUFFIX = "（识别结果）"
RESULT_COL_SUFFIX = "（复核）"


def image_col_name(field_name: str) -> str:
    """字段名对应的识别结果（图片）列名。"""
    return field_name + IMAGE_COL_SUFFIX


def result_col_name(field_name: str) -> str:
    """字段名对应的复核结果列名。"""
    return field_name + RESULT_COL_SUFFIX
STATUS_CN = {
    DOC_OK: "完整", DOC_PARTIAL: "部分缺失", DOC_NO_TEXT: "需人工处理",
    DOC_GARBLED: "需人工处理", DOC_ENCRYPTED: "需人工处理", DOC_ERROR: "需人工处理",
    DOC_NOT_CONTRACT: "非合同文档（不改名）",
}
TYPE_FILL = {
    "论文": PatternFill("solid", fgColor="DDEBF7"),
    "合同": PatternFill("solid", fgColor="E2EFDA"),
}

_HEADER_FILL = PatternFill("solid", fgColor="D9E2F3")
_MISS_FILL = PatternFill("solid", fgColor="FFF2CC")
_ALERT_FILL = PatternFill("solid", fgColor="F8CBAD")


class ExcelBusyError(Exception):
    """Excel 文件正被其它程序占用，无法写入。"""


def _rows_path(directory: str | Path) -> Path:
    return rows_dir() / f"{directory_key(directory)}.jsonl"


def _backup(path: Path) -> Path | None:
    if not path.exists():
        return None
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    dst = path.with_name(f"{path.stem}_备份_{stamp}{path.suffix}")
    n = 1
    while dst.exists():
        dst = path.with_name(f"{path.stem}_备份_{stamp}_{n}{path.suffix}")
        n += 1
    shutil.copy2(path, dst)
    return dst


class ExcelWriter:
    def __init__(self, directory: str | Path, mode: str, sheet_name: str,
                 mode_label: str, field_names: list[str], missing_value: str = "未知",
                 strategy: str = "append"):
        self.directory = Path(directory)
        self.path = self.directory / FILE_NAME
        self.mode = mode
        self.sheet_name = sheet_name
        self.mode_label = mode_label
        self.field_names = list(field_names)
        self.missing_value = missing_value
        self.strategy = strategy
        # V1.4.9：合同模式下，乙方/用工部门各展开为「文字列 + 原件图列」。
        # 论文模式不含这些字段，表头保持原样。
        self.image_fields = [n for n in self.field_names if n in REVIEW_IMAGE_FIELDS]
        expanded: list[str] = []
        for n in self.field_names:
            expanded.append(result_col_name(n) if n in self.image_fields else n)
            if n in self.image_fields:
                expanded.append(image_col_name(n))
        self.header = ["模式", "原文件名", "新文件名"] + expanded + HEADER_TAIL
        self.wb: Workbook | None = None
        self.ws = None
        self.rows_written = 0
        self.backup_path: Path | None = None

    def _new_workbook(self) -> None:
        wb = Workbook()
        ws = wb.active
        ws.title = self.sheet_name
        ws.append(self.header)
        self._style_header(ws)
        self.wb, self.ws = wb, ws

    def _style_header(self, ws) -> None:
        for c in ws[1]:
            c.font = Font(bold=True)
            c.fill = _HEADER_FILL
            c.alignment = Alignment(horizontal="center", vertical="center")
        ws.freeze_panes = "A2"
        ws.row_dimensions[1].height = 22
        for i, name in enumerate(self.header, 1):
            width = 12
            if name in ("原文件名", "新文件名"):
                width = 42
            elif name == "备注":
                width = 36
            elif name == "处理时间":
                width = 20
            elif name.endswith(IMAGE_COL_SUFFIX):
                width = 34  # 识别结果（图片）列
            elif name in self.field_names or any(
                    name == result_col_name(f) for f in self.field_names):
                width = max(14, min(40, len(name) * 2 + 16))
            ws.column_dimensions[get_column_letter(i)].width = width

    def _header_without_images(self) -> list[str]:
        """去掉识别结果图列、并把结果列后缀还原后的表头（旧版表头结构）。"""
        base = [h for h in self.header if not h.endswith(IMAGE_COL_SUFFIX)]
        # V1.6.5：结果列新表头带「（复核）」，旧表是纯字段名
        return [h[:-len(RESULT_COL_SUFFIX)] if h.endswith(RESULT_COL_SUFFIX) else h
                for h in base]

    def _can_upgrade(self, current: list) -> bool:
        """判断旧表头能否无损就地升级到新表头。

        支持两类增量：
        1. 末尾少「PDF 类型」列（V1.1.1 → V1.1.4）；
        2. 缺少「原件图」列（V1.4.9）——图片列插在对应文字列之后。
        V1.6.5：结果列从纯字段名改为「字段名（复核）」，属于文字重命名，
        就地升级会导致数据列错位，这类旧表一律备份重建（历史留档）。
        """
        if not current or len(current) > len(self.header):
            return False
        # 新表头的结果列带「（复核）」，若当前表用的是纯字段名旧表头 → 不升级
        if any(result_col_name(f) in self.header and f in current
               for f in self.field_names):
            return False
        base = self._header_without_images()
        # 旧表 = 新表头去掉图片列（可再少末尾 PDF 类型）
        if current == base or (base and base[-1] == "PDF 类型" and current == base[:-1]):
            return current != self.header
        # 兼容旧逻辑：严格前缀 + 末尾只少 PDF 类型
        if self.header[:len(current)] == current and current[-1] == "备注":
            return self.header[len(current):] == ["PDF 类型"]
        return False

    def _upgrade_columns(self, ws, current: list) -> None:
        """就地插入缺失列并按 A 列回填旧行类型。不备份、不重建、不丢历史。

        图片列插在对应文字列之后；插入列时同步把右侧历史图片的锚点右移，
        避免旧图与新列错位。
        """
        from openpyxl.drawing.image import Image as XLImage  # noqa: F401

        # 从右往左逐列对齐到目标表头，避免插入列时列号漂移
        for j in range(len(self.header), 0, -1):
            name = self.header[j - 1]
            if name in current:
                continue
            # 该列缺失 → 在第 j 列插入
            ws.insert_cols(j)
            for img in getattr(ws, "_images", []):
                try:
                    if img.anchor._from.col >= j - 1:
                        img.anchor._from.col += 1
                except Exception:
                    pass
            c = ws.cell(row=1, column=j, value=name)
            c.font = Font(bold=True)
            c.fill = _HEADER_FILL
            c.alignment = Alignment(horizontal="center", vertical="center")
            ws.column_dimensions[get_column_letter(j)].width = (
                34 if name.endswith(IMAGE_COL_SUFFIX) else 12)
            current.insert(j - 1, name)

        # 统一重写表头文字（保证顺序与样式一致）
        for j, name in enumerate(self.header, 1):
            cell = ws.cell(row=1, column=j)
            cell.value = name
            cell.font = Font(bold=True)
            cell.fill = _HEADER_FILL
            cell.alignment = Alignment(horizontal="center", vertical="center")

        # 回填「PDF 类型」列（按 A 列模式）
        if "PDF 类型" in self.header:
            last = self.header.index("PDF 类型") + 1
            for r in range(2, ws.max_row + 1):
                mode = ws.cell(row=r, column=1).value or self.mode_label
                val = mode if mode in TYPE_FILL else self.mode_label
                c = ws.cell(row=r, column=last, value=val)
                c.alignment = Alignment(vertical="top")
                if val in TYPE_FILL:
                    c.fill = TYPE_FILL[val]
        ws.freeze_panes = "A2"

    def prepare(self) -> None:
        """按策略打开/新建工作簿，并重置本轮 rows.jsonl。"""
        if self.strategy in ("backup", "overwrite") and self.path.exists():
            self.backup_path = _backup(self.path)
            self._new_workbook()
        elif self.path.exists():
            try:
                self.wb = load_workbook(self.path)
            except Exception:
                self.backup_path = _backup(self.path)
                self._new_workbook()
            else:
                if self.sheet_name in self.wb.sheetnames:
                    ws = self.wb[self.sheet_name]
                    current = [c.value for c in ws[1]] if ws.max_row >= 1 else []
                    if current == self.header:
                        self.ws = ws
                    elif self._can_upgrade(current):
                        # 仅末尾新增「PDF 类型」列 → 无损升列，保留全部历史行
                        self._upgrade_columns(ws, current)
                        self.ws = ws
                    else:
                        # 表头确实不兼容 → 备份后重建（历史留档）
                        self.backup_path = _backup(self.path)
                        self._new_workbook()
                    # V1.7.7：把已有工作簿里的历史图片「收养」为 pending，
                    # 这样 _rebuild_images 每次 save 前连同历史图一起用路径重建，
                    # 不会因清空 ws._images 只留本轮图而把历史图片全丢掉。
                    if self.ws is ws:
                        self._adopt_existing_images()
                else:
                    ws = self.wb.create_sheet(self.sheet_name)
                    ws.append(self.header)
                    self._style_header(ws)
                    self.ws = ws
                # 清掉无内容的默认 Sheet
                for name in list(self.wb.sheetnames):
                    s = self.wb[name]
                    if s.max_row == 1 and all(c.value is None for c in s[1]) and name != self.sheet_name:
                        self.wb.remove(s)
        else:
            self._new_workbook()

        # V1.6.6：这里不再立即保存、也不直接丢弃上一轮日志。
        # 旧实现在此「清空日志 + 保存」，一旦《信息汇总.xlsx》正被 Excel 打开，
        # 保存立刻抛 ExcelBusyError，而本轮结果一行都还没写进日志——
        # 用户关闭 Excel 后点「恢复」补不出任何东西，只能重扫。
        # 现在：上一轮残留日志改名保留（.prev），本轮边写边累积，由 finish() 落盘。
        rp = _rows_path(self.directory)
        try:
            if rp.exists() and rp.stat().st_size > 0:
                rp.replace(rp.with_suffix(rp.suffix + ".prev"))
            rp.write_text("", encoding="utf-8")
        except Exception:
            pass

    def _adopt_existing_images(self) -> None:
        """V1.7.7：把已有 Excel 里的历史图片导出到临时文件，纳入 pending。

        _rebuild_images 保存前会清空 ws._images 只用 pending 重建，
        若历史图片不在 pending 里就会全部丢失（追加第二批时实测）。
        这里在 prepare 加载旧表后就把历史图片字节落盘并登记锚点，
        使历史图与本轮新图一并用路径重建，句柄稳定且永不丢失。
        """
        import tempfile
        if self.ws is None or not getattr(self.ws, "_images", None):
            return
        try:
            if not hasattr(self, "_image_dir"):
                self._image_dir = tempfile.mkdtemp(prefix="pdfrenamer_imgs_")
                self._image_seq = 0
            if not hasattr(self, "_pending_images"):
                self._pending_images = []
            for img in list(self.ws._images):
                try:
                    data = img._data()      # 图片原始字节
                    anchor = img.anchor
                    frm = getattr(anchor, "_from", None)
                    if frm is None:
                        continue
                    a = f"{get_column_letter(frm.col + 1)}{frm.row + 1}"
                    self._image_seq += 1
                    p = Path(self._image_dir) / f"existing_{self._image_seq}.png"
                    p.write_bytes(data)
                    self._pending_images.append((str(p), a))
                except Exception:
                    continue
        except Exception:
            pass

    def _rebuild_images(self) -> None:
        """逐行 save 会让 openpyxl 复用已关闭的 PIL 图片句柄。

        保存前丢掉 worksheet 里的 Image 对象，用原始文件路径重新创建——
        文件内容仍在磁盘（finish 时才清理），因此不会丢失图片。
        历史图片已在 prepare 阶段由 _adopt_existing_images 纳入 pending，
        连同本轮新图一起重建（V1.7.7 修复历史图丢失）。
        """
        pending = getattr(self, "_pending_images", None)
        if not pending or self.ws is None:
            return
        try:
            self.ws._images = []
            from openpyxl.drawing.image import Image as XLImage
            for path, anchor in pending:
                if not Path(path).exists():
                    continue
                img = XLImage(path)
                img.anchor = anchor
                self.ws.add_image(img)
        except Exception:
            pass

    def _save(self) -> None:
        if self.wb is None:
            return
        self._rebuild_images()
        try:
            self.wb.save(self.path)
        except PermissionError as exc:
            raise ExcelBusyError(
                "无法保存「信息汇总.xlsx」：该文件正被 Excel 打开。\n\n"
                "请先关闭 Excel，然后点下方「恢复」按钮——本轮结果"
                "（含手写原图）会直接补写进表格，不需要重新扫描。"
            ) from exc

    def build_row(self, result: ExtractResult, record: RenameRecord | None) -> dict:
        new_name = result.original_name
        if record and record.status in ("planned", "done", "unchanged"):
            new_name = record.new_name
        elif record and record.status == "skipped":
            new_name = "（未改名）"
        row = {
            "模式": self.mode_label,
            "原文件名": result.original_name,
            "新文件名": new_name,
        }
        for name in self.field_names:
            fr = result.fields.get(name)
            # V1.5.0：乙方 xxN 占位符只用于重命名文件名；
            # 表格文字列始终显示识别出的原值，配合原件图列由人工核对。
            row[result_col_name(name) if name in self.image_fields else name] = (
                fr.value if fr and not fr.is_missing else self.missing_value)
        # V1.4.9：原件图列本身不放文字（图片由 _embed_images 嵌入），留空占位。
        # 这样表头与行数据列数一致，追加/恢复时不会错位。
        for name in self.image_fields:
            row[image_col_name(name)] = ""
        row["提取状态"] = STATUS_CN.get(result.doc_status, result.doc_status)
        row["缺失字段"] = "、".join(result.missing_names())
        row["处理时间"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        notes = [x for x in (result.note, result.skip_reason, record.reason if record else "") if x]
        row["备注"] = "；".join(dict.fromkeys(notes))
        row["PDF 类型"] = self.mode_label
        return row

    def append_row(self, row: dict, field_images: dict[str, bytes] | None = None,
                   save: bool = True) -> None:
        """追加一行。save=False 时跳过立即保存，供批量写入后由 finish() 一次落盘
        （V1.6.0 提速：N 份 PDF 从 save N 次降为 1 次）。"""
        if self.ws is None:
            raise RuntimeError("请先调用 prepare()")
        values = [row.get(h, "") for h in self.header]
        self.ws.append(values)
        r = self.ws.max_row
        for i, h in enumerate(self.header, 1):
            cell = self.ws.cell(row=r, column=i)
            wrap_names = ("原文件名", "新文件名", "备注") + tuple(self.field_names) + tuple(
                result_col_name(f) for f in self.field_names)
            cell.alignment = Alignment(vertical="top", wrap_text=(h in wrap_names))
            if cell.value == self.missing_value:
                cell.fill = _MISS_FILL
            if h == "提取状态" and cell.value == "需人工处理":
                cell.fill = _ALERT_FILL
            if h == "PDF 类型" and cell.value in TYPE_FILL:
                cell.fill = TYPE_FILL[cell.value]
        # V1.3.0：把手写字段局部截图嵌入对应字段单元格（低体积灰度小图）
        if field_images:
            self._embed_images(r, field_images)
        self.rows_written += 1
        # 增量兜底：先写 jsonl，再存 Excel（图片字节不写 jsonl，避免撑大日志）
        with _rows_path(self.directory).open("a", encoding="utf-8") as f:
            f.write(json.dumps({"mode": self.mode, "row": row}, ensure_ascii=False) + "\n")
        if save:
            self._save()
            # V1.6.6：记下「已成功落盘的行数」。若后面的行因 Excel 被占用而失败，
            # 「恢复」只需补写这个数之后的行，前面已进表的不再重复追加。
            try:
                with _rows_path(self.directory).open("a", encoding="utf-8") as f:
                    f.write(json.dumps({"mode": self.mode, "saved": self.rows_written},
                                       ensure_ascii=False) + "\n")
            except Exception:
                pass

    # V1.3.6：截图显示尺寸上限（像素）。手写截图是横向长条，
    # 必须同时约束宽和高，否则图片会横跨多列、盖住相邻单元格（用户实测反馈）。
    _IMG_MAX_W = 235     # 约等于一个加宽后的字段列
    _IMG_MAX_H = 90      # 允许的最大高度（条带兜底图可能偏高）
    # V1.5.0：用工部门原件图要能看清笔画，显示尺寸与行高单独放宽。
    _IMG_HQ_MAX_W = 560
    _IMG_HQ_MAX_H = 170
    _IMG_HQ_FIELD = "用工部门"

    def _embed_images(self, row_idx: int, field_images: dict[str, bytes]) -> None:
        """把 {字段名: JPEG字节} 嵌到该行对应字段列，等比缩放并约束在单元格内。

        openpyxl 保存时会对同一图片多次重新打开，BytesIO 容易被关闭；改用系统临时
        目录下的小文件作图片源（保存完成后在 finish() 清理），稳定且不占内存。
        """
        import tempfile
        from openpyxl.drawing.image import Image as XLImage
        col_of = {name: i + 1 for i, name in enumerate(self.header)}
        if not hasattr(self, "_image_dir"):
            self._image_dir = tempfile.mkdtemp(prefix="pdfrenamer_imgs_")
            self._image_seq = 0
        for name, data in field_images.items():
            if not data:
                continue
            # V1.4.9/V1.6.5：复核字段的图片放到紧邻的「识别结果」列，
            # 其它字段仍嵌在自身列。注意 name 是纯字段名，不在带后缀的 header 里，
            # 必须先算出 target_col 再判断列是否存在。
            target_col = image_col_name(name) if name in self.image_fields else name
            if target_col not in col_of:
                continue
            try:
                # V1.3.6：直接缩放图片像素本身（而非只设 XLImage.width）——
                # openpyxl 保存时以图片实际像素为准，只设显示属性会被忽略，
                # 导致原图 300~900px 宽直接盖住多列（用户实测反馈）。
                from PIL import Image
                from io import BytesIO
                pil = Image.open(BytesIO(data))
                hq = name == self._IMG_HQ_FIELD
                max_w = self._IMG_HQ_MAX_W if hq else self._IMG_MAX_W
                max_h = self._IMG_HQ_MAX_H if hq else self._IMG_MAX_H
                ratio = min(max_w / float(pil.width or 1),
                            max_h / float(pil.height or 1), 1.0)
                new_w = max(1, int(pil.width * ratio))
                new_h = max(1, int(pil.height * ratio))
                pil = pil.resize((new_w, new_h), Image.LANCZOS)
                self._image_seq += 1
                img_path = Path(self._image_dir) / f"snip_{row_idx}_{self._image_seq}.jpg"
                pil.save(str(img_path), format="JPEG",
                         quality=90 if hq else 72, optimize=True)
                # V1.7.3：保留每行的图片路径与锚点。逐行 save 时 openpyxl 会
                # 反复读取同一图片文件，PIL 句柄可能被关闭导致
                # 「I/O operation on closed file」。每次 save 前用路径重建
                # XLImage（见 _rebuild_images），不用缓存的 Image 对象。
                if not hasattr(self, "_pending_images"):
                    self._pending_images = []
                self._pending_images.append((str(img_path),
                                             f"{get_column_letter(col_of[target_col])}{row_idx}"))
                img = XLImage(str(img_path))
                img.anchor = self._pending_images[-1][1]
                self.ws.add_image(img)
                # 列宽/行高调到能容纳图片：列宽字符数≈像素/7，行高磅≈像素*0.75
                letter = get_column_letter(col_of[target_col])
                need_w = new_w / 7.0 + 2
                cur_w = self.ws.column_dimensions[letter].width
                if cur_w is None or cur_w < need_w:
                    self.ws.column_dimensions[letter].width = min(need_w, 84 if hq else 36)
                need_h = new_h * 0.75 + 4
                cur_h = self.ws.row_dimensions[row_idx].height
                if cur_h is None or cur_h < need_h:
                    self.ws.row_dimensions[row_idx].height = min(need_h, 150 if hq else 70)
            except Exception:
                continue

    def _cleanup_images(self) -> None:
        import shutil
        d = getattr(self, "_image_dir", None)
        if d:
            shutil.rmtree(d, ignore_errors=True)
            self._image_dir = None

    def finish(self) -> None:
        if self.ws is not None and self.ws.max_row >= 1:
            self.ws.auto_filter.ref = f"A1:{get_column_letter(len(self.header))}{self.ws.max_row}"
        try:
            self._save()
        finally:
            self._cleanup_images()  # 图片已写入 xlsx，删除系统临时目录
        # V1.6.6：确认写入成功后才清空本轮增量日志，避免再点「恢复」重复追加。
        # 保存失败走不到这里，日志保持完整，供「恢复」补写。
        try:
            _rows_path(self.directory).write_text("", encoding="utf-8")
        except Exception:
            pass


def has_recoverable_rows(directory: str | Path) -> bool:
    rp = _rows_path(directory)
    return rp.exists() and rp.stat().st_size > 0


def _recover_field_images(directory: Path, row: dict, image_fields: list[str],
                          missing_value: str) -> dict[str, bytes]:
    """恢复时重截该行的手写原图（日志不存图片字节，只能按命名回找 PDF 重截）。

    V1.7.7 修复「恢复后图片大量缺失」：
      旧逻辑只给「值可疑/缺失」的字段截图，而正常扫描是六字段全部截图——
      导致值正常的字段在恢复后没有图片。这里改为**全部字段都截**，
      并按正常扫描同样的规则传 field_pages / start_page（乙方=合同正文首页、
      签订日期=末页、部门/日期=正文前两页），保证截图位置一致。
    """
    cands = []
    for key in ("新文件名", "原文件名"):
        name = str(row.get(key, "") or "").strip()
        if name and name != "（未改名）":
            cands.append(directory / name)
    path = next((p for p in cands if p.exists()), None)
    if path is None:
        return {}
    try:
        from .extractor.field_crop import FIELD_ANCHORS, crop_field_images
        from .extractor.ocr_rapid import find_contract_start_page, rapid_available

        # 与正常扫描一致：六字段全部截图（只排除不在 FIELD_ANCHORS 里的）
        targets = [nm for nm in image_fields if nm in FIELD_ANCHORS]
        if not targets:
            return {}

        # 定位合同正文首页，跳过前置审批表/考核登记表页
        sp = 0
        try:
            if rapid_available():
                sp = find_contract_start_page(path)
        except Exception:
            sp = 0

        # 与 main_window._capture_one 完全一致的页限定
        page_map: dict[str, list[int]] = {}
        if "乙方" in targets:
            page_map["乙方"] = [sp]
        if "签订日期" in targets:
            page_map["签订日期"] = [-1]
        if "开始日期" in targets:
            page_map["开始日期"] = [sp, sp + 1]
        if "结束日期" in targets:
            page_map["结束日期"] = [sp, sp + 1]
        if "用工部门" in targets:
            page_map["用工部门"] = [sp, sp + 1]

        return crop_field_images(path, targets,
                                 field_pages=page_map or None, start_page=sp)
    except Exception:
        return {}


def load_rows_from_log(directory: str | Path, mode: str) -> list[dict]:
    """读取增量日志里属于该模式的所有行（不改文件、不清日志）。

    供「恢复」补写 Excel 与「从日志重建预览」共用。
    """
    rp = _rows_path(directory)
    if not rp.exists():
        return []
    rows: list[dict] = []
    for line in rp.read_text(encoding="utf-8").splitlines():
        try:
            d = json.loads(line)
        except ValueError:
            continue
        if isinstance(d, dict) and d.get("mode") == mode and "row" in d:
            rows.append(d["row"])
    return rows


def recover_rows(directory: str | Path, mode: str, sheet_name: str, mode_label: str,
                 field_names: list[str], missing_value: str = "未知") -> int:
    """从 rows.jsonl 补写本轮尚未落盘的结果（Excel 被占用 / 中途失败后使用）。

    V1.6.6：日志里混有两类记录——行数据 ``{"row": ...}`` 与已成功落盘的计数
    ``{"saved": n}``。只补写 ``n`` 之后的行，避免把已经在表里的行再追加一遍。
    """
    rp = _rows_path(directory)
    if not rp.exists():
        return 0
    rows: list[dict] = []
    saved = 0
    for line in rp.read_text(encoding="utf-8").splitlines():
        try:
            d = json.loads(line)
        except ValueError:
            continue
        if not isinstance(d, dict) or d.get("mode") != mode:
            continue
        if "row" in d:
            rows.append(d["row"])
        elif "saved" in d:
            try:
                saved = max(saved, int(d["saved"] or 0))
            except (TypeError, ValueError):
                pass
    pending = rows[min(saved, len(rows)):]
    if not pending:
        return 0
    # V1.1.0 及以前的 jsonl 行没有「PDF 类型」键，补齐后写回保持一致
    for row in rows:
        row.setdefault("PDF 类型", mode_label)
    w = ExcelWriter(directory, mode, sheet_name, mode_label, field_names,
                    missing_value, strategy="append")
    w.prepare()   # 行已读进内存，这里清空/转存旧日志是安全的
    # 走 append_row：缺失值配色、列宽行高、手写原图与正常执行保持一致
    for row in pending:
        imgs = _recover_field_images(Path(directory), row, w.image_fields, missing_value)
        w.append_row(row, field_images=imgs, save=False)
    w.finish()
    return len(pending)


def _cell_text(cell) -> str:
    """把单元格值转成干净字符串；Excel 日期序列号/日期对象按显示文本处理。"""
    v = cell.value
    if v is None:
        return ""
    if hasattr(v, "strftime"):
        # 用户输入的日期被 Excel 存成日期对象 → 按 YYYY-MM-DD 读回
        try:
            return v.strftime("%Y-%m-%d")
        except Exception:
            return str(v)
    return str(v).strip()


def read_reviewed_values(path: str | Path, sheet_name: str,
                         field_names: list[str],
                         image_fields: tuple[str, ...] = REVIEW_IMAGE_FIELDS
                         ) -> dict[str, dict[str, str]]:
    """从人工复核后的 Excel 读回字段值，返回 {原文件名: {字段名: 值}}。

    V1.6.0：扫描阶段先把识别结果写进 Excel，人工直接在结果列修改；
    改名阶段读回这些值覆盖识别结果。只读取「结果列」（字段名），
    跳过原件图列；空单元格视为未改（返回空串，由调用方决定是否保留原值）。

    若表头缺少某字段（旧表），该字段不返回，调用方保留原识别值。
    """
    from openpyxl import load_workbook
    p = Path(path)
    if not p.exists():
        return {}
    try:
        wb = load_workbook(p, read_only=True, data_only=True)
    except Exception:
        return {}
    try:
        if sheet_name not in wb.sheetnames:
            return {}
        ws = wb[sheet_name]
        rows = ws.iter_rows(values_only=False)
        try:
            header = [_cell_text(c) for c in next(rows)]
        except StopIteration:
            return {}
        # 列索引：原文件名 + 各字段结果列（排除原件图列）
        try:
            name_idx = header.index("原文件名")
        except ValueError:
            name_idx = 0
        field_idx: dict[str, int] = {}
        for f in field_names:
            # V1.6.5：新表头结果列为「字段名（复核）」，同时兼容旧表头「字段名」
            h = result_col_name(f) if result_col_name(f) in header else f
            if h in header:
                field_idx[f] = header.index(h)
        out: dict[str, dict[str, str]] = {}
        for row in rows:
            if name_idx >= len(row):
                continue
            key = _cell_text(row[name_idx])
            if not key:
                continue
            vals: dict[str, str] = {}
            for f, idx in field_idx.items():
                if idx < len(row):
                    vals[f] = _cell_text(row[idx])
            out[key] = vals
        return out
    finally:
        try:
            wb.close()
        except Exception:
            pass


def read_reviewed_rows(path: str | Path, sheet_name: str,
                       field_names: list[str]) -> list[dict]:
    """按表格顺序读回复核表的每一行，供改名阶段做「原文件名/新文件名/行序号」匹配。

    V1.7.10：read_reviewed_values 只以「原文件名」为键；一旦用户重新扫描或走
    「恢复」，results 里的文件名变成已改过的新名，就匹配不上复核值，导致
    乙方仍是 xxN/错字、final 里名字不变。这里额外保留「新文件名」和行号，
    让改名阶段能兜底匹配到用户改过的复核值。

    返回: [{"原文件名":.., "新文件名":.., "fields":{字段:值}}, ...]（保序）
    """
    from openpyxl import load_workbook
    p = Path(path)
    if not p.exists():
        return []
    try:
        wb = load_workbook(p, read_only=True, data_only=True)
        try:
            if sheet_name not in wb.sheetnames:
                return []
            ws = wb[sheet_name]
            rows = ws.iter_rows(values_only=False)
            try:
                header = [_cell_text(c) for c in next(rows)]
            except StopIteration:
                return []
            idx = {h: i for i, h in enumerate(header)}
            oi = idx.get("原文件名")
            ni = idx.get("新文件名")
            fi = {}
            for f in field_names:
                h = result_col_name(f) if result_col_name(f) in idx else f
                if h in idx:
                    fi[f] = idx[h]
            out: list[dict] = []
            for row in rows:
                def get(i, default=""):
                    return _cell_text(row[i]) if i is not None and i < len(row) else default
                original = get(oi)
                if not original and ni is None:
                    continue
                out.append({
                    "原文件名": original,
                    "新文件名": get(ni),
                    "fields": {f: get(i) for f, i in fi.items()},
                })
            return out
        finally:
            wb.close()
    except Exception:
        return []


def read_current_filenames(path: str | Path, sheet_name: str) -> dict[str, str]:
    """读复核表「原文件名 → 新文件名」映射（新文件名=上次改名后磁盘上的当前名）。

    V1.7.7：用于二次改名时重新定位源文件——第一次改名后磁盘文件已是新名，
    而 results 里的 path 仍是旧路径，直接用会「源文件已不存在」而改名失败。
    """
    from openpyxl import load_workbook
    p = Path(path)
    if not p.exists():
        return {}
    try:
        wb = load_workbook(p, read_only=True, data_only=True)
        try:
            if sheet_name not in wb.sheetnames:
                return {}
            ws = wb[sheet_name]
            rows = ws.iter_rows(values_only=False)
            header = [_cell_text(c) for c in next(rows)]
            oi = header.index("原文件名") if "原文件名" in header else None
            ni = header.index("新文件名") if "新文件名" in header else None
            if oi is None or ni is None:
                return {}
            out: dict[str, str] = {}
            for row in rows:
                if max(oi, ni) >= len(row):
                    continue
                old, new = _cell_text(row[oi]), _cell_text(row[ni])
                if old and new and new != "（未改名）":
                    out[old] = new
            return out
        finally:
            wb.close()
    except Exception:
        return {}


def update_excel_after_rename(path: str | Path, sheet_name: str,
                              new_names: dict[str, str]) -> int:
    """改名完成后，按「原文件名」匹配把最终新文件名写回 Excel。

    V1.6.0：复核表在扫描阶段已写好（含字段值与截图），改名阶段只更新
    「新文件名」/「提取状态」列，绝不覆盖人工复核过的字段值。
    用普通模式加载以保留嵌入图片；返回更新行数。
    """
    from openpyxl import load_workbook
    p = Path(path)
    if not p.exists() or not new_names:
        return 0
    try:
        wb = load_workbook(p)   # 不用 data_only，避免图片/格式丢失
    except Exception:
        return 0
    try:
        if sheet_name not in wb.sheetnames:
            return 0
        ws = wb[sheet_name]
        header = [_cell_text(c) for c in ws[1]]
        try:
            name_idx = header.index("原文件名") + 1
            new_idx = header.index("新文件名") + 1
        except ValueError:
            return 0
        updated = 0
        for r in range(2, ws.max_row + 1):
            key = _cell_text(ws.cell(row=r, column=name_idx))
            if key in new_names:
                ws.cell(row=r, column=new_idx, value=new_names[key])
                updated += 1
        if updated:
            wb.save(p)
        return updated
    finally:
        try:
            wb.close()
        except Exception:
            pass


# V1.7.6：改名成功后额外输出一张「最终表」——每个标签只有一列（人工复核后的
# 最终文字值），不含任何图片。与扫描阶段的复核表（字段两列：复核值 + 原图）区分：
# 复核表 = 信息汇总.xlsx（出表时给人对照截图复核），
# 最终表 = 信息汇总_最终.xlsx（改名完成后交付，纯文字、可直接用于台账）。
FINAL_FILE_NAME = "信息汇总_最终.xlsx"
# V1.7.11：按用户给的样例重构 final 表头——
# 「合同名 + 各字段（开始/结束日期合并为「期限」一列）+ 签订日期 + 用工部门」，
# 去掉「处理时间 / PDF 类型」；表头统一浅绿色。
FINAL_NAME_COL = "合同名"
FINAL_TERM_COL = "期限"          # 开始日期 至 结束日期
_FINAL_HEAD_FILL = "E2EFDA"      # 浅绿：统一表头
_FINAL_COL_WIDTH = {
    "合同名": 42, "身份证号": 22, "期限": 26,
    "签订日期": 14, "用工部门": 14, "乙方": 12, "合同类型": 14,
}


def _final_columns(field_names: list[str]) -> list[str]:
    """由复核表字段名生成最终表列：合同名 + 字段（起止合并为期限）。"""
    cols = [FINAL_NAME_COL]
    inserted = False
    for f in field_names:
        if f in ("开始日期", "结束日期"):
            if not inserted:
                cols.append(FINAL_TERM_COL)
                inserted = True
            continue
        cols.append(f)
    return cols


def _final_field_values(field_names: list[str], get) -> list:
    """按 _final_columns 的顺序取值；期限 = 开始日期 至 结束日期。"""
    vals = []
    inserted = False
    s = get("开始日期") if "开始日期" in field_names else ""
    e = get("结束日期") if "结束日期" in field_names else ""
    for f in field_names:
        if f in ("开始日期", "结束日期"):
            if not inserted:
                vals.append(f"{s} 至 {e}" if (s and e) else (s or e))
                inserted = True
            continue
        vals.append(get(f))
    return vals


def _final_style(ws, header: list[str]) -> None:
    """统一设置 final 表头配色、列宽、行高（让所有信息都能显示出来）。"""
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=_FINAL_HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 26
    ws.freeze_panes = "A2"
    for i, name in enumerate(header, 1):
        ws.column_dimensions[get_column_letter(i)].width = _FINAL_COL_WIDTH.get(
            name, max(14, min(28, len(name) * 2 + 10)))
    # 数据行：允许换行，给足行高显示完整内容
    for r in range(2, ws.max_row + 1):
        ws.row_dimensions[r].height = 24
        for c in ws[r]:
            c.alignment = Alignment(vertical="center", wrap_text=True)


def _recalc_name_person(old_name: str, template: str, person: str) -> str:
    """用复核后的乙方值替换文件名里的乙方片段（xxN/未知/OCR错字都覆盖）。

    仅当模板含 {乙方}、person 是可信中文姓名（2~5 字）、且能从 old_name 中
    按模板结构定位乙方片段时替换；否则原样返回，绝不误伤自定义模板。
    """
    if not old_name or not template or "{乙方}" not in template or not person:
        return old_name
    if not re.fullmatch(r"[\u4e00-\u9fff·]{2,5}", person):
        return old_name
    parts = re.split(r"(\{[^{}]+\})", template)
    rp = []
    for seg in parts:
        if seg == "{乙方}":
            rp.append("(?P<person>.+?)")
        elif re.fullmatch(r"\{[^{}]+\}", seg):
            rp.append(".+?")
        else:
            rp.append(re.escape(seg))
    try:
        m = re.match("^" + "".join(rp) + r"(\.[^.]+)?$", old_name)
        if not m:
            return old_name
        return old_name[:m.start("person")] + person + old_name[m.end("person"):]
    except Exception:
        return old_name


def write_final_excel(directory: str | Path, results: list, records: list,
                      *, sheet_name: str, mode_label: str,
                      field_names: list[str], missing_value: str = "未知",
                      template: str = "") -> Path | None:
    """改名完成后写出/刷新最终纯文字表，返回路径；失败返回 None。

    表结构（v1.7.11）：合同名 + 各字段（开始/结束合并为「期限」一列），
    无图片、无处理时间/PDF 类型等尾巴列；表头统一浅绿色。

    **权威数据源 = 复核表《信息汇总.xlsx》**（V1.7.7 修复）：
    复核表保存了所有批次的行、用户改过的复核值、改名后写回的新文件名。
    每次改名后都从复核表**全量重读**生成 final，因此用户在前面批次复核表里
    改过的值，会在后续任一批改名时同步进 final（旧实现只取本批 results、
    历史行读旧 final 文件，导致前面改的值永远不更新）。

    - 以「新文件名」为唯一键去重，始终只有一份 final 表。
    - 复核表读不出来时兜底用本批 results/records + 已有 final。
    绝不影响改名主流程——异常一律吞掉返回 None，由调用方记日志。
    """
    from openpyxl import Workbook, load_workbook
    from datetime import datetime
    try:
        d = Path(directory)
        d.mkdir(parents=True, exist_ok=True)
        header = _final_columns(field_names)
        out = d / FINAL_FILE_NAME
        review = d / FILE_NAME     # 权威源：信息汇总.xlsx

        # 1) 以复核表为权威源，全量读取所有行（含用户改过的值与写回的新文件名）
        merged: dict[str, list] = {}
        review_ok = False
        if review.exists():
            try:
                wb = load_workbook(review, read_only=True, data_only=True)
                ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active
                rows_iter = ws.iter_rows(values_only=False)
                rh = [_cell_text(c) for c in next(rows_iter)]
                idx = {h: i for i, h in enumerate(rh)}
                ni = idx.get("新文件名")
                fi = {}
                for f in field_names:
                    h = result_col_name(f) if result_col_name(f) in idx else f
                    if h in idx:
                        fi[f] = idx[h]
                if ni is not None:
                    review_ok = True
                    person_idx = fi.get("乙方")
                    for row in rows_iter:
                        def get(i, default=""):
                            return _cell_text(row[i]) if i is not None and i < len(row) else default
                        def fget(f, default=""):
                            return get(fi.get(f), default)
                        new_name = get(ni)
                        if not new_name or new_name == "（未改名）":
                            continue
                        # V1.7.10 一致性校正：乙方列已有可信中文姓名时，用它以模板
                        # 重算新文件名的乙方片段——覆盖 xxN/未知 与 OCR 错字。
                        if person_idx is not None and template:
                            person = get(person_idx)
                            fixed = _recalc_name_person(new_name, template, person)
                            if fixed != new_name:
                                new_name = fixed
                        vals = _final_field_values(field_names, fget)
                        merged[new_name] = [new_name, *vals]
                wb.close()
            except Exception:
                review_ok = False

        # 2) 兜底：复核表不可用 → 本批 results/records + 已有 final 迁移
        if not review_ok:
            rec_by_original: dict[str, object] = {}
            for rec in records or ():
                rec_by_original[str(getattr(rec, "original", ""))] = rec
            fallback_rows: list[list] = []
            for r in results or ():
                rec = rec_by_original.get(str(getattr(r, "original_name", "")), None)
                status = str(getattr(rec, "status", "")) if rec else ""
                if status in ("planned", "done", "unchanged"):
                    new_name = str(getattr(rec, "new_name", "")) or r.original_name
                elif status == "skipped":
                    new_name = "（未改名）"
                else:
                    new_name = r.original_name
                def vget(fname, default=""):
                    fr = r.fields.get(fname)
                    return (fr.value if fr is not None and not fr.is_missing else missing_value)
                row = [new_name, *_final_field_values(field_names, vget)]
                fallback_rows.append(row)
            existing_rows: list[list] = []
            if out.exists():
                try:
                    wb = load_workbook(out)
                    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active
                    old_header = [_cell_text(c) for c in ws[1]]
                    idx = {h: i for i, h in enumerate(old_header)}
                    name_key = FINAL_NAME_COL if FINAL_NAME_COL in idx else "新文件名"
                    for i in range(2, ws.max_row + 1):
                        old = [_cell_text(ws.cell(row=i, column=j)) for j in range(1, len(old_header) + 1)]
                        def take(key, default=""):
                            k = idx.get(key)
                            return old[k] if k is not None and k < len(old) else default
                        nk = take(name_key)
                        def eget(f, default=""):
                            if f in ("开始日期", "结束日期") and FINAL_TERM_COL in idx:
                                term = take(FINAL_TERM_COL)
                                parts = re.split(r"\s+至\s+", term)
                                return parts[0] if f == "开始日期" and len(parts) > 0 else (
                                    parts[1] if f == "结束日期" and len(parts) > 1 else "")
                            return take(f, default)
                        existing_rows.append([nk, *_final_field_values(field_names, eget)])
                    wb.close()
                except Exception:
                    existing_rows = []
            for row in existing_rows + fallback_rows:
                key = row[0] or "__blank__"
                merged[key] = row

        # 3) 写出（覆盖同一文件，始终只有一份 final，新文件名唯一）
        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name
        ws.append(header)
        for row in merged.values():
            ws.append(row)
        _final_style(ws, header)
        wb.save(out)
        wb.close()
        return out
    except Exception:
        return None


# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------
# V1.8.3 经济类合同两阶段工作流：复核表（复核表.xlsx）→ 复核 → 改名 → 汇总表
# ---------------------------------------------------------------------------
# V1.8.3：经济合同复核表列名——四字段的复核列加「（复核）」后缀、图片列「（识别结果）」
_ECON_IMAGE_FIELDS = ("合同编码", "合同名称", "甲方", "乙方")


def _econ_review_col(field_name: str) -> str:
    return field_name + RESULT_COL_SUFFIX      # 字段名（复核）


def _econ_image_col(field_name: str) -> str:
    return field_name + IMAGE_COL_SUFFIX       # 字段名（识别结果）


# 复核表可见列（严格按需求顺序）；四字段各展开「（复核）+（识别结果）图片」两列。
ECONOMIC_REVIEW_COLS = ["件号", "新文件名"]
for _f in _ECON_IMAGE_FIELDS:
    ECONOMIC_REVIEW_COLS.extend([_econ_review_col(_f), _econ_image_col(_f)])
ECONOMIC_REVIEW_COLS.extend(["丙方", "日期", "页数", "备注"])

# 隐藏在最后一列的匹配键（改名字段名会变，用原文件名做锚点）
_ECON_KEY_COL = "原文件名"
# 经济合同四字段在 results.fields 里的来源字段名
_ECON_FIELD_SOURCE = {
    "合同编码": "中心合同编码",
    "合同名称": "合同名称",
    "甲方": "__fixed_party_a__",
    "乙方": "对方单位",
}
# 复核表表头分色：字段复核列绿、图片列浅蓝、其它灰蓝
_ECON_FILL_REVIEW = PatternFill("solid", fgColor="E2EFDA")
_ECON_FILL_IMAGE = PatternFill("solid", fgColor="DDEBF7")
_ECON_FILL_PLAIN = PatternFill("solid", fgColor="F2F2F2")


def _econ_field_value(r, field_name: str, missing_value: str) -> str:
    """从经济合同结果取一个复核字段的值。"""
    from .economic import ECONOMIC_PARTY_A
    src = _ECON_FIELD_SOURCE[field_name]
    if src == "__fixed_party_a__":
        return ECONOMIC_PARTY_A
    fr = r.fields.get(src) if hasattr(r, "fields") else None
    return (fr.value if fr is not None and not fr.is_missing else "") or ""


def write_economic_review(directory: str | Path, results: list,
                          *, missing_value: str = "未知") -> Path:
    """扫描阶段输出经济合同复核表「复核表.xlsx」。

    每份 PDF 一行：件号（按编码升序）、识别字段值 + 四字段原图、
    页数 = PDF 实际页数；丙方/日期/备注留空。原文件名做隐藏匹配列。
    """
    from .economic import (ECONOMIC_REVIEW_NAME, ECONOMIC_SHEET,
                           economic_sort_key)
    d = Path(directory)
    d.mkdir(parents=True, exist_ok=True)
    path = d / ECONOMIC_REVIEW_NAME

    ordered = sorted(results or (), key=economic_sort_key)
    wb = Workbook()
    ws = wb.active
    ws.title = ECONOMIC_SHEET
    header = ECONOMIC_REVIEW_COLS + [_ECON_KEY_COL]
    ws.append(header)

    for i, r in enumerate(ordered, 1):
        # 新文件名先用识别的「编码 名称」预填（用户改复核列后，改名时再按复核值重算）
        code_val = _econ_field_value(r, "合同编码", missing_value)
        name_val = _econ_field_value(r, "合同名称", missing_value)
        proposed = f"{code_val} {name_val}".strip() if (code_val or name_val) else ""
        values = {
            "件号": i,
            "新文件名": proposed + ".pdf" if proposed else "",
            "丙方": "", "日期": "", "备注": "",
            "页数": "",
        }
        # 四字段复核值（列名为「字段名（复核）」）
        for f in _ECON_IMAGE_FIELDS:
            values[_econ_review_col(f)] = _econ_field_value(r, f, missing_value)
        # 页数直接取 PDF 页数字段
        pages_fr = getattr(r, "fields", {}).get("页数")
        if pages_fr is not None and not pages_fr.is_missing:
            values["页数"] = pages_fr.value
        row = []
        for col in ECONOMIC_REVIEW_COLS:
            row.append(values.get(col, ""))
        row.append(getattr(r, "original_name", ""))
        ws.append(row)
        # 图片写入对应图片列：统一缩放到单元格宽度内，禁止覆盖相邻字段
        excel_row = i + 1
        for f in _ECON_IMAGE_FIELDS:
            img = (getattr(r, "field_images", {}) or {}).get(f)
            if not img:
                continue
            try:
                from io import BytesIO
                from PIL import Image as PILImage
                from openpyxl.drawing.image import Image as XLImage
                pil = PILImage.open(BytesIO(img))
                # 关键：不缩小图片像素数据（保留 DPI300 高分辨率），只设置
                # Excel 里的显示尺寸，放大查看仍清晰。显示宽高控制在列宽行高内，
                # 不覆盖相邻字段。
                max_w, max_h = 195, 100
                ratio = min(max_w / pil.width, max_h / pil.height, 1.0)
                show_w, show_h = max(1, int(pil.width * ratio)), max(1, int(pil.height * ratio))
                xim = XLImage(BytesIO(img))
                xim.width, xim.height = show_w, show_h
                img_col = ECONOMIC_REVIEW_COLS.index(_econ_image_col(f)) + 1
                ws.add_image(xim, f"{get_column_letter(img_col)}{excel_row}")
            except Exception:
                pass

    _style_economic_review(ws)
    try:
        wb.save(path)
    finally:
        wb.close()
    return path


def _style_economic_review(ws) -> None:
    """复核表样式：表头分色、列宽自适应、行高给足图片、隐藏匹配列。"""
    from openpyxl.utils import get_column_letter
    for c in ws[1]:
        name = _cell_text(c)
        c.font = Font(bold=True)
        if name.endswith(IMAGE_COL_SUFFIX):
            c.fill = _ECON_FILL_IMAGE
        elif name.endswith(RESULT_COL_SUFFIX):
            c.fill = _ECON_FILL_REVIEW
        else:
            c.fill = _ECON_FILL_PLAIN
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 26
    ws.freeze_panes = "A2"
    widths = {"件号": 7, "新文件名": 42, "丙方": 12, "日期": 12, "页数": 8, "备注": 16}
    # 复核列宽按字段给足，图片列固定窄宽（图已缩放到列内，不会覆盖其它字段）
    field_widths = {_econ_review_col("合同编码"): 16, _econ_review_col("合同名称"): 36,
                    _econ_review_col("甲方"): 34, _econ_review_col("乙方"): 34}
    for idx, col in enumerate(ECONOMIC_REVIEW_COLS, 1):
        if col.endswith(IMAGE_COL_SUFFIX):
            width = 28
        else:
            width = widths.get(col) or field_widths.get(col, 14)
        ws.column_dimensions[get_column_letter(idx)].width = width
    # 匹配列隐藏
    ws.column_dimensions[get_column_letter(len(ECONOMIC_REVIEW_COLS) + 1)].hidden = True
    for r in range(2, ws.max_row + 1):
        ws.row_dimensions[r].height = 82   # 图片显示高 ≤100px≈75pt，留余量
        for c in ws[r]:
            c.alignment = Alignment(vertical="center", wrap_text=True)


def read_economic_reviewed(path: str | Path) -> dict[str, dict]:
    """读回经济合同复核表，返回 {原文件名: {字段: 值}}。

    键为隐藏的「原文件名」列；四字段取复核列（非图片列）。
    """
    from openpyxl import load_workbook
    p = Path(path)
    out: dict[str, dict] = {}
    if not p.exists():
        return out
    try:
        wb = load_workbook(p, read_only=True, data_only=True)
        try:
            ws = wb.active
            rows = ws.iter_rows(values_only=True)
            header = [str(c).strip() if c is not None else "" for c in next(rows)]
            if _ECON_KEY_COL not in header:
                return out
            def text(v):
                if v is None:
                    return ""
                if hasattr(v, "strftime"):
                    try:
                        return v.strftime("%Y-%m-%d")
                    except Exception:
                        return str(v)
                return str(v).strip()
            ki = header.index(_ECON_KEY_COL)
            # 兼容两种列名：新版「字段名（复核）」与旧版「字段名」
            fi = {}
            for f in _ECON_IMAGE_FIELDS:
                col = _econ_review_col(f)
                if col in header:
                    fi[f] = header.index(col)
                elif f in header:
                    fi[f] = header.index(f)
            ni = header.index("新文件名") if "新文件名" in header else None
            for row in rows:
                if ki >= len(row):
                    continue
                key = text(row[ki])
                if not key:
                    continue
                vals = {f: text(row[i]) if i < len(row) else "" for f, i in fi.items()}
                if ni is not None and ni < len(row):
                    vals["新文件名"] = text(row[ni])
                out[key] = vals
            return out
        finally:
            wb.close()
    except Exception:
        return out


# V1.8.3 经济类合同最终表：汇总表.xlsx
# ---------------------------------------------------------------------------
_ECON_FINAL_FILLS = {
    "件号": PatternFill("solid", fgColor="D9E2F3"),
    "文件名": PatternFill("solid", fgColor="E2EFDA"),
    "合同编号": PatternFill("solid", fgColor="FCE4D6"),
    "合同名称": PatternFill("solid", fgColor="FFF2CC"),
    "甲方": PatternFill("solid", fgColor="E4DFEC"),
    "乙方": PatternFill("solid", fgColor="DDEBF7"),
    "丙方": PatternFill("solid", fgColor="F2F2F2"),
    "日期": PatternFill("solid", fgColor="F2F2F2"),
    "页数": PatternFill("solid", fgColor="D9E2F3"),
    "备注": PatternFill("solid", fgColor="F2F2F2"),
}


def write_economic_summary(directory: str | Path, results: list,
                           *, records=None, missing_value: str = "未知",
                           use_review: bool = True) -> Path:
    """改名后写最终表「汇总表.xlsx」。

    use_review=True（默认，两阶段）：以复核表为权威源；
    use_review=False（一键处理）：跳过复核表，直接用识别字段值。

    列：件号 / 文件名 / 合同编号 / 合同名称 / 甲方 / 乙方 / 丙方 / 日期 / 页数 / 备注。
    - 合同编码/合同名称/乙方 取复核表复核列（人改过的值）；无复核表时回落识别值；
    - 件号从 1 开始，按合同编码序号升序重排；
    - 文件名取改名后的实际名称；甲方固定；页数 = PDF 实际页数；丙方/日期/备注空；
    - 表头统一同色，列宽自适应。
    """
    from .economic import (ECONOMIC_FILE_NAME, ECONOMIC_HEADER,
                           ECONOMIC_PARTY_A, ECONOMIC_SHEET, ECONOMIC_REVIEW_NAME,
                           economic_sort_key)
    d = Path(directory)
    d.mkdir(parents=True, exist_ok=True)
    path = d / ECONOMIC_FILE_NAME

    # 原文件名 → 改名后的实际文件名（优先用改名计划/执行结果里的 new_name）
    name_map: dict[str, str] = {}
    for rec in records or ():
        new_name = getattr(rec, "new_name", "") or ""
        status = getattr(rec, "status", "")
        if new_name and status in ("planned", "done", "unchanged"):
            name_map[str(getattr(rec, "original", ""))] = new_name

    # 复核表为权威源（一键处理时跳过，直接用识别值）
    reviewed = read_economic_reviewed(d / ECONOMIC_REVIEW_NAME) if use_review else {}

    rows = []
    for r in results or ():
        if getattr(r, "doc_status", "") in SKIP_DOC_STATUSES:
            continue
        def val(name: str, r=r) -> str:
            fr = r.fields.get(name)
            return fr.value if fr is not None and not fr.is_missing else ""
        original = getattr(r, "original_name", "")
        rv = reviewed.get(original, {})
        code = rv.get("合同编码") or val("中心合同编码")
        name = rv.get("合同名称") or val("合同名称")
        party = rv.get("乙方") or val("对方单位")
        fname = name_map.get(original, rv.get("新文件名") or original)
        pages = val("页数")
        # 让排序键用复核后的编码：伪造一个带 fields 的对象
        class _R:
            fields = {"中心合同编码": type("F", (), {
                "value": code, "is_missing": not bool(code)})()}
        rows.append((_R(), fname, code, name, party, pages))
    rows.sort(key=lambda x: economic_sort_key(x[0]))

    if path.exists():
        try:
            wb = load_workbook(path)
            ws = wb.worksheets[0]
            # 清空旧行，保留工作簿里的其它 sheet 与名称（用户模板）
            if ws.max_row > 1:
                ws.delete_rows(2, ws.max_row - 1)
        except Exception:
            wb = Workbook()
            ws = wb.active
            ws.title = ECONOMIC_SHEET
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = ECONOMIC_SHEET
    for c, v in enumerate(ECONOMIC_HEADER, 1):
        cell = ws.cell(row=1, column=c, value=v)
        cell.font = Font(bold=True)
        cell.fill = _HEADER_FILL   # v1.8.3：汇总表表头统一同色
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24
    ws.freeze_panes = "A2"

    for i, (_r, fname, code, name, party, pages) in enumerate(rows, 1):
        page_val = int(pages) if str(pages).isdigit() else (pages or missing_value)
        ws.append([i, fname or missing_value, code or missing_value,
                   name or missing_value, ECONOMIC_PARTY_A,
                   party or missing_value, "", "", page_val, ""])
        for c in range(1, len(ECONOMIC_HEADER) + 1):
            ws.cell(row=i + 1, column=c).alignment = Alignment(
                vertical="center", wrap_text=False)

    widths = {"件号": 7, "文件名": 46, "合同编号": 15, "合同名称": 44,
              "甲方": 36, "乙方": 36, "丙方": 12, "日期": 12, "页数": 8, "备注": 16}
    for idx, h in enumerate(ECONOMIC_HEADER, 1):
        ws.column_dimensions[get_column_letter(idx)].width = widths.get(h, 14)

    try:
        wb.save(path)
    except PermissionError as exc:
        raise ExcelBusyError(
            "无法保存「汇总表.xlsx」：该文件正被 Excel 打开，请关闭后重试。"
        ) from exc
    finally:
        try:
            wb.close()
        except Exception:
            pass
    return path
