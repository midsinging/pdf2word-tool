# -*- coding: utf-8 -*-
"""
PDF 转 Excel 主流程：把 PDF 里的表格抽出来，落成 .xlsx。

与「PDF 转 Word」共用同一套表格识别与修正算法，差别只在取舍：
  - Word 要保留版面，所以表格之外还有段落；
  - Excel 只要表格，所以**没识别到表格就明确失败**，绝不交一个空工作簿。

两条取表路径：
  文字版  pdfplumber 找线/对齐 -> fix_table 修正（与 Word 路径完全同一条代码）
  扫描件  渲染 -> 转正 -> OCR -> rebuild_table 重建带框表格（一期边界同上）

跨页续表：
  公文台账最常见的样子是"一张表跨两页、第二页再印一遍表头"。
  在 Word 里这是两张表，在 Excel 里必须是一张 —— 否则用户没法筛选、求和。
  合并判据严格到近乎保守：**相邻页 + 列数相同 + 首行与首表表头逐字相同**，
  三条都满足才并，并且丢掉重复的那行表头。不完全相同的保持两张表，不猜。
"""

from __future__ import annotations

import os
import re
import time
from dataclasses import dataclass, field
from typing import Callable, Dict, List, Optional

import pdfplumber
import pypdfium2 as pdfium

from ..infra.errors import CancelledError, CorruptedPdfError, NoTableFoundError, Pdf2WordError
from ..infra.limits import MAX_FILE_BYTES, MAX_PAGES
from ..infra.naming import resolve_before_save
from ..infra.probe import probe
from .hints import build_xlsx_hints
from .scanpage import estimate_photo_likelihood, read_scanned_page, scan_page_items
from .textpage import is_scanned_page, text_page_items
from .xlsx_writer import MAX_CELL_CHARS, finalize, new_workbook, save, write_document_sheet

ProgressCallback = Callable[[int, int, str], None]
CancelCheck = Callable[[], bool]

SOURCE_TEXT = "text"
SOURCE_SCAN = "scan"

# 表格框外的字符数达到这个量，才算"这页是正文与表格混排"（只作提示，内容都会导出）。
#
# 定 30 是实测出来的，不是拍的：
#   - 纯表格页的框外文字是标题 + 页码，实测 12 字/页（跨页样本两页 25 字）、
#     扫描纯表格页 14 字；按 8 字判会把每一份纯表格文档都报成"混排"，
#     提示一旦变成每份文件都出现，用户就再也不看了。
#   - 真有正文的页：混排样本 202 字/页，一段通知正文至少三四十字，30 字拦得住。
# 按页判断（每页各自比阈值），不是全文档累计 —— 否则十页各 25 字的纯表格件会被合计误判。
MIXED_TEXT_MIN = 30


@dataclass
class TableBlock:
    """从某一页（或连续几页）取到的一张表。"""

    page_start: int  # 1 起
    page_end: int
    rows: List[List[str]] = field(default_factory=list)
    source: str = SOURCE_TEXT
    order_in_page: int = 1
    merged_from: int = 1  # 由几张物理表合并而来（跨页续表 > 1）
    # 是不是所在页的第一张 / 最后一张表。跨页合并只允许"页末表 -> 次页首表"，
    # 否则同页两张独立表时，第二张会被和次页首表并成一张（自检实证过）。
    # 默认都为 True，等价于"单页只有这一张表"，直接构造 TableBlock 的测试不受影响。
    first_in_page: bool = True
    last_in_page: bool = True
    # 合并单元格矩形 (r1,c1,r2,c2)，扫描件表格从线缺失推断而来；
    # 跨页续表合并后只保留首表的（续表的行接在下面，矩形不再对应）。
    merges: Optional[List[tuple]] = None

    @property
    def n_cols(self) -> int:
        return max((len(r) for r in self.rows), default=0)

    @property
    def header(self) -> List[str]:
        if not self.rows:
            return []
        return [_cell_text(c) for c in self.rows[0]]


def _cell_text(value) -> str:
    if value is None:
        return ""
    return str(value).replace("\r", " ").replace("\n", " ").strip()


def _norm_row(row) -> List[str]:
    return [_cell_text(c) for c in row]


def new_stats() -> dict:
    return {
        "pages": 0,
        "text_pages": 0,
        "scanned_pages": 0,
        "pages_without_table": 0,
        "mixed_pages": 0,
        "paragraphs": 0,
        "text_tables": 0,
        "scan_tables": 0,
        "scan_table_cells": 0,
        "scan_table_failed": {},
        "rotated_pages": 0,
        # 二期：倾角矫正（歪页转正后再找表）
        "deskewed_pages": 0,
        "deskew_angles": [],
        # 下面这些是共享解析层（text_page_items / scan_page_items）会写的键，
        # 漐一个就是 KeyError —— 新统计键必须同步 new_stats / 消费端两处
        "table_fixes": [],
        "table_titles_recovered": 0,
        "table_strategy": None,
        "table_fill_rate": None,
        "tables_rejected": {},
        "merge_decisions": [],
        "ocr_low_lines": 0,
        "two_column_pages": 0,
        "tables": 0,
        "merged_tables": 0,
        "ambiguous_continuations": 0,
        "sheets": 0,
        "rows": 0,
        "data_rows": 0,
        "cols": 0,
        "cells": 0,
        "long_cells": 0,
        "table_titles": 0,
        "ocr_scores": [],
        "photo_scores": [],
        "sheet_titles": [],
        # 四期：scan_page_items 会写的版式键（转 Excel 只看表格，但要保证键齐）
        "type_sizes": {},
        "body_sizes": [],
        "heavy_lines": 0,
        "dedup_paragraphs": 0,
        "upscaled_pages": 0,
        "rescanned_lines": 0,
        "form_lines_joined": 0,
    }


def _finalize_stats(stats: dict, seconds: float) -> dict:
    stats["seconds"] = round(seconds, 2)
    # 四期新增的版式键：转 Excel 只用表格，但统计要收干净（列表不该进报告）
    stats.pop("body_sizes", None)
    stats.pop("type_sizes", None)
    scores = stats.pop("ocr_scores", [])
    if scores:
        stats["ocr_avg"] = round(sum(scores) / len(scores), 4)
        stats["ocr_min"] = round(min(scores), 4)
    photos = stats.pop("photo_scores", [])
    if photos:
        stats["photo_avg"] = round(sum(photos) / len(photos), 3)
    stats["scan_table_failed"] = dict(stats.get("scan_table_failed") or {})
    decisions = stats.pop("merge_decisions", [])
    stats["merge_yes"] = sum(1 for d in decisions if d[2])
    stats["merge_no"] = sum(1 for d in decisions if not d[2])
    return stats


# ---------------------------------------------------------------- 取内容流


def _note_mixed_page(stats: dict, has_table: bool, para_chars: int) -> None:
    """表与正文同页且正文不短 → 记一笔"这页是混排"（内容现在都会导出，只作提示）。"""
    if has_table and para_chars >= MIXED_TEXT_MIN:
        stats["mixed_pages"] += 1


def _text_page_stream(page, page_no: int, stats: dict) -> List[dict]:
    """
    文字版：一页的有序内容流（段落 / 表标题 / 表格），与 Word 路径同一套解析。

    表格包成 TableBlock 塞进流里（带页码与页内序号，跨页合并要用），
    段落与标题原样带上。表外正文多时记 mixed_pages。
    """
    items = text_page_items(page, stats)
    out: List[dict] = []
    order = 0
    para_chars = 0
    for it in items:
        if it["kind"] == "table":
            order += 1
            stats["text_tables"] += 1
            blk = TableBlock(
                page_start=page_no,
                page_end=page_no,
                rows=[_norm_row(r) for r in it["rows"]],
                source=SOURCE_TEXT,
                order_in_page=order,
                merges=it.get("merges"),
            )
            out.append({"kind": "table", "y": it.get("y", 0), "block": blk})
        elif it["kind"] == "title":
            stats["table_titles"] += 1
            out.append(it)
        else:
            para_chars += len(it["para"].get("text", ""))
            out.append(it)
    _note_mixed_page(stats, bool(order), para_chars)
    return out


def _scan_page_stream(pdfium_doc, page_idx: int, page_no: int, stats: dict) -> List[dict]:
    """扫描件：一页的有序内容流（渲染 -> 转正 -> OCR -> 表格重建），失败原因照实记。"""
    pil, items, _angle = read_scanned_page(pdfium_doc, page_idx, stats)
    stats["photo_scores"].append(estimate_photo_likelihood(pil))
    # 置信度不在这里按文本块记：段落级的分数由 scan_page_items -> _paras_from_items
    # 记一次（Word 路径也是这样）。两处都记会让 Excel 的 ocr_avg 把"块分"和"段分"
    # 混在一个平均里，同一份文件两个页签显示的置信度对不上。
    if not items:
        return []

    # with_images=False：Excel 不插图（13.5 第 3 条）。顺带避免"图里的字被剔掉" ——
    # 印章压住的落款在 Excel 里应当以文字保留，剔掉就是丢数据。
    page_items = scan_page_items(pil, items, stats, with_images=False)
    out: List[dict] = []
    para_chars = 0
    has_table = False
    for it in page_items:
        if it["kind"] == "table":
            has_table = True
            blk = TableBlock(
                page_start=page_no,
                page_end=page_no,
                rows=[_norm_row(r) for r in it["rows"]],
                source=SOURCE_SCAN,
                order_in_page=1,
                merges=it.get("merges"),
            )
            out.append({"kind": "table", "y": it.get("y", 0), "block": blk})
        elif it["kind"] == "image":
            # 兜底：正常路径（with_images=False）不会产出图片项。
            # 早先这里只有 else 分支直接取 it["para"]，扫描件一有印章/照片就
            # KeyError: 'para' —— 被上层包装成"文件可能已损坏"，整份文件转 Excel 失败。
            continue
        else:
            para_chars += len(it["para"].get("text", ""))
            out.append(it)
    _note_mixed_page(stats, has_table, para_chars)
    return out


# ---------------------------------------------------------------- 跨页续表合并


def _mark_page_edges(blocks: List[TableBlock]) -> None:
    """
    标注每个块是不是它所在页的第一张 / 最后一张表。

    为什么必须标：同页有两张独立表时，第二张与次页首表也可能"列数相同、
    表头相同"，只靠那三条判据会把两张无关的表并成一张 —— 自检时用
    "第 1 页两张表 + 第 2 页一张表"复现过，数据直接被拼在一起。

    注意只标"页末"还不够：同页第二张表本身就是"页末表"，次页首表也确实
    是"次页首表"，位置关系完全成立，判据照样被绕过。所以合并那边要求
    prev 是该页**唯一**的一张表 —— 一页出现多表，说明这一页的表格是"新起"
    的，拿最后一张去接下一页，拼错的风险远大于少并一次的代价。

    必须在合并**之前**调用：合并会把 page_end 改成跨页，之后再按 page_start
    分组就会把跨页表分错。
    """
    n = len(blocks)
    i = 0
    while i < n:
        page = blocks[i].page_start
        j = i
        while j + 1 < n and blocks[j + 1].page_start == page:
            j += 1
        for k in range(i, j + 1):
            blocks[k].first_in_page = k == i
            blocks[k].last_in_page = k == j
        i = j + 1


def _same_header(a: TableBlock, b: TableBlock) -> bool:
    """两张表的首行是否逐字相同（去空白后）。"""
    if not a.rows or not b.rows:
        return False
    ha, hb = a.header, b.header
    return len(ha) == len(hb) and all(x == y for x, y in zip(ha, hb))


def merge_continuations(blocks: List[TableBlock]) -> int:
    """
    就地把"相邻页 + 列数相同 + 表头逐字相同"的续表并进前一张表。

    三条判据缺一不可：
      - 位置：prev 必须是它所在页**唯一**的一张表，blk 必须是次页的第一张表。
        同页两张独立表时，第二张与次页首表也可能列数、表头都一样，
        只看内容就会把它们并成一张（自检实证：数据被错误拼接）；
      - 相邻页：跨页才叫续表，同页两张表各有各的标题，不能并；
      - 列数相同：列数变了就不是一张表（fix_table 已按结构拆过）；
      - 表头逐字相同：重印的表头是唯一的强证据。没有表头的续页不并 ——
        猜错的代价是把两张无关的表并成一张，用户得手工拆回来，比多一个
        工作表难受得多。

    返回合并次数（并掉的物理表张数）。
    """
    merged = 0
    out: List[TableBlock] = []
    for blk in blocks:
        prev = out[-1] if out else None
        if (
            prev is not None
            and prev.first_in_page
            and prev.last_in_page
            and blk.first_in_page
            and blk.page_start == prev.page_end + 1
            and blk.n_cols == prev.n_cols
            and _same_header(prev, blk)
        ):
            prev.rows.extend(blk.rows[1:])  # 丢掉重复表头
            prev.page_end = blk.page_end
            prev.merged_from += blk.merged_from
            merged += 1
            continue
        out.append(blk)
    blocks[:] = out
    return merged


# ---------------------------------------------------------------- 主流程


def count_ambiguous_continuations(blocks: List[TableBlock]) -> int:
    """
    数一数"可能本来该合并、但没合并"的相邻表：列数相同、页相邻、
    但下一张的首行看起来是数据（首格是纯数字，多半是序号）而不是表头。

    只数、不动手。这类表到底该不该并，机器没有证据，用户一眼就能看出来 ——
    所以在提示里点明"有 N 处可能是续表但没合并"，比悄悄并错或悄悄不管都强。
    """
    count = 0
    for prev, blk in zip(blocks, blocks[1:]):
        # 与合并判据同一套位置前提：prev 必须是该页唯一的表、blk 必须是次页首表。
        # 否则同页多表会被误报成"可疑"，提示越多用户越不看。
        if not (prev.first_in_page and prev.last_in_page and blk.first_in_page):
            continue
        if blk.page_start != prev.page_end + 1:
            continue
        if blk.n_cols != prev.n_cols or not blk.rows or not blk.rows[0]:
            continue
        first = _cell_text(blk.rows[0][0])
        if re.fullmatch(r"\d{1,6}", first):
            count += 1
    return count


def convert(
    pdf_path: str,
    out_path: str,
    password: Optional[str] = None,
    max_pages: Optional[int] = None,
    on_progress: Optional[ProgressCallback] = None,
    should_cancel: Optional[CancelCheck] = None,
    skip_probe: bool = False,
    merge: bool = True,
) -> dict:
    """
    把 PDF 的**全文内容**导出成 xlsx：红头、标题、正文、落款与所有表格
    都进同一张工作表，按原文顺序混排（照 WPS 的做法）。

    表格带合并单元格（扫描件从线缺失推断）；跨页续表按四条判据合并。
    返回统计 dict（含 hints 与 output）。整份 PDF 一张表都没有时抛
    NoTableFoundError —— 没有表就不必转 Excel，正文请用「PDF 转 Word」。
    """
    t0 = time.time()

    if not skip_probe:
        probe(pdf_path, password=password, max_bytes=MAX_FILE_BYTES, max_pages=MAX_PAGES)

    stats = new_stats()
    stream: List[dict] = []
    blocks: List[TableBlock] = []

    pdfium_doc = None
    try:
        pdfium_doc = pdfium.PdfDocument(pdf_path, password=password)
        with pdfplumber.open(pdf_path, password=password) as pdf:
            total = len(pdf.pages)
            limit = total if max_pages is None else min(total, max_pages)
            for i in range(limit):
                if should_cancel and should_cancel():
                    raise CancelledError("转换已取消。")
                if on_progress:
                    on_progress(i + 1, limit, "正在解析内容")

                stats["pages"] += 1
                page = pdf.pages[i]
                page_no = i + 1
                if is_scanned_page(page):
                    stats["scanned_pages"] += 1
                    got = _scan_page_stream(pdfium_doc, i, page_no, stats)
                else:
                    stats["text_pages"] += 1
                    got = _text_page_stream(page, page_no, stats)
                if not any(it["kind"] == "table" for it in got):
                    stats["pages_without_table"] += 1
                stats["paragraphs"] += sum(1 for it in got if it["kind"] in ("para", "title"))
                for it in got:
                    if it["kind"] == "table":
                        blocks.append(it["block"])
                stream.extend(got)
    except Pdf2WordError:
        raise
    except Exception as exc:
        raise CorruptedPdfError(
            "转换过程中文件解析失败，文件可能已损坏。",
            detail=f"{type(exc).__name__}: {exc}",
        ) from exc
    finally:
        if pdfium_doc is not None:
            pdfium_doc.close()

    if not blocks:
        raise NoTableFoundError(
            "这份 PDF 里没有识别到表格，未生成 Excel。"
            "表格以外的正文请用「PDF 转 Word」。",
            detail=(
                f"共 {stats['pages']} 页：文字版 {stats['text_pages']} 页、"
                f"扫描件 {stats['scanned_pages']} 页；"
                f"扫描件表格重建失败 {sum(stats['scan_table_failed'].values())} 页。"
            ),
        )

    # 先标位置再合并：合并会改写 page_end，标晚了对不上。
    # 即使 --no-merge（merge=False）也要标，因为可疑续表的提示同样依赖位置。
    _mark_page_edges(blocks)
    if merge:
        stats["merged_tables"] = merge_continuations(blocks)

    stats["ambiguous_continuations"] = count_ambiguous_continuations(blocks)

    # 跨页合并会吞掉后一张表：从内容流里移除，存活表的 rows 已就地并好
    alive = {id(b) for b in blocks}
    stream = [it for it in stream if it.get("block") is None or id(it["block"]) in alive]

    workbook = new_workbook()
    used_titles: set = set()
    ws = write_document_sheet(workbook, "全文", stream, used_titles=used_titles)

    finalize(workbook)

    final_path = resolve_before_save(out_path)
    os.makedirs(os.path.dirname(os.path.abspath(final_path)), exist_ok=True)
    save(workbook, final_path)

    stats["tables"] = len(blocks)
    stats["sheets"] = 1
    stats["sheet_titles"] = [ws.title]
    stats["rows"] = ws.max_row
    stats["data_rows"] = sum(max(len(b.rows) - 1, 0) for b in blocks)
    stats["cols"] = ws.max_column
    stats["cells"] = sum(len(b.rows) * b.n_cols for b in blocks)
    # openpyxl 对超过 32767 字符的格子是静默截断，不抛异常；这里数出来，
    # 由提示语明说"超出部分被截断"，否则用户以为导出的是全文。
    stats["long_cells"] = sum(
        1 for b in blocks for row in b.rows for c in row if c and len(c) > MAX_CELL_CHARS
    )

    stats = _finalize_stats(stats, time.time() - t0)
    stats["output"] = final_path
    stats["output_kb"] = round(os.path.getsize(final_path) / 1024, 1)
    stats["hints"] = build_xlsx_hints(stats).as_dict()
    return stats
