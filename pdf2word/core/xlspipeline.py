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
from .layout import find_tables_robust, fix_table
from .scan_table import rebuild_table
from .scanpage import estimate_photo_likelihood, read_scanned_page
from .textpage import is_scanned_page
from .xlsx_writer import MAX_CELL_CHARS, finalize, new_workbook, save, write_sheet

ProgressCallback = Callable[[int, int, str], None]
CancelCheck = Callable[[], bool]

SOURCE_TEXT = "text"
SOURCE_SCAN = "scan"

# 表格框外的字符数达到这个量，才算"这页除了表还有正文"，要明确告诉用户没导。
#
# 定 30 是实测出来的，不是拍的：
#   - 纯表格页的框外文字是标题 + 页码，实测 12 字/页（跨页样本两页 25 字）、
#     扫描纯表格页 14 字；按 8 字判会把每一份纯表格文档都报成"有正文没导"，
#     提示一旦变成每份文件都出现，用户就再也不看了。
#   - 真有正文的页：混排样本 202 字/页，一段通知正文至少三四十字，30 字拦得住。
# 按页判断（每页各自比阈值），不是全文档累计 —— 否则十页各 25 字的纯表格件会被合计误判。
DROPPED_TEXT_MIN = 30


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
        "dropped_chars": 0,
        "text_tables": 0,
        "scan_tables": 0,
        "scan_table_failed": {},
        "rotated_pages": 0,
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
    }


def _finalize_stats(stats: dict, seconds: float) -> dict:
    stats["seconds"] = round(seconds, 2)
    scores = stats.pop("ocr_scores", [])
    if scores:
        stats["ocr_avg"] = round(sum(scores) / len(scores), 4)
        stats["ocr_min"] = round(min(scores), 4)
    photos = stats.pop("photo_scores", [])
    if photos:
        stats["photo_avg"] = round(sum(photos) / len(photos), 3)
    stats["scan_table_failed"] = dict(stats.get("scan_table_failed") or {})
    return stats


# ---------------------------------------------------------------- 取表


def _count_outside_chars(page, boxes) -> int:
    """
    数一数落在所有表格框之外的字符数 —— 这些就是"不会进 Excel 的正文"。

    Excel 只装表格，正文、标题、落款一律不导（这是功能定位，不是缺陷）。
    但用户看结果时只看到一张表，无从知道同一页上还有一段通知正文被丢掉了；
    甲方拿这份 Excel 去汇总，就可能漏掉关键口径说明。所以这里把量算出来，
    由提示语明说。算字符而不是词：中文没有空格，pdfplumber 的分词粒度不可靠。
    """
    if not boxes:
        return 0
    n = 0
    for ch in page.chars:
        cx = (ch["x0"] + ch["x1"]) / 2
        cy = (ch["top"] + ch["bottom"]) / 2
        if any(
            x0 - 2 <= cx <= x1 + 2 and top - 2 <= cy <= bottom + 2
            for x0, top, x1, bottom in boxes
        ):
            continue
        n += 1
    return n


def _text_page_blocks(page, page_no: int, stats: dict) -> List[TableBlock]:
    """文字版：与 Word 路径同一套识别 + 修正，只是结果不写 docx。"""
    tables, _strategy, _fill_rate, _rejected = find_tables_robust(page)
    blocks: List[TableBlock] = []
    order = 0
    for t in tables:
        try:
            raw = t.extract()
        except Exception:
            continue
        if not raw:
            continue
        result = fix_table(raw)
        stats["table_titles"] += len(result["titles"])
        for tbl in result["tables"]:
            order += 1
            blocks.append(
                TableBlock(
                    page_start=page_no,
                    page_end=page_no,
                    rows=[_norm_row(r) for r in tbl],
                    source=SOURCE_TEXT,
                    order_in_page=order,
                )
            )
    if blocks:
        stats["text_tables"] += len(blocks)
        # 只在这页确实取到表时才算：整页没表的情况已经由 pages_without_table 报了，
        # 两边都报会让同一件事说两遍。
        boxes = [tuple(t.bbox) for t in tables if getattr(t, "bbox", None)]
        outside = _count_outside_chars(page, boxes)
        if outside >= DROPPED_TEXT_MIN:
            stats["mixed_pages"] += 1
            stats["dropped_chars"] += outside
    return blocks


def _scan_page_blocks(pdfium_doc, page_idx: int, page_no: int, stats: dict) -> List[TableBlock]:
    """扫描件：渲染 -> 转正 -> OCR -> 重建带框表格。失败原因照实记，不硬凑。"""
    pil, items, _angle = read_scanned_page(pdfium_doc, page_idx, stats)
    stats["photo_scores"].append(estimate_photo_likelihood(pil))
    for it in items:
        stats["ocr_scores"].append(float(it.get("score", 1.0)))

    if not items:
        return []

    result = rebuild_table(pil, items)
    if not result.ok:
        if result.likely:
            key = result.reason.split("(")[0]
            stats["scan_table_failed"][key] = stats["scan_table_failed"].get(key, 0) + 1
        return []

    stats["scan_tables"] += 1
    # 同上：OCRD 出来的字减去真正落进格子的字，差就是这页表外的正文/标题。
    # 扫描件这条路没有 bbox 逐字可用，用字符总量相减，够用。
    table_chars = sum(len(c) for row in result.rows for c in row if c)
    outside = sum(len(it.get("text", "")) for it in items) - table_chars
    if outside >= DROPPED_TEXT_MIN:
        stats["mixed_pages"] += 1
        stats["dropped_chars"] += outside
    return [
        TableBlock(
            page_start=page_no,
            page_end=page_no,
            rows=[_norm_row(r) for r in result.rows],
            source=SOURCE_SCAN,
            order_in_page=1,
        )
    ]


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


def _sheet_title(block: TableBlock, used: set) -> str:
    """工作表名带上页码，方便对照原件。"""
    if block.page_start == block.page_end:
        base = f"第{block.page_start:02d}页-表{block.order_in_page}"
    else:
        base = f"第{block.page_start:02d}-{block.page_end:02d}页-表{block.order_in_page}"
    title = base
    index = 2
    while title.lower() in used:
        title = f"{base}-{index}"
        index += 1
    return title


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
    把 PDF 里的表格导出成 xlsx。

    返回统计 dict（含 hints 与 output）。没取到任何表格时抛 NoTableFoundError ——
    这是本功能最重要的行为约定：宁可告诉用户"没有表"，也不交空文件。
    """
    t0 = time.time()

    if not skip_probe:
        probe(pdf_path, password=password, max_bytes=MAX_FILE_BYTES, max_pages=MAX_PAGES)

    stats = new_stats()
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
                    on_progress(i + 1, limit, "正在提取表格")

                stats["pages"] += 1
                page = pdf.pages[i]
                page_no = i + 1
                if is_scanned_page(page):
                    stats["scanned_pages"] += 1
                    got = _scan_page_blocks(pdfium_doc, i, page_no, stats)
                else:
                    stats["text_pages"] += 1
                    got = _text_page_blocks(page, page_no, stats)
                if not got:
                    stats["pages_without_table"] += 1
                blocks.extend(got)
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

    workbook = new_workbook()
    used_titles: set = set()
    for blk in blocks:
        title = _sheet_title(blk, used_titles)
        write_sheet(workbook, title, blk.rows, has_header=True, used_titles=used_titles)
        stats["sheet_titles"].append(workbook.worksheets[-1].title)

    finalize(workbook)

    final_path = resolve_before_save(out_path)
    os.makedirs(os.path.dirname(os.path.abspath(final_path)), exist_ok=True)
    save(workbook, final_path)

    stats["tables"] = len(blocks)
    stats["sheets"] = len(blocks)
    stats["rows"] = sum(len(b.rows) for b in blocks)
    stats["data_rows"] = sum(max(len(b.rows) - 1, 0) for b in blocks)
    stats["cols"] = max((b.n_cols for b in blocks), default=0)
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
