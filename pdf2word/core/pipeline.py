# -*- coding: utf-8 -*-
"""
转换主流程。

一个 PDF 进来 -> 逐页判断文字版/扫描件 -> 分别解析 -> 写出 docx -> 汇总统计与提示。

相比原型 converter.py 增加：
  - 打开密码透传（加密 PDF）
  - on_progress / should_cancel 回调，为后续界面与任务管理预留
  - 转换前预检（体积、页数、损坏）与输出路径防覆盖
  - OCR 分档提示
"""

from __future__ import annotations

import os
import time
from typing import Callable, Optional

import pdfplumber
import pypdf
import pypdfium2 as pdfium

from ..infra.errors import CancelledError, CorruptedPdfError, Pdf2WordError
from ..infra.limits import MAX_FILE_BYTES, MAX_PAGES
from ..infra.naming import resolve_before_save
from ..infra.probe import probe
from .docx_writer import PageSections, new_document
from .hints import build_hints
from .scanpage import convert_scanned_page
from .textpage import convert_text_page, is_scanned_page

# 回调签名：on_progress(当前页序号, 总页数, 阶段说明)
ProgressCallback = Callable[[int, int, str], None]
CancelCheck = Callable[[], bool]


def new_stats() -> dict:
    """初始化统计结构。"""
    return {
        "pages": 0,
        "text_pages": 0,
        "scanned_pages": 0,
        "paragraphs": 0,
        "chars": 0,
        "merged_lines": 0,
        "tables": 0,
        "table_cells": 0,
        "table_fixes": [],
        "table_titles_recovered": 0,
        "table_strategy": None,
        "table_fill_rate": None,
        "tables_rejected": {},
        "merge_decisions": [],
        "ocr_lines": 0,
        "ocr_scores": [],
        "ocr_low_lines": 0,
        "photo_scores": [],
        "two_column_pages": 0,
        # 扫描件表格重建（一期只做带框表格）
        "scan_tables": 0,
        "scan_table_cells": 0,
        "scan_table_failed": {},
        "rotated_pages": 0,
        # 二期：倾角矫正（歪页转正后再找表）
        "deskewed_pages": 0,
        "deskew_angles": [],
        "landscape_pages": 0,
        # 插图（3 期）：文字版的内嵌图 + 扫描件里的照片/印章
        "images_added": 0,
        "images_skipped": 0,
        "image_skip_reasons": {},
        "scan_photos": 0,
        "scan_seals": 0,
        # 四期：版式还原（字号/加粗/字体/对齐）+ 自适应分辨率
        "type_sizes": {},
        "body_sizes": [],
        "heavy_lines": 0,
        "dedup_paragraphs": 0,
        "upscaled_pages": 0,
        "rescanned_lines": 0,
        "form_lines_joined": 0,
    }


def _finalize_stats(stats: dict, seconds: float) -> dict:
    """把原始累积数据压缩成可读的汇总。"""
    stats["seconds"] = round(seconds, 2)

    # 跳过数是各原因的合计：取图阶段与写出阶段都往同一个字典里记，
    # 一处一处加容易漏（写出失败也算跳过）。
    stats["images_skipped"] = sum((stats.get("image_skip_reasons") or {}).values())

    decisions = stats.pop("merge_decisions", [])
    stats["merge_yes"] = sum(1 for d in decisions if d[2])
    stats["merge_no"] = sum(1 for d in decisions if not d[2])

    reasons = {}
    for _, _, ok, reason in decisions:
        key = ("合并" if ok else "断开") + ":" + reason.split("(")[0]
        reasons[key] = reasons.get(key, 0) + 1
    stats["merge_reasons"] = reasons

    scores = stats.pop("ocr_scores", [])
    if scores:
        stats["ocr_avg"] = round(sum(scores) / len(scores), 4)
        stats["ocr_min"] = round(min(scores), 4)
        stats["ocr_below_08"] = sum(1 for v in scores if v < 0.8)

    photos = stats.pop("photo_scores", [])
    if photos:
        stats["photo_avg"] = round(sum(photos) / len(photos), 3)
        stats["photo_max"] = round(max(photos), 3)

    bodies = sorted(stats.pop("body_sizes", []) or [])
    if bodies:
        stats["body_size_pt"] = bodies[len(bodies) // 2]

    return stats


def _media_landscape(page) -> bool:
    """文字版页面的横竖看纸张方向；/Rotate 90/270 的页面方向翻转。"""
    w, h = float(page.width), float(page.height)
    if int((page.rotation or 0) / 90) % 2 == 1:
        w, h = h, w
    return w > h


class PageImageSource:
    """
    按需打开 pypdf，按页取内嵌图的原始字节（pdfplumber 只给位置，不给字节）。

    为什么要"按需"：pypdf 解析全文件的交叉引用有成本，纯文字、无图的件
    （公文正文、纯表格）不该为插图多付这份钱。开不了/解不了就整体放弃插图，
    转换照常完成 —— 插图是锦上添花，不能变成新的失败点。
    """

    def __init__(self, pdf_path: str, password: Optional[str] = None):
        self._path = pdf_path
        self._password = password
        self._reader = None
        self._failed = False
        self.failure_reason: Optional[str] = None

    def page(self, index: int):
        if self._failed:
            return None
        if self._reader is None:
            try:
                reader = pypdf.PdfReader(self._path)
                if getattr(reader, "is_encrypted", False):
                    # 先试给定密码，再试**空用户密码**。
                    # 「仅限制编辑」的 PDF（所有者密码有、用户密码为空）非常常见：
                    # 预检不需要密码就能打开，所以 convert() 拿到的 password 是 None。
                    # 早先这里把"没有密码"直接判死，导致整份文件的内嵌图被全部丢弃，
                    # 而且连一条跳过原因都不记 —— 提示语一个字不提，用户不知道少了图。
                    candidates = [self._password, ""] if self._password else [""]
                    for pw in candidates:
                        try:
                            if reader.decrypt(pw or ""):
                                break
                        except Exception:
                            continue
                    else:
                        raise ValueError("加密件没有可用密码")
                self._reader = reader
            except Exception:
                self._failed = True
                self.failure_reason = "source_unavailable"
                return None
        try:
            return self._reader.pages[index]
        except Exception:
            self._failed = True
            self.failure_reason = "source_unavailable"
            return None


def convert(
    pdf_path: str,
    out_path: str,
    password: Optional[str] = None,
    max_pages: Optional[int] = None,
    on_progress: Optional[ProgressCallback] = None,
    should_cancel: Optional[CancelCheck] = None,
    skip_probe: bool = False,
    mode: str = "layout",
) -> dict:
    """
    转换单个 PDF。

    返回 dict：转换统计 + hints（分档提示）+ output（最终写出路径）。
    预检不通过抛 Pdf2WordError 子类；转换期解析失败抛 CorruptedPdfError。
    """
    t0 = time.time()

    if not skip_probe:
        probe(pdf_path, password=password, max_bytes=MAX_FILE_BYTES, max_pages=MAX_PAGES)

    stats = new_stats()
    stats["mode"] = mode   # 提示语与报告要能看出"这是纯文字产物"
    doc = new_document()
    # 横版页（转正后含横版表格的扫描件）进横节，竖版页进竖节，见 PageSections
    sections = PageSections(doc)
    image_src = PageImageSource(pdf_path, password)

    # pdfium 必须开在 try 之内：预检用的是 pdfplumber，pdfplumber 能开不代表
    # pdfium 也能开。放在 try 外时，pdfium 的异常不会被包装成 CorruptedPdfError，
    # 界面只能显示"未预期的错误"，用户拿到的提示是错的。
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
                    on_progress(i + 1, limit, "正在转换")

                page = pdf.pages[i]
                stats["pages"] += 1
                if is_scanned_page(page):
                    stats["scanned_pages"] += 1
                    # 扫描件要转正后才知道横竖，节切换在 convert_scanned_page 内做
                    landscape = convert_scanned_page(
                        pdfium_doc, i, doc, stats, sections, mode
                    )
                else:
                    stats["text_pages"] += 1
                    landscape = _media_landscape(page)
                    sections.begin(landscape)
                    # 有图才去开 pypdf：纯文字件不为插图多付解析成本
                    pdf_page = None
                    if page.images:
                        pdf_page = image_src.page(i)
                        if pdf_page is None:
                            # 取图通道不可用（pypdf 读不懂结构 / 解不开加密）。
                            # 必须记一笔跳过原因：早先这里是静默的，
                            # 用户拿到一份一张图都没有的 docx，提示语却什么都不说。
                            reasons = stats.setdefault("image_skip_reasons", {})
                            key = image_src.failure_reason or "source_unavailable"
                            reasons[key] = reasons.get(key, 0) + 1
                    convert_text_page(page, doc, stats, mode, pdf_page=pdf_page)
                if landscape:
                    stats["landscape_pages"] += 1
    except Pdf2WordError:
        raise
    except Exception as exc:
        raise CorruptedPdfError(
            "转换过程中文件解析失败，文件可能已损坏。",
            detail=f"{type(exc).__name__}: {exc}",
        ) from exc
    finally:
        # pdfium_doc 可能没开成（上面第一行就抛了），不能无条件 close
        if pdfium_doc is not None:
            pdfium_doc.close()

    # 写盘前最后确认不覆盖已有文件
    final_path = resolve_before_save(out_path)
    os.makedirs(os.path.dirname(os.path.abspath(final_path)), exist_ok=True)
    doc.save(final_path)

    stats = _finalize_stats(stats, time.time() - t0)
    stats["output"] = final_path
    stats["output_kb"] = round(os.path.getsize(final_path) / 1024, 1)
    stats["hints"] = build_hints(stats).as_dict()
    return stats
