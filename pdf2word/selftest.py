# -*- coding: utf-8 -*-
"""
打包产物自检。

为什么需要它：打包后的程序是窗口程序（console=False），没有标准输出，
出了问题既看不到日志也没法自动化验证。自检模式让程序自己跑一遍
"加载 OCR 引擎 + 转换一个 PDF"，把结果写进 JSON 后退出。

用法（打包后）：
    PDF2Word.exe --selftest <输入.pdf> <输出目录> [报告.json]

典型用途：
  - 交付前确认安装包里的 OCR 模型、pdfium 二进制确实被正确收集
  - 用户机器上出问题时，跑一遍自检看是哪一环挂了
"""

from __future__ import annotations

import json
import os
import sys
import time
import traceback
from typing import List, Optional


def _write_report(path: Optional[str], data: dict) -> None:
    if not path:
        # 没指定报告路径时，写到输出目录旁边
        path = os.path.join(os.path.abspath(os.curdir), "selftest_report.json")
    directory = os.path.dirname(os.path.abspath(path))
    if directory:
        os.makedirs(directory, exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def run_gui_smoke(argv: List[str]) -> int:
    """
    界面冒烟测试：真的把主窗口建出来、显示、处理事件，然后退出。

    用途：验证打包产物里的 Qt 平台插件、图标主题等资源齐全。
    Qt 插件缺失是 PyInstaller 最常见的失败方式，而且只在启动窗口时才暴露，
    纯转换自检测不到。

    用法：PDF2Word.exe --gui-smoke [报告.json]
    离屏运行：设置环境变量 QT_QPA_PLATFORM=offscreen
    """
    report = {"ok": False, "frozen": getattr(sys, "frozen", False), "steps": []}

    def step(name: str, fn):
        t0 = time.time()
        try:
            detail = fn()
            report["steps"].append(
                {"name": name, "ok": True, "seconds": round(time.time() - t0, 2), "detail": detail}
            )
            return True
        except Exception as exc:
            report["steps"].append(
                {
                    "name": name,
                    "ok": False,
                    "seconds": round(time.time() - t0, 2),
                    "error": f"{type(exc).__name__}: {exc}",
                    "traceback": traceback.format_exc(limit=6),
                }
            )
            return False

    state = {}

    def build_window():
        from PySide6.QtWidgets import QApplication

        from .gui.main_window import MainWindow

        app = QApplication.instance() or QApplication([])
        window = MainWindow()
        window.show()
        state["app"] = app
        state["window"] = window
        return {"title": window.windowTitle(), "visible": window.isVisible()}

    def pump_events():
        app = state["app"]
        window = state["window"]
        # 让界面真正完成一次布局与绘制
        for _ in range(30):
            app.processEvents()
        return {
            "rows": window.model.rowCount(),
            "buttons": [
                window.btn_start.text(),
                window.btn_pause.text(),
                window.btn_cancel.text(),
                window.btn_retry.text(),
            ],
            "drop_area_accepts_drops": window.drop_area.acceptDrops(),
            # 拆分页签的控件是打包后最容易缺 Qt 模块的地方（下拉框/数字框/堆叠面板）
            "tabs": [window.tabs.tabText(i) for i in range(window.tabs.count())],
            "split_page_ready": bool(window.split_page.btn_start.text()),
            "xlsx_page_ready": bool(window.xlsx_page.btn_start.text()),
        }

    def add_and_check():
        window = state["window"]
        window.model.add_paths([r"C:\smoke\示例.pdf"])
        window._refresh_count()
        window._update_buttons()
        window.split_page.model.add_paths([r"C:\smoke\示例.pdf"])
        window.split_page._refresh_count()
        window.split_page._update_buttons()
        window.xlsx_page.model.add_paths([r"C:\smoke\示例.pdf"])
        window.xlsx_page._refresh_count()
        window.xlsx_page._update_buttons()
        state["app"].processEvents()
        return {
            "rows_after_add": window.model.rowCount(),
            "start_enabled": window.btn_start.isEnabled(),
            "count_text": window.lbl_count.text(),
            "split_rows_after_add": window.split_page.model.rowCount(),
            "split_start_enabled": window.split_page.btn_start.isEnabled(),
            "xlsx_rows_after_add": window.xlsx_page.model.rowCount(),
            "xlsx_start_enabled": window.xlsx_page.btn_start.isEnabled(),
        }

    ok = step("创建并显示主窗口", build_window)
    if ok:
        ok = step("处理事件循环", pump_events)
    if ok:
        ok = step("添加文件后按钮联动", add_and_check)

    report["ok"] = ok
    _write_report(argv[0] if argv else None, report)
    return 0 if ok else 1


def run_split_selftest(argv: List[str]) -> int:
    """
    拆分自检：验证打包产物里的 pypdf / pdfium 读写链路。

    为什么单独一条：转换自检只覆盖"读 PDF + OCR + 写 docx"，
    pypdf 是 0.2.0 新加的依赖，漏打包的话只有用户点"开始拆分"才会发现。

    用法：PDF2Word.exe --split-selftest <输入.pdf> <输出目录> [报告.json]
    """
    report = {
        "ok": False,
        "frozen": getattr(sys, "frozen", False),
        "executable": sys.executable,
        "steps": [],
    }

    def step(name: str, fn):
        t0 = time.time()
        try:
            detail = fn()
            report["steps"].append(
                {"name": name, "ok": True, "seconds": round(time.time() - t0, 2), "detail": detail}
            )
            return True
        except Exception as exc:
            report["steps"].append(
                {
                    "name": name,
                    "ok": False,
                    "seconds": round(time.time() - t0, 2),
                    "error": f"{type(exc).__name__}: {exc}",
                    "traceback": traceback.format_exc(limit=6),
                }
            )
            return False

    if len(argv) < 2:
        report["error"] = "用法：--split-selftest <输入.pdf> <输出目录> [报告.json]"
        _write_report(argv[2] if len(argv) > 2 else None, report)
        return 2

    pdf_path, out_dir = argv[0], argv[1]
    report_path = argv[2] if len(argv) > 2 else None
    report["input"] = pdf_path
    report["out_dir"] = out_dir

    result = {}
    holder = {}  # 完整输出路径只在本次自检内部流转，不写进报告

    def check_imports():
        import pypdf
        import pypdfium2

        return {
            "pypdf": getattr(pypdf, "__version__", "?"),
            # pypdfium2 5.x 没有 V_PYPDFIUM2，别在这里写死属性名
            "pypdfium2": getattr(pypdfium2, "__version__", "?"),
        }

    def check_split():
        from .core.pagespec import build_plan
        from .core.splitter import split_pdf
        from .infra.naming import reset_reservations
        from .infra.probe import probe

        reset_reservations()
        info = probe(pdf_path)
        # 拆前 2 页（不足 2 页就拆 1 页），只为验证链路，不追求业务语义
        end = min(2, info.pages)
        plan = build_plan(info.pages, mode="ranges", spec=f"1-{end}")
        stats = split_pdf(pdf_path, out_dir, plan)
        outputs = stats["outputs"]
        if not outputs or not all(os.path.exists(p) for p in outputs):
            raise RuntimeError("拆分完成但输出文件不存在")

        # 拆出来的 PDF 必须还能被转换链路读（pdfplumber 打开 + 页数对得上）
        from pypdf import PdfReader

        pages = [len(PdfReader(p).pages) for p in outputs]
        if sum(pages) != end:
            raise RuntimeError(f"拆出的页数合计 {sum(pages)} 与预期 {end} 不一致")

        result.update(
            {
                "pages": stats["pages"],
                "parts": stats["parts"],
                "backend": stats["backend"],
                "part_pages": pages,
                "outputs": [os.path.basename(p) for p in outputs],
                "output_kb": stats["output_kb"],
                "seconds": stats["seconds"],
            }
        )
        holder["outputs"] = list(outputs)
        return result

    def check_text_readable():
        from pdfplumber import open as pdfplumber_open

        with pdfplumber_open(holder["outputs"][0]) as pdf:
            chars = len((pdf.pages[0].extract_text() or "").strip())
        result["first_page_chars"] = chars
        return {"first_page_chars": chars}

    ok = step("导入 pypdf / pypdfium2", check_imports)
    if ok:
        ok = step("拆分 PDF", check_split)
    if ok:
        ok = step("回读拆出的 PDF", check_text_readable)

    report["result"] = result
    report["ok"] = ok
    _write_report(report_path, report)
    return 0 if ok else 1


def run_scan_selftest(argv: List[str]) -> int:
    """
    扫描件表格自检：验证打包后能"从图片里把表格线找回来并写成 Word 表格"。

    为什么单独一条：转换自检只跑 OCR + 段落，扫不出 cv2 是否被正确打包；
    cv2 是 rapidocr 的传递依赖，最容易被 PyInstaller 的排除项误伤。

    用法：PDF2Word.exe --scan-selftest <扫描件表格.pdf> <输出目录> [报告.json]
    """
    report = {"ok": False, "frozen": getattr(sys, "frozen", False), "steps": []}

    def step(name, fn):
        t0 = time.time()
        try:
            detail = fn()
            report["steps"].append(
                {"name": name, "ok": True, "seconds": round(time.time() - t0, 2), "detail": detail}
            )
            return True
        except Exception as exc:
            report["steps"].append(
                {
                    "name": name,
                    "ok": False,
                    "seconds": round(time.time() - t0, 2),
                    "error": f"{type(exc).__name__}: {exc}",
                    "traceback": traceback.format_exc(limit=6),
                }
            )
            return False

    if len(argv) < 2:
        report["error"] = "用法：--scan-selftest <扫描件表格.pdf> <输出目录> [报告.json]"
        _write_report(argv[2] if len(argv) > 2 else None, report)
        return 2

    pdf_path, out_dir = argv[0], argv[1]
    report_path = argv[2] if len(argv) > 2 else None
    report["input"], report["out_dir"] = pdf_path, out_dir
    result = {}

    def check_cv2():
        import cv2

        return {"cv2": cv2.__version__}

    def check_convert():
        from .core.pipeline import convert
        from .infra.naming import reset_reservations

        reset_reservations()
        os.makedirs(out_dir, exist_ok=True)
        out = os.path.join(out_dir, "scan_selftest.docx")
        # 上一次自检的产物会触发"同名不覆盖"，输出变成 xxx(1).docx；
        # 这里先删掉旧文件，再以 convert 返回的真实路径为准（踩过：读到上一版结果）。
        if os.path.exists(out):
            os.remove(out)
        stats = convert(pdf_path, out)
        result["output"] = stats.get("output")
        result.update(
            {
                "pages": stats.get("pages"),
                "scanned_pages": stats.get("scanned_pages"),
                "scan_tables": stats.get("scan_tables"),
                "scan_table_cells": stats.get("scan_table_cells"),
                "scan_table_failed": stats.get("scan_table_failed"),
                "tables": stats.get("tables"),
                "seconds": stats.get("seconds"),
            }
        )
        if not stats.get("scan_tables"):
            raise RuntimeError(
                f"未能重建扫描件表格：failed={stats.get('scan_table_failed')}"
            )
        return result

    def check_docx():
        from docx import Document

        out = result.get("output") or os.path.join(out_dir, "scan_selftest.docx")
        doc = Document(out)
        if not doc.tables:
            raise RuntimeError("重建统计说有表，但 docx 里没有表格")
        rows = len(doc.tables[0].rows)
        cols = max(len(r.cells) for r in doc.tables[0].rows)
        result["first_table"] = {"rows": rows, "cols": cols}
        return result["first_table"]

    ok = step("导入 cv2", check_cv2)
    if ok:
        ok = step("转换并重建表格", check_convert)
    if ok:
        ok = step("检查 docx 表格", check_docx)

    report["result"] = result
    report["ok"] = ok
    _write_report(report_path, report)
    return 0 if ok else 1


def run_xlsx_selftest(argv: List[str]) -> int:
    """
    转 Excel 自检：验证打包后 openpyxl 确实在包里，并且能写出可读的 .xlsx。

    为什么单独一条：openpyxl 是纯 Python 包，静态分析一般能带上，但它也常被
    "用不到的大件"排除项顺手误伤（本工程的 excludes 里就有 pandas/matplotlib）。
    真漏了的表现是用户点"开始导出"就弹 ModuleNotFoundError，
    而转换自检、拆分自检、扫描自检全都正常 —— 只有这条能提前发现。

    用法：PDF2Word.exe --xlsx-selftest <含表格的.pdf> <输出目录> [报告.json]
    """
    report = {"ok": False, "frozen": getattr(sys, "frozen", False), "steps": []}

    def step(name, fn):
        t0 = time.time()
        try:
            detail = fn()
            report["steps"].append(
                {"name": name, "ok": True, "seconds": round(time.time() - t0, 2), "detail": detail}
            )
            return True
        except Exception as exc:
            report["steps"].append(
                {
                    "name": name,
                    "ok": False,
                    "seconds": round(time.time() - t0, 2),
                    "error": f"{type(exc).__name__}: {exc}",
                    "traceback": traceback.format_exc(limit=6),
                }
            )
            return False

    if len(argv) < 2:
        report["error"] = "用法：--xlsx-selftest <含表格的.pdf> <输出目录> [报告.json]"
        _write_report(argv[2] if len(argv) > 2 else None, report)
        return 2

    pdf_path, out_dir = argv[0], argv[1]
    report_path = argv[2] if len(argv) > 2 else None
    report["input"], report["out_dir"] = pdf_path, out_dir
    result = {}

    def check_imports():
        import openpyxl

        return {"openpyxl": openpyxl.__version__}

    def check_convert():
        from .core.xlspipeline import convert
        from .infra.naming import reset_reservations

        reset_reservations()
        os.makedirs(out_dir, exist_ok=True)
        out = os.path.join(out_dir, "xlsx_selftest.xlsx")
        # 同名不覆盖会把产物写成 (1)，所以先删旧的，再以返回路径为准
        if os.path.exists(out):
            os.remove(out)
        stats = convert(pdf_path, out)
        result["output"] = stats.get("output")
        result.update(
            {
                "pages": stats.get("pages"),
                "tables": stats.get("tables"),
                "sheets": stats.get("sheets"),
                "data_rows": stats.get("data_rows"),
                "merged_tables": stats.get("merged_tables"),
                "seconds": stats.get("seconds"),
            }
        )
        if not os.path.exists(result["output"]):
            raise RuntimeError("导出完成但输出文件不存在")
        if not stats.get("tables"):
            raise RuntimeError("没有导出任何表格")
        return result

    def check_readback():
        import openpyxl

        out = result.get("output") or os.path.join(out_dir, "xlsx_selftest.xlsx")
        wb = openpyxl.load_workbook(out)
        ws = wb.worksheets[0]
        rows, cols = ws.max_row, ws.max_column
        if rows < 2 or cols < 2:
            raise RuntimeError(f"读回来的表格形状不对：{rows} 行 × {cols} 列")
        result["first_sheet"] = {"title": ws.title, "rows": rows, "cols": cols}
        return result["first_sheet"]

    ok = step("导入 openpyxl", check_imports)
    if ok:
        ok = step("导出表格到 xlsx", check_convert)
    if ok:
        ok = step("读回并检查工作表", check_readback)

    report["result"] = result
    report["ok"] = ok
    _write_report(report_path, report)
    return 0 if ok else 1


def run_selftest(argv: List[str]) -> int:
    """跑自检，返回进程退出码。"""
    report = {
        "ok": False,
        "frozen": getattr(sys, "frozen", False),
        "executable": sys.executable,
        "python": sys.version.split()[0],
        "steps": [],
    }

    def step(name: str, fn):
        t0 = time.time()
        try:
            detail = fn()
            report["steps"].append(
                {"name": name, "ok": True, "seconds": round(time.time() - t0, 2), "detail": detail}
            )
            return True
        except Exception as exc:
            report["steps"].append(
                {
                    "name": name,
                    "ok": False,
                    "seconds": round(time.time() - t0, 2),
                    "error": f"{type(exc).__name__}: {exc}",
                    "traceback": traceback.format_exc(limit=6),
                }
            )
            return False

    if len(argv) < 2:
        report["error"] = "用法：--selftest <输入.pdf> <输出目录> [报告.json]"
        _write_report(argv[2] if len(argv) > 2 else None, report)
        return 2

    pdf_path, out_dir = argv[0], argv[1]
    report_path = argv[2] if len(argv) > 2 else None
    report["input"] = pdf_path
    report["out_dir"] = out_dir

    # 1) 依赖能否导入
    def check_imports():
        import docx
        import numpy
        import pdfplumber
        import pypdfium2
        from PIL import Image

        return {
            "pdfplumber": getattr(pdfplumber, "__version__", "?"),
            "numpy": numpy.__version__,
            "pypdfium2": getattr(pypdfium2, "__version__", "?"),
        }

    # 2) OCR 引擎能否初始化（这一步会真正去读包内的 onnx 模型）
    def check_ocr():
        from .core.scanpage import get_ocr

        ocr = get_ocr()
        return f"{type(ocr).__name__} 就绪"

    # 3) 真正转换一个文件
    converted = {}

    def check_convert():
        from .core.pipeline import convert
        from .infra.naming import reserve_output_path, reset_reservations

        reset_reservations()
        os.makedirs(out_dir, exist_ok=True)
        out_path = reserve_output_path(pdf_path, out_dir)
        stats = convert(pdf_path, out_path)
        if not os.path.exists(stats["output"]):
            raise RuntimeError("转换完成但输出文件不存在")
        converted["stats"] = {
            "pages": stats.get("pages"),
            "text_pages": stats.get("text_pages"),
            "scanned_pages": stats.get("scanned_pages"),
            "paragraphs": stats.get("paragraphs"),
            "tables": stats.get("tables"),
            "ocr_avg": stats.get("ocr_avg"),
            "seconds": stats.get("seconds"),
            "output": stats.get("output"),
            "output_kb": stats.get("output_kb"),
        }
        converted["hints"] = stats.get("hints")
        return converted["stats"]

    ok = step("导入依赖", check_imports)
    if ok:
        ok = step("初始化 OCR 引擎", check_ocr)
    if ok:
        ok = step("转换 PDF", check_convert)

    report["converted"] = converted
    report["ok"] = ok
    _write_report(report_path, report)
    return 0 if ok else 1
