# -*- coding: utf-8 -*-
"""
图形界面启动脚本（PyInstaller 打包入口）。

直接运行：
    python gui_main.py

打包后的诊断模式（不弹界面，跑完写报告退出）：
    PDF2Word.exe --selftest <输入.pdf> <输出目录> [报告.json]          验证 OCR 与转换
    PDF2Word.exe --split-selftest <输入.pdf> <输出目录> [报告.json]    验证 PDF 拆分
    PDF2Word.exe --scan-selftest <扫描件表格.pdf> <输出目录> [报告.json]  验证扫描表格重建
    PDF2Word.exe --xlsx-selftest <含表格.pdf> <输出目录> [报告.json]    验证表格导出 Excel
    PDF2Word.exe --gui-smoke [报告.json]                               验证界面能启动
"""

import sys

if len(sys.argv) >= 2 and sys.argv[1] == "--selftest":
    from pdf2word.selftest import run_selftest

    sys.exit(run_selftest(sys.argv[2:]))

if len(sys.argv) >= 2 and sys.argv[1] == "--split-selftest":
    from pdf2word.selftest import run_split_selftest

    sys.exit(run_split_selftest(sys.argv[2:]))

if len(sys.argv) >= 2 and sys.argv[1] == "--scan-selftest":
    from pdf2word.selftest import run_scan_selftest

    sys.exit(run_scan_selftest(sys.argv[2:]))

if len(sys.argv) >= 2 and sys.argv[1] == "--xlsx-selftest":
    from pdf2word.selftest import run_xlsx_selftest

    sys.exit(run_xlsx_selftest(sys.argv[2:]))

if len(sys.argv) >= 2 and sys.argv[1] == "--gui-smoke":
    from pdf2word.selftest import run_gui_smoke

    sys.exit(run_gui_smoke(sys.argv[2:]))

from pdf2word.gui.app import main

if __name__ == "__main__":
    sys.exit(main())
