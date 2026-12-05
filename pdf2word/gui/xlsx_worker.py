# -*- coding: utf-8 -*-
"""
「PDF 转 Excel」的工作线程。

线程、暂停、取消、密码、失败隔离全部继承 ConversionWorker，
这里只固定三件事：调哪个转换函数、输出什么扩展名、文案用"导出"还是"转换"。
"""

from __future__ import annotations

from typing import List, Optional

from ..core.xlspipeline import convert as convert_xlsx
from .worker import ConversionWorker


class XlsxWorker(ConversionWorker):
    """导出一批 PDF 的表格。"""

    def __init__(
        self,
        rows: List[int],
        paths: List[str],
        out_dir: Optional[str] = None,
        max_pages: Optional[int] = None,
        passwords: Optional[List[str]] = None,
        parent=None,
        merge: bool = True,
    ):
        super().__init__(
            rows=rows,
            paths=paths,
            out_dir=out_dir,
            max_pages=max_pages,
            passwords=passwords,
            parent=parent,
            convert_func=convert_xlsx,
            out_ext=".xlsx",
            convert_kwargs={"merge": merge},
            verb="导出",
        )
