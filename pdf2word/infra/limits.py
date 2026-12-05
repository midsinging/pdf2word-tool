# -*- coding: utf-8 -*-
"""
单文件规模上限。

上限来自需求：单文件不超过 200MB、不超过 2000 页。
超限的文件不做转换，直接给出提示，由调用方标记为"跳过"。
"""

from __future__ import annotations

import os

from .errors import FileTooLargeError, TooManyPagesError

MAX_FILE_BYTES = 200 * 1024 * 1024  # 200 MB
MAX_PAGES = 2000


def human_size(num_bytes: int) -> str:
    """把字节数写成用户看得懂的字符串。"""
    if num_bytes < 1024:
        return f"{num_bytes} B"
    if num_bytes < 1024 * 1024:
        return f"{num_bytes / 1024:.1f} KB"
    if num_bytes < 1024 * 1024 * 1024:
        return f"{num_bytes / 1024 / 1024:.1f} MB"
    return f"{num_bytes / 1024 / 1024 / 1024:.2f} GB"


def check_file_size(path: str, limit: int = MAX_FILE_BYTES) -> int:
    """
    校验文件体积，返回实际字节数。
    超限抛 FileTooLargeError。在解析 PDF 之前调用，避免白读一遍大文件。
    """
    size = os.path.getsize(path)
    if size > limit:
        raise FileTooLargeError(
            f"文件体积 {human_size(size)} 超过上限 {human_size(limit)}，已跳过。",
            detail=f"size={size}, limit={limit}",
        )
    return size


def check_page_count(pages: int, limit: int = MAX_PAGES) -> int:
    """校验页数，返回实际页数。超限抛 TooManyPagesError。"""
    if pages > limit:
        raise TooManyPagesError(
            f"文件共 {pages} 页，超过上限 {limit} 页，已跳过。",
            detail=f"pages={pages}, limit={limit}",
        )
    return pages
