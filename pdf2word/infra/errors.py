# -*- coding: utf-8 -*-
"""
统一错误类型。

每个错误都带两个字段：
  code    —— 机器可读，界面与汇总报告按它分类
  message —— 直接可以给用户看的中文说明，不含堆栈术语
"""

from __future__ import annotations


class Pdf2WordError(Exception):
    """本工程所有可预期错误的基类。"""

    code = "unknown"

    def __init__(self, message: str, detail: str | None = None):
        super().__init__(message)
        self.message = message
        self.detail = detail

    def __str__(self) -> str:  # pragma: no cover - 便于调试
        return self.message


class NotPdfError(Pdf2WordError):
    """文件根本不是 PDF。"""

    code = "not_pdf"


class EncryptedPdfError(Pdf2WordError):
    """PDF 加密，需要提供打开密码。"""

    code = "encrypted"


class WrongPasswordError(EncryptedPdfError):
    """提供了密码但不对。"""

    code = "wrong_password"


class CorruptedPdfError(Pdf2WordError):
    """文件损坏或结构不完整，无法解析。"""

    code = "corrupted"


class FileTooLargeError(Pdf2WordError):
    """超过单文件体积上限。"""

    code = "too_large"


class TooManyPagesError(Pdf2WordError):
    """超过单文件页数上限。"""

    code = "too_many_pages"


class PageSpecError(Pdf2WordError):
    """页码规则写错了（语法非法、页码为 0、起始页超过总页数等）。"""

    code = "bad_page_spec"


class NoTableFoundError(Pdf2WordError):
    """
    PDF 里没识别到任何表格。

    这不是"程序出错"，而是这份文件不适合导出 Excel —— Excel 只能承载表格，
    硬写一个空工作簿只会让用户以为导出成功了。所以宁可明确失败。
    """

    code = "no_table"


class OutputUnavailableError(Pdf2WordError):
    """输出目录不可用：无写权限、被同名文件占用、磁盘满、路径超长。"""

    code = "output_unavailable"


class CancelledError(Pdf2WordError):
    """用户主动取消。"""

    code = "cancelled"
