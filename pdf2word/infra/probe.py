# -*- coding: utf-8 -*-
"""
转换前的文件预检。

职责：把"这个文件能不能转、要不要密码、有没有超限"在真正转换之前搞清楚，
并把底层库五花八门的异常翻译成统一的 Pdf2WordError 子类。

底层行为（实测，pdfplumber 0.11 / pypdfium2 5.15）：
  加密且密码不对/未给 -> pdfplumber.utils.exceptions.PdfminerException，
                          其 args[0] 是 pdfminer.pdfdocument.PDFPasswordIncorrect
  截断                 -> PdfminerException("Unexpected EOF")
  非 PDF               -> PdfminerException("No /Root object! - Is this really a PDF?")
  未加密文件传密码      -> 正常打开，不报错
"""

from __future__ import annotations

import os
from dataclasses import dataclass
from typing import Optional

import pdfplumber
from pdfminer.pdfdocument import PDFPasswordIncorrect
from pdfplumber.utils.exceptions import PdfminerException

from .errors import (
    CorruptedPdfError,
    EncryptedPdfError,
    NotPdfError,
    WrongPasswordError,
)
from .limits import MAX_FILE_BYTES, MAX_PAGES, check_file_size, check_page_count

# PDF 头不一定在文件最开头（规范允许前面有垃圾字节），所以在窗口内查找
_HEADER_WINDOW = 1024
_PDF_MAGIC = b"%PDF-"


@dataclass
class PdfInfo:
    """预检结论。"""

    path: str
    size_bytes: int
    pages: int
    encrypted: bool = False

    @property
    def name(self) -> str:
        return os.path.basename(self.path)


def _looks_like_pdf(path: str) -> bool:
    try:
        with open(path, "rb") as f:
            head = f.read(_HEADER_WINDOW)
    except OSError:
        return False
    return _PDF_MAGIC in head


def _open(path: str, password: Optional[str]):
    """打开 PDF，把底层异常翻译成统一类型。"""
    try:
        return pdfplumber.open(path, password=password)
    except PdfminerException as exc:
        inner = exc.args[0] if exc.args else None
        if isinstance(inner, PDFPasswordIncorrect):
            if password is None:
                raise EncryptedPdfError(
                    "文件已加密，需要输入打开密码。",
                    detail="PDFPasswordIncorrect (no password supplied)",
                ) from exc
            raise WrongPasswordError(
                "密码不正确，无法打开该文件。",
                detail="PDFPasswordIncorrect (password supplied)",
            ) from exc
        if isinstance(inner, UnicodeEncodeError):
            # pdfminer 把密码按 latin-1 编码，含中文等非 ASCII 字符时直接抛
            # UnicodeEncodeError。必须单独识别，否则会被误报成"文件已损坏"。
            raise WrongPasswordError(
                "密码含有 PDF 不支持的字符（打开密码只能使用 ASCII 字符），请检查后重试。",
                detail="password is not latin-1 encodable",
            ) from exc
        raise CorruptedPdfError(
            "文件已损坏或结构不完整，无法解析。",
            detail=f"{type(inner).__name__ if inner is not None else 'PdfminerException'}: {exc}",
        ) from exc
    except Exception as exc:  # pdfminer 之外的其他解析期异常
        raise CorruptedPdfError(
            "文件已损坏或结构不完整，无法解析。",
            detail=f"{type(exc).__name__}: {exc}",
        ) from exc


def probe(
    path: str,
    password: Optional[str] = None,
    max_bytes: int = MAX_FILE_BYTES,
    max_pages: int = MAX_PAGES,
) -> PdfInfo:
    """
    预检单个 PDF。

    依次检查：存在性 -> 体积上限 -> PDF 头 -> 能否打开（加密/损坏）-> 页数上限。
    任何一项不通过都抛 Pdf2WordError 子类，调用方据此标记跳过或索要密码。
    """
    if not os.path.exists(path):
        raise NotPdfError("文件不存在。", detail=path)
    if os.path.isdir(path):
        raise NotPdfError("这是一个文件夹，不是 PDF 文件。", detail=path)

    size = check_file_size(path, max_bytes)

    if size == 0:
        raise CorruptedPdfError("文件是空的（0 字节），无法解析。", detail="empty file")
    if not _looks_like_pdf(path):
        raise NotPdfError(
            "这不是 PDF 文件（未找到 PDF 文件头）。",
            detail="missing %PDF- header",
        )

    pdf = _open(path, password)
    try:
        pages = len(pdf.pages)
    finally:
        pdf.close()

    check_page_count(pages, max_pages)

    encrypted = False
    if password is not None:
        # 只有真的给了密码才值得多开一次，用来如实告诉用户"这文件是加密的"
        try:
            plain = pdfplumber.open(path)
            plain.close()
        except PdfminerException:
            encrypted = True

    return PdfInfo(path=os.path.abspath(path), size_bytes=size, pages=pages, encrypted=encrypted)
