# -*- coding: utf-8 -*-
"""
PDF 拆分：按页码区间把源文件切成若干个独立 PDF。

为什么用 pypdf：本项目硬约束是禁用 AGPL，PyMuPDF / pdf2docx 都不能用；
pdfplumber 只能读，pypdfium2 定位是渲染。pypdf 是 BSD-3-Clause，纯 Python，
读写都在一个包里，打包不用带额外二进制（pikepdf 要额外带 qpdf，包体与打包风险更高）。

**为什么还要 pdfium 兜底**（2026-12-05 实测发现）：
真实样本 C「乡镇企业用地.pdf」的 xref 表畸形，pypdf 读结构时直接抛
`PdfReadError: Could not read Boolean object`，而 pdfplumber（pdfminer）与
pdfium 都能正常打开、正常渲染。也就是说"文字解析库能开"不代表"pypdf 能开"。
所以这里做成一主一备：
    pypdf（首选）   —— 能带元数据、纯 Python、行为可预期
    pdfium（兜底）  —— PDFium 的容错解析器，C++ 实现，畸形文件能开
触发兜底的条件只有一条：pypdf 报的是**结构性错误**（PdfReadError / 缺 AES 支持），
密码错误、非 PDF、超限这类"用户层面"的错误不会去兜底，否则只会把真问题藏起来。

其他约定：
  - 纯页面级操作，不解析文字、不渲染、不 OCR —— 扫描件也能拆，速度只跟页数有关；
  - 输出**一律不加密**，输入密码只在内存里用一次，不落盘；
  - 与 docx 转换共用 naming 的防覆盖机制，同名加序号，绝不覆盖；
  - 取消或中途失败时，**删掉本次已经写出的分段**，不留半套结果。
"""

from __future__ import annotations

import os
import time
from typing import Callable, List, Optional

import pypdfium2 as pdfium
from pypdf import PdfReader, PdfWriter
from pypdf.errors import DependencyError, EmptyFileError, PdfReadError

from ..infra.errors import (
    CancelledError,
    CorruptedPdfError,
    EncryptedPdfError,
    NotPdfError,
    OutputUnavailableError,
    PageSpecError,
    Pdf2WordError,
    WrongPasswordError,
)
from ..infra.limits import MAX_FILE_BYTES, MAX_PAGES
from ..infra.naming import release, reserve_path, resolve_before_save
from ..infra.probe import probe
from .pagespec import MODE_RANGES, PageRange, SplitPlan, build_plan

# 回调签名与转换保持一致：on_progress(当前份序号, 总份数, 阶段说明)
# 注意语义已变：这里"当前/总数"是**份**，不是页码。
ProgressCallback = Callable[[int, int, str], None]
CancelCheck = Callable[[], bool]

BACKEND_PYPDF = "pypdf"
BACKEND_PDFIUM = "pdfium"


# ---------------------------------------------------------------- 打开

def open_reader(src_path: str, password: Optional[str] = None) -> tuple:
    """
    用 pypdf 打开并解密，返回 (reader, 总页数, 是否加密)。

    把 pypdf 的异常翻译成本工程的统一错误类型 —— 界面和命令行只认这套。
    结构性错误会保留原始异常链（__cause__），拆分流程据此决定是否换 pdfium 兜底。
    """
    if not os.path.exists(src_path):
        raise NotPdfError("文件不存在。", detail=src_path)
    if os.path.isdir(src_path):
        raise NotPdfError("这是一个文件夹，不是 PDF 文件。", detail=src_path)

    try:
        reader = PdfReader(src_path)
    except FileNotFoundError as exc:  # 竞态：检查之后文件被删
        raise NotPdfError("文件不存在。", detail=src_path) from exc
    except EmptyFileError as exc:
        raise CorruptedPdfError("文件是空的（0 字节），无法解析。", detail="empty file") from exc
    except PdfReadError as exc:
        raise CorruptedPdfError(
            "文件已损坏或结构不完整，无法解析。", detail=f"PdfReadError: {exc}"
        ) from exc
    except OSError as exc:
        raise NotPdfError("文件无法读取。", detail=f"{type(exc).__name__}: {exc}") from exc

    was_encrypted = bool(reader.is_encrypted)
    if was_encrypted:
        try:
            # 空用户密码的"仅限制编辑"文件，decrypt("") 也能通过
            ok = reader.decrypt(password or "")
        except DependencyError as exc:
            # 缺 cryptography 时 AES 解不开。这属于环境问题，不能让用户以为文件坏了，
            # 也不该就此失败 —— 交给 pdfium 兜底（PDFium 自带 AES 实现）。
            raise CorruptedPdfError(
                "这个 PDF 使用了 AES 加密，pypdf 当前缺少解密支持。",
                detail=f"DependencyError: {exc}",
            ) from exc
        except Exception as exc:
            raise CorruptedPdfError(
                "文件已加密，但解密时出错，文件可能已损坏。",
                detail=f"{type(exc).__name__}: {exc}",
            ) from exc
        if not ok:
            if password is None:
                raise EncryptedPdfError(
                    "文件已加密，需要输入打开密码。",
                    detail="pypdf: not decrypted (no password supplied)",
                )
            raise WrongPasswordError(
                "密码不正确，无法打开该文件。", detail="pypdf: not decrypted"
            )

    try:
        total = len(reader.pages)
    except PdfReadError as exc:
        raise CorruptedPdfError(
            "文件已损坏，无法读取页面列表。", detail=f"PdfReadError: {exc}"
        ) from exc
    except Exception as exc:
        raise CorruptedPdfError(
            "文件已损坏，无法读取页面列表。", detail=f"{type(exc).__name__}: {exc}"
        ) from exc

    return reader, total, was_encrypted


def open_pdfium(src_path: str, password: Optional[str] = None) -> tuple:
    """用 pdfium 打开（兜底路径），返回 (doc, 总页数, 是否加密)。"""
    try:
        doc = pdfium.PdfDocument(src_path, password=password or "")
    except Exception as exc:
        message = str(exc)
        if "password" in message.lower():
            if password is None:
                raise EncryptedPdfError(
                    "文件已加密，需要输入打开密码。", detail=f"pdfium: {message}"
                ) from exc
            raise WrongPasswordError(
                "密码不正确，无法打开该文件。", detail=f"pdfium: {message}"
            ) from exc
        raise CorruptedPdfError(
            "文件已损坏或结构不完整，无法解析。", detail=f"pdfium: {message}"
        ) from exc

    try:
        total = len(doc)
    except Exception as exc:
        doc.close()
        raise CorruptedPdfError(
            "文件已损坏，无法读取页面列表。", detail=f"pdfium: {exc}"
        ) from exc
    # pypdfium2 没有公开的 is_encrypted 接口；兜底路径只在 pypdf 打不开时走到，
    # 需要密码才打开的文件在这里就是加密的。
    return doc, total, password is not None


# ---------------------------------------------------------------- 写出

def _copy_metadata(writer: PdfWriter, reader: PdfReader) -> None:
    """尽量把标题、作者等元数据带过去；带不过去不算失败。"""
    try:
        meta = reader.metadata
    except Exception:
        return
    if not meta:
        return
    try:
        writer.add_metadata({k: str(v) for k, v in meta.items() if v is not None})
    except Exception:
        pass


def _cleanup(created: List[str]) -> None:
    """删掉本次已写出的分段并释放占位。失败也不中断（尽力而为）。"""
    for path in created:
        try:
            os.remove(path)
        except OSError:
            pass
        release(path)


def _make_exporter(backend: str, doc):
    """返回 exporter(part, target)：由后端自己把某几页写进 target。"""
    if backend == BACKEND_PYPDF:

        def export(part: PageRange, target: str) -> None:
            writer = PdfWriter()
            for page_no in range(part.start - 1, part.end):
                writer.add_page(doc.pages[page_no])
            _copy_metadata(writer, doc)
            with open(target, "wb") as f:
                writer.write(f)

        return export

    def export_pdfium(part: PageRange, target: str) -> None:
        # 兜底路径不带元数据：PdfDocument.new() 是空文档，PDFium 没给公开的写元数据接口
        new_doc = pdfium.PdfDocument.new()
        try:
            new_doc.import_pages(doc, list(range(part.start - 1, part.end)))
            new_doc.save(target)
        finally:
            new_doc.close()

    return export_pdfium


def _run_parts(
    backend: str,
    doc,
    plan: SplitPlan,
    directory: str,
    stem: str,
    total: int,
    on_progress: Optional[ProgressCallback],
    should_cancel: Optional[CancelCheck],
) -> List[str]:
    """按计划逐份写出。取消/失败时清掉本次已写的文件再抛。"""
    export = _make_exporter(backend, doc)
    created: List[str] = []
    outputs: List[str] = []

    try:
        for i, part in enumerate(plan.parts):
            if should_cancel and should_cancel():
                raise CancelledError("拆分已取消。")
            if on_progress:
                on_progress(i + 1, plan.count, "正在拆分")

            try:
                target = reserve_path(directory, f"{stem}_{part.label(total)}", ".pdf")
                target = resolve_before_save(target)
            except OSError as exc:
                # 目录无写权限 / 被同名文件占用 / 磁盘满 / 路径超长
                raise OutputUnavailableError(
                    "无法在输出目录创建文件，请检查该目录是否存在、是否有写入权限、磁盘是否已满。",
                    detail=f"{type(exc).__name__}: {exc}",
                ) from exc

            created.append(target)  # 先登记：写失败时也要能删掉半截文件
            try:
                export(part, target)
            except OSError as exc:
                raise OutputUnavailableError(
                    "无法写入输出文件，请检查输出目录是否可写、磁盘是否已满。",
                    detail=f"{type(exc).__name__}: {exc}",
                ) from exc
            except Pdf2WordError:
                raise
            except Exception as exc:
                raise CorruptedPdfError(
                    f"拆分第 {part.as_text()} 页时失败，文件可能已损坏。",
                    detail=f"{type(exc).__name__}: {exc}",
                ) from exc

            outputs.append(target)
    except BaseException:
        _cleanup(created)
        raise

    return outputs


# ---------------------------------------------------------------- 主流程

def _split_with_backend(
    backend: str,
    src_abs: str,
    directory: str,
    stem: str,
    plan: SplitPlan,
    password: Optional[str],
    on_progress: Optional[ProgressCallback],
    should_cancel: Optional[CancelCheck],
) -> dict:
    t0 = time.time()
    if backend == BACKEND_PYPDF:
        doc, total, was_encrypted = open_reader(src_abs, password)
    else:
        doc, total, was_encrypted = open_pdfium(src_abs, password)

    try:
        if plan.total != total:
            # 预检（pdfplumber）与写出库对页数的认定不一致，极少见但确实存在。
            # 以写出库为准重算区间，避免越界切页切出半截文件。
            fixed: List[PageRange] = []
            changed = 0
            for r in plan.parts:
                if r.start > total:
                    raise PageSpecError(
                        f"起始页 {r.start} 超过实际页数 {total}（预检时为 {plan.total} 页）。",
                        detail=f"start={r.start}, total={total}",
                    )
                if r.end > total:
                    fixed.append(PageRange(r.start, total))
                    changed += 1
                else:
                    fixed.append(r)
            plan = SplitPlan(
                total=total, mode=plan.mode, parts=fixed, clamped=plan.clamped + changed
            )

        outputs = _run_parts(
            backend, doc, plan, directory, stem, total, on_progress, should_cancel
        )
    finally:
        try:
            doc.close()
        except Exception:
            pass

    bytes_written = 0
    for path in outputs:
        try:
            bytes_written += os.path.getsize(path)
        except OSError:
            pass

    return {
        "source": src_abs,
        "backend": backend,
        "mode": plan.mode,
        "ranges": plan.ranges_text(),
        "pages": total,
        "parts": len(outputs),
        "clamped": plan.clamped,
        "encrypted": was_encrypted,
        "outputs": outputs,
        "output": directory,
        "output_kb": round(bytes_written / 1024, 1),
        "seconds": round(time.time() - t0, 2),
        "description": plan.describe(),
    }


def _structural_failure(exc: BaseException) -> bool:
    """这次失败是"pypdf 读不懂结构"，换 pdfium 有机会救回来吗？"""
    cause = exc.__cause__
    return isinstance(cause, (PdfReadError, DependencyError, EmptyFileError))


def split_pdf(
    src_path: str,
    out_dir: Optional[str],
    plan: SplitPlan,
    password: Optional[str] = None,
    on_progress: Optional[ProgressCallback] = None,
    should_cancel: Optional[CancelCheck] = None,
) -> dict:
    """
    按 plan 拆分一个 PDF。

    返回统计 dict（含 outputs 列表与 backend）。
    pypdf 读结构失败时自动换 pdfium 重试一次；两者都失败才报"文件已损坏"。
    取消抛 CancelledError，密码/规则类错误抛对应 Pdf2WordError 子类。
    """
    src_abs = os.path.abspath(src_path)
    directory = os.path.abspath(out_dir) if out_dir else os.path.dirname(src_abs)
    stem = os.path.splitext(os.path.basename(src_abs))[0]

    try:
        return _split_with_backend(
            BACKEND_PYPDF, src_abs, directory, stem, plan, password, on_progress, should_cancel
        )
    except CorruptedPdfError as exc:
        if not _structural_failure(exc) or (should_cancel and should_cancel()):
            raise
        # pypdf 读不懂结构（真实样本 C 就是），换 PDFium 的容错解析器再试一次。
        # _run_parts 已经把半成品清干净了，这里可以安全重来。
        return _split_with_backend(
            BACKEND_PDFIUM, src_abs, directory, stem, plan, password, on_progress, should_cancel
        )


def split_with_spec(
    src_path: str,
    out_dir: Optional[str] = None,
    mode: str = MODE_RANGES,
    spec: str = "",
    every: Optional[int] = None,
    parts: Optional[int] = None,
    password: Optional[str] = None,
    on_progress: Optional[ProgressCallback] = None,
    should_cancel: Optional[CancelCheck] = None,
    max_bytes: int = MAX_FILE_BYTES,
    max_pages: int = MAX_PAGES,
) -> dict:
    """
    先预检再拆的便捷入口（命令行、自检用）。

    界面走的是"预检 -> 让用户看份数 -> 再拆"，所以它直接用 split_pdf，
    不在每次重跑一遍预检。
    """
    info = probe(src_path, password=password, max_bytes=max_bytes, max_pages=max_pages)
    plan = build_plan(info.pages, mode=mode, spec=spec, every=every, parts=parts)
    return split_pdf(
        src_path,
        out_dir,
        plan,
        password=password,
        on_progress=on_progress,
        should_cancel=should_cancel,
    )
