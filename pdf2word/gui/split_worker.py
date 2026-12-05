# -*- coding: utf-8 -*-
"""
拆分页签的工作线程。

直接继承 ConversionWorker，把三样已经验证过的东西整份拿来用：
  - 密码解析（含非 ASCII 密码、3 次重试、取消时放行等待）
  - 暂停 / 取消（真阻塞、真检查）
  - 批量失败隔离与 batchFinished 必发出

只覆盖一个方法 `_run_one` —— 每个源文件由"转成一份 docx"变成"拆成若干份 PDF"。
进度语义随之改变：taskProgress 的 cur/total 是**份**，不是页码。
"""

from __future__ import annotations

from typing import List, Optional

from ..core.pagespec import build_plan
from ..core.splitter import split_pdf
from ..infra.errors import CancelledError, Pdf2WordError, PageSpecError
from ..infra.report import STATUS_CANCELLED, STATUS_FAILED, TaskResult
from .worker import ConversionWorker


class SplitWorker(ConversionWorker):
    """跑一批拆分任务。信号与 ConversionWorker 完全一致。"""

    def __init__(
        self,
        rows: List[int],
        paths: List[str],
        out_dir: Optional[str] = None,
        mode: str = "ranges",
        spec: str = "",
        every: Optional[int] = None,
        parts: Optional[int] = None,
        passwords: Optional[List[str]] = None,
        parent=None,
    ):
        super().__init__(
            rows=rows,
            paths=paths,
            out_dir=out_dir,
            max_pages=None,  # 拆分不做"只拆前 N 页"这类截断
            passwords=passwords,
            parent=parent,
        )
        self.mode = mode
        self.spec = spec
        self.every = every
        self.parts = parts

    def _run_one(self, row: int, path: str) -> TaskResult:
        # 1) 预检 + 密码（与转换共用，加密件也会走同一个密码弹窗）
        try:
            password, info = self._resolve_password(row, path)
        except CancelledError as exc:
            return TaskResult(source=path, status=STATUS_CANCELLED, message=exc.message)
        except Pdf2WordError as exc:
            return TaskResult(
                source=path,
                status=self._status_for(exc),
                error_code=exc.code,
                message=exc.message,
                detail=exc.detail or "",
            )
        except Exception as exc:
            return TaskResult(
                source=path,
                status=STATUS_FAILED,
                error_code="internal",
                message=f"预检时发生未预期的错误：{type(exc).__name__}",
                detail=str(exc),
            )

        if self._cancel.is_set():
            return TaskResult(source=path, status=STATUS_CANCELLED, message="拆分已取消。")

        # 2) 规则 -> 区间清单。放在密码之后，是因为份数要按这个文件的页数算。
        try:
            plan = build_plan(
                info.pages, mode=self.mode, spec=self.spec, every=self.every, parts=self.parts
            )
        except PageSpecError as exc:
            return TaskResult(
                source=path,
                status=STATUS_FAILED,
                error_code=exc.code,
                message=exc.message,
                detail=exc.detail or "",
            )

        # 3) 逐份写出
        def on_progress(cur: int, total: int, _stage: str) -> None:
            self.taskProgress.emit(row, cur, total)
            self._wait_if_paused()

        try:
            stats = split_pdf(
                path,
                self.out_dir,
                plan,
                password=password,
                on_progress=on_progress,
                should_cancel=self._should_cancel,
            )
        except CancelledError as exc:
            return TaskResult(source=path, status=STATUS_CANCELLED, message=exc.message)
        except Pdf2WordError as exc:
            return TaskResult(
                source=path,
                status=self._status_for(exc),
                error_code=exc.code,
                message=exc.message,
                detail=exc.detail or "",
            )
        except Exception as exc:
            return TaskResult(
                source=path,
                status=STATUS_FAILED,
                error_code="internal",
                message=f"拆分时发生未预期的错误：{type(exc).__name__}",
                detail=str(exc),
            )

        message = f"拆成 {stats['parts']} 份"
        if stats.get("backend") == "pdfium":
            # pypdf 读不懂这种文件的交叉引用表，换 PDFium 才拆开。
            # 结果是对的，但值得让用户知道这条路径走过兜底。
            message += "（用了容错解析）"
        if stats.get("clamped"):
            message += f"，{stats['clamped']} 个范围超出页数已截断"

        return TaskResult(
            source=path,
            status="ok",
            output=stats.get("output"),
            message=message,
            stats=stats,
        )
