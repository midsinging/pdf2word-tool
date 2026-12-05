# -*- coding: utf-8 -*-
"""
批量任务结果模型与汇总。

单个文件失败不影响整批：每个文件一条 TaskResult，
全部跑完后由 summarize() 汇总成给用户看的报告。
"""

from __future__ import annotations

import json
import os
from dataclasses import dataclass, field
from typing import List, Optional

STATUS_OK = "ok"
STATUS_SKIPPED = "skipped"
STATUS_FAILED = "failed"
STATUS_CANCELLED = "cancelled"

STATUS_LABELS = {
    STATUS_OK: "成功",
    STATUS_SKIPPED: "跳过",
    STATUS_FAILED: "失败",
    STATUS_CANCELLED: "已取消",
}


def status_for_error(exc) -> str:
    """
    把错误映射成任务状态。

    需求 3.3：损坏文件"跳过并标红"；200MB/2000 页超限也是跳过并提示。
    其余（密码不对、不是 PDF、未预期错误）算失败。

    "没识别到表格"也算跳过：文件本身没坏，是这个功能装不下它 ——
    用户该去用「PDF 转 Word」，不该看到一条红色"失败"以为程序坏了。
    """
    from .errors import (
        CorruptedPdfError,
        FileTooLargeError,
        NoTableFoundError,
        TooManyPagesError,
    )

    if isinstance(
        exc, (FileTooLargeError, TooManyPagesError, CorruptedPdfError, NoTableFoundError)
    ):
        return STATUS_SKIPPED
    return STATUS_FAILED


@dataclass
class TaskResult:
    """单个文件的转换结果。"""

    source: str
    status: str = STATUS_FAILED
    output: Optional[str] = None
    error_code: Optional[str] = None
    message: str = ""
    detail: str = ""
    stats: dict = field(default_factory=dict)
    hints: dict = field(default_factory=dict)

    @property
    def name(self) -> str:
        return os.path.basename(self.source)

    @property
    def status_label(self) -> str:
        return STATUS_LABELS.get(self.status, self.status)

    def as_dict(self) -> dict:
        return {
            "source": self.source,
            "name": self.name,
            "status": self.status,
            "status_label": self.status_label,
            "output": self.output,
            "error_code": self.error_code,
            "message": self.message,
            "detail": self.detail,
            "stats": self.stats,
            "hints": self.hints,
        }


@dataclass
class BatchReport:
    """整批任务的汇总。"""

    results: List[TaskResult] = field(default_factory=list)
    seconds: float = 0.0

    def add(self, result: TaskResult) -> None:
        self.results.append(result)

    def by_status(self, status: str) -> List[TaskResult]:
        return [r for r in self.results if r.status == status]

    @property
    def ok_count(self) -> int:
        return len(self.by_status(STATUS_OK))

    @property
    def skipped_count(self) -> int:
        return len(self.by_status(STATUS_SKIPPED))

    @property
    def failed_count(self) -> int:
        return len(self.by_status(STATUS_FAILED))

    @property
    def cancelled_count(self) -> int:
        return len(self.by_status(STATUS_CANCELLED))

    @property
    def total(self) -> int:
        return len(self.results)

    @property
    def attention_count(self) -> int:
        """转换成功但需要人工校对的文件数。"""
        return sum(1 for r in self.by_status(STATUS_OK) if r.hints.get("level") in ("check", "unreliable"))

    def as_dict(self) -> dict:
        return {
            "total": self.total,
            "ok": self.ok_count,
            "skipped": self.skipped_count,
            "failed": self.failed_count,
            "cancelled": self.cancelled_count,
            "need_attention": self.attention_count,
            "seconds": round(self.seconds, 2),
            "results": [r.as_dict() for r in self.results],
        }

    def to_json(self, path: str) -> None:
        """导出 JSON 报告。"""
        directory = os.path.dirname(os.path.abspath(path))
        if directory:
            os.makedirs(directory, exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            json.dump(self.as_dict(), f, ensure_ascii=False, indent=2)
