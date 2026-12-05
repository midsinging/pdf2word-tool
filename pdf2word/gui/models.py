# -*- coding: utf-8 -*-
"""
任务模型：文件列表的状态与表格展示。

状态机：
    pending -> running -> ok / failed / skipped / cancelled
    failed / skipped / cancelled -> pending（重试）

标红规则（需求 3.3）：损坏文件跳过并标红；失败项同样标红以示区分。
"""

from __future__ import annotations

import os
from dataclasses import dataclass, field
from typing import Dict, List, Optional

from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt
from PySide6.QtGui import QBrush, QColor

STATUS_PENDING = "pending"
STATUS_RUNNING = "running"
STATUS_OK = "ok"
STATUS_FAILED = "failed"
STATUS_SKIPPED = "skipped"
STATUS_CANCELLED = "cancelled"

STATUS_LABELS = {
    STATUS_PENDING: "待转换",
    STATUS_RUNNING: "转换中",
    STATUS_OK: "成功",
    STATUS_FAILED: "失败",
    STATUS_SKIPPED: "跳过",
    STATUS_CANCELLED: "已取消",
}

# 需要标红的状态
RED_STATUSES = {STATUS_FAILED, STATUS_SKIPPED}

COL_FILE = 0
COL_STATUS = 1
COL_PROGRESS = 2
COL_NOTE = 3
HEADERS = ["文件", "状态", "进度", "说明"]

RED = QColor("#c62828")
GREY = QColor("#757575")
GREEN = QColor("#2e7d32")
AMBER = QColor("#b26a00")


@dataclass
class TaskItem:
    """列表里的一个文件。"""

    path: str
    status: str = STATUS_PENDING
    pages: int = 0
    size_bytes: int = 0
    progress_cur: int = 0
    progress_total: int = 0
    message: str = ""
    detail: str = ""
    error_code: str = ""
    output: str = ""
    hints: Dict = field(default_factory=dict)
    password: Optional[str] = None
    # 动作名："转换" 或 "拆分"。只影响文案（正在转换…/正在拆分…），
    # 两个页签共用同一套表格与状态机。
    verb: str = "转换"
    parts: int = 0  # 拆分：这个源文件拆成了几份（转换恒为 0）
    tables: int = 0  # 转 Excel：导出了几张表（其余功能恒为 0）

    @property
    def name(self) -> str:
        return os.path.basename(self.path)

    @property
    def percent(self) -> int:
        if self.progress_total <= 0:
            return 0
        return int(self.progress_cur * 100 / self.progress_total)

    @property
    def note(self) -> str:
        """说明列的文本。"""
        if self.status == STATUS_PENDING:
            return ""
        if self.status == STATUS_RUNNING:
            return f"正在{self.verb}…"
        if self.status == STATUS_OK:
            parts = []
            if self.pages:
                parts.append(f"{self.pages} 页")
            if self.parts:
                parts.append(f"拆出 {self.parts} 份")
            if self.tables:
                parts.append(f"{self.tables} 张表")
            if self.hints.get("label") and self.hints.get("level") != "none":
                parts.append(self.hints["label"])
            return " · ".join(parts) if parts else f"{self.verb}完成"
        return self.message

    @property
    def tooltip(self) -> str:
        lines = [self.path]
        if self.message:
            lines.append(self.message)
        if self.detail:
            lines.append(f"技术细节：{self.detail}")
        for m in self.hints.get("messages", []):
            lines.append(f"提示：{m}")
        if self.output:
            lines.append(f"输出：{self.output}")
        return "\n".join(lines)


class TaskTableModel(QAbstractTableModel):
    """文件列表的表格模型。"""

    def __init__(self, parent=None, status_labels: Optional[Dict[str, str]] = None, verb: str = "转换"):
        super().__init__(parent)
        self._items: List[TaskItem] = []
        self._verb = verb
        # 拆分页签要显示"待拆分/拆分中"，靠这个覆盖默认文案
        self._labels = dict(STATUS_LABELS)
        if status_labels:
            self._labels.update(status_labels)

    # ---- Qt 接口

    def rowCount(self, parent=QModelIndex()) -> int:
        return 0 if parent.isValid() else len(self._items)

    def columnCount(self, parent=QModelIndex()) -> int:
        return 0 if parent.isValid() else len(HEADERS)

    def headerData(self, section, orientation, role=Qt.DisplayRole):
        if role == Qt.DisplayRole and orientation == Qt.Horizontal:
            return HEADERS[section]
        return None

    def data(self, index: QModelIndex, role=Qt.DisplayRole):
        if not index.isValid():
            return None
        item = self._items[index.row()]
        col = index.column()

        if role == Qt.DisplayRole:
            if col == COL_FILE:
                return item.name
            if col == COL_STATUS:
                return self._labels.get(item.status, item.status)
            if col == COL_PROGRESS:
                return item.percent if item.status == STATUS_RUNNING else (
                    100 if item.status == STATUS_OK else 0
                )
            if col == COL_NOTE:
                return item.note
            return None

        if role == Qt.ToolTipRole:
            return item.tooltip

        if role == Qt.ForegroundRole:
            if item.status in RED_STATUSES:
                return QBrush(RED)
            if item.status == STATUS_OK:
                return QBrush(GREEN)
            if item.status == STATUS_CANCELLED:
                return QBrush(GREY)
            if item.status == STATUS_RUNNING:
                return QBrush(AMBER)
            return None

        if role == Qt.TextAlignmentRole and col in (COL_STATUS, COL_PROGRESS):
            return int(Qt.AlignCenter)

        return None

    # ---- 业务操作

    def items(self) -> List[TaskItem]:
        return self._items

    def item_at(self, row: int) -> Optional[TaskItem]:
        if 0 <= row < len(self._items):
            return self._items[row]
        return None

    def add_paths(self, paths: List[str]) -> int:
        """追加文件，已存在的路径不重复添加。返回新增数量。"""
        existing = {os.path.normcase(os.path.abspath(i.path)) for i in self._items}
        new_items: List[TaskItem] = []
        for p in paths:
            abs_p = os.path.abspath(p)
            key = os.path.normcase(abs_p)
            if key in existing:
                continue
            existing.add(key)
            new_items.append(TaskItem(path=abs_p, verb=self._verb))

        if not new_items:
            return 0
        start = len(self._items)
        self.beginInsertRows(QModelIndex(), start, start + len(new_items) - 1)
        self._items.extend(new_items)
        self.endInsertRows()
        return len(new_items)

    def clear(self) -> None:
        if not self._items:
            return
        self.beginResetModel()
        self._items = []
        self.endResetModel()

    def clear_finished(self) -> None:
        """移除已成功的行。"""
        keep = [i for i in self._items if i.status != STATUS_OK]
        if len(keep) == len(self._items):
            return
        self.beginResetModel()
        self._items = keep
        self.endResetModel()

    def rows_with_status(self, *statuses: str) -> List[int]:
        return [n for n, i in enumerate(self._items) if i.status in statuses]

    def reset_rows(self, rows: List[int]) -> None:
        """把指定行重置为待转换（用于重试）。"""
        if not rows:
            return
        for row in rows:
            item = self.item_at(row)
            if item is None:
                continue
            item.status = STATUS_PENDING
            item.progress_cur = 0
            item.progress_total = 0
            item.message = ""
            item.detail = ""
            item.error_code = ""
            item.output = ""
            item.hints = {}
        top = min(rows)
        bottom = max(rows)
        self.dataChanged.emit(
            self.index(top, 0), self.index(bottom, len(HEADERS) - 1)
        )

    def _emit_row(self, row: int) -> None:
        if not (0 <= row < len(self._items)):
            return
        self.dataChanged.emit(
            self.index(row, 0), self.index(row, len(HEADERS) - 1)
        )

    def mark_running(self, row: int) -> None:
        item = self.item_at(row)
        if item is None:
            return
        item.status = STATUS_RUNNING
        item.progress_cur = 0
        item.progress_total = 0
        item.message = ""
        item.detail = ""
        item.error_code = ""
        self._emit_row(row)

    def mark_progress(self, row: int, cur: int, total: int) -> None:
        item = self.item_at(row)
        if item is None:
            return
        item.progress_cur = cur
        item.progress_total = total
        self._emit_row(row)

    def mark_result(self, row: int, result) -> None:
        """用工作线程返回的 TaskResult 更新一行。"""
        item = self.item_at(row)
        if item is None:
            return
        item.status = result.status
        item.message = result.message
        item.detail = result.detail
        item.error_code = result.error_code or ""
        item.output = result.output or ""
        item.hints = result.hints or {}
        stats = result.stats or {}
        item.pages = stats.get("pages", item.pages)
        item.parts = int(stats.get("parts", 0) or 0)
        item.tables = int(stats.get("tables", 0) or 0)
        if result.status == STATUS_OK:
            item.progress_cur = item.progress_total = max(stats.get("pages", 0), 1)
        self._emit_row(row)

    # ---- 汇总

    def counts(self) -> Dict[str, int]:
        result = {s: 0 for s in STATUS_LABELS}
        for item in self._items:
            result[item.status] = result.get(item.status, 0) + 1
        return result

    def attention_count(self) -> int:
        """转换成功但需人工校对的文件数。"""
        return sum(
            1
            for i in self._items
            if i.status == STATUS_OK and i.hints.get("level") in ("check", "unreliable")
        )
