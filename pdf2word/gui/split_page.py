# -*- coding: utf-8 -*-
"""
「PDF 拆分」页签。

交互与「PDF 转 Word」刻意保持一致：拖入 PDF → 选规则 → 点开始，其余按钮位置相同。
这样用户不用学第二套操作。

与转换页签的差别只有一处：一个源文件会产出**多份**输出，
所以进度按"份"推进，说明列显示"11 页 · 拆出 3 份"。
"""

from __future__ import annotations

import os
from typing import List, Optional

from PySide6.QtCore import Qt, QThread, QUrl, Signal
from PySide6.QtGui import QDesktopServices, QDragEnterEvent, QDropEvent
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QSpinBox,
    QStackedWidget,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from .. import __app_name__
from ..core.pagespec import MODE_EVERY, MODE_PARTS, MODE_RANGES, parse_range_text
from ..infra.errors import PageSpecError
from ..infra.limits import MAX_PAGES
from .models import (
    COL_FILE,
    COL_NOTE,
    COL_PROGRESS,
    COL_STATUS,
    STATUS_FAILED,
    STATUS_OK,
    STATUS_PENDING,
    TaskTableModel,
)
from .split_worker import SplitWorker
from .widgets import DropArea, ProgressBarDelegate

MODE_LABELS = [
    ("按页码范围", MODE_RANGES),
    ("固定每 N 页一份", MODE_EVERY),
    ("按份数均分", MODE_PARTS),
]

HINTS = {
    MODE_RANGES: "例：1-3,5,8-10 → 拆 3 份；7- 表示第 7 页到末页，-5 表示首页到第 5 页",
    MODE_EVERY: "每个文件按固定页数切分，最后一份不足 N 页按实际页数出",
    MODE_PARTS: "按份数均分，除不尽的余数补给靠前的份（11 页分 3 份 → 4/4/3）",
}


class SplitPage(QWidget):
    """拆分页签。"""

    busyChanged = Signal(bool)

    def __init__(self, parent=None):
        super().__init__(parent)
        # 整页可拖入。以前只有虚线框接文件，落在页签其他地方的松手会
        # 冒泡到主窗口、被当成转 Word 的文件（拖放落点 bug）。
        self.setAcceptDrops(True)
        self._thread: Optional[QThread] = None
        self._worker: Optional[SplitWorker] = None
        self._running = False
        self._known_passwords: List[str] = []
        self._done_in_batch = 0
        self._batch_size = 0

        self._build_ui()
        self._update_buttons()

    # ---------------------------------------------------------------- 界面搭建

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(14, 14, 14, 14)
        root.setSpacing(10)

        # 1) 拖拽区
        self.drop_area = DropArea(title_text="把要拆分的 PDF 拖到这里")
        self.drop_area.filesDropped.connect(self._on_dropped)
        self.drop_area.clicked.connect(self._on_add_files)
        root.addWidget(self.drop_area)

        # 2) 添加按钮行
        add_row = QHBoxLayout()
        self.btn_add_files = QPushButton("添加文件")
        self.btn_add_files.clicked.connect(self._on_add_files)
        self.btn_add_folder = QPushButton("添加文件夹")
        self.btn_add_folder.clicked.connect(self._on_add_folder)
        add_row.addWidget(self.btn_add_files)
        add_row.addWidget(self.btn_add_folder)
        add_row.addStretch(1)
        self.lbl_count = QLabel("尚未添加文件")
        self.lbl_count.setStyleSheet("color: #757575;")
        add_row.addWidget(self.lbl_count)
        root.addLayout(add_row)

        # 3) 拆分规则
        rule_row = QHBoxLayout()
        rule_row.addWidget(QLabel("拆分方式"))
        self.cmb_mode = QComboBox()
        for label, _mode in MODE_LABELS:
            self.cmb_mode.addItem(label)
        self.cmb_mode.currentIndexChanged.connect(self._on_mode_changed)
        rule_row.addWidget(self.cmb_mode)

        self.stack = QStackedWidget()
        self.edit_ranges = QLineEdit()
        self.edit_ranges.setPlaceholderText("1-3,5,8-10")
        self.edit_ranges.setMinimumWidth(220)
        self.edit_ranges.returnPressed.connect(self._on_start)
        self.spin_every = QSpinBox()
        self.spin_every.setRange(1, MAX_PAGES)
        self.spin_every.setValue(10)
        self.spin_every.setPrefix("每 ")
        self.spin_every.setSuffix(" 页一份")
        self.spin_parts = QSpinBox()
        self.spin_parts.setRange(1, MAX_PAGES)
        self.spin_parts.setValue(2)
        self.spin_parts.setPrefix("平均拆成 ")
        self.spin_parts.setSuffix(" 份")
        self.stack.addWidget(self.edit_ranges)
        self.stack.addWidget(self.spin_every)
        self.stack.addWidget(self.spin_parts)
        rule_row.addWidget(self.stack, stretch=1)
        root.addLayout(rule_row)

        self.lbl_rule_hint = QLabel()
        self.lbl_rule_hint.setStyleSheet("color: #757575;")
        self.lbl_rule_hint.setWordWrap(True)
        root.addWidget(self.lbl_rule_hint)

        # 4) 文件列表
        self.model = TaskTableModel(
            self,
            status_labels={STATUS_PENDING: "待拆分", "running": "拆分中"},
            verb="拆分",
        )
        self.table = QTableView()
        self.table.setModel(self.model)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        self.table.verticalHeader().setDefaultSectionSize(28)
        self.table.verticalHeader().setVisible(False)
        self.table.setItemDelegateForColumn(COL_PROGRESS, ProgressBarDelegate(self.table))

        header = self.table.horizontalHeader()
        header.setSectionResizeMode(COL_FILE, QHeaderView.Stretch)
        header.setSectionResizeMode(COL_STATUS, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(COL_PROGRESS, QHeaderView.Fixed)
        header.setSectionResizeMode(COL_NOTE, QHeaderView.ResizeToContents)
        self.table.setColumnWidth(COL_PROGRESS, 150)
        root.addWidget(self.table, stretch=1)

        # 5) 输出目录
        out_row = QHBoxLayout()
        self.chk_same_dir = QCheckBox("输出到源文件所在目录")
        self.chk_same_dir.setChecked(True)
        self.chk_same_dir.toggled.connect(self._on_same_dir_toggled)
        self.edit_out = QLineEdit()
        self.edit_out.setReadOnly(True)
        self.edit_out.setPlaceholderText("与源文件同目录")
        self.btn_browse = QPushButton("浏览…")
        self.btn_browse.clicked.connect(self._on_browse_out)
        self.btn_browse.setEnabled(False)
        out_row.addWidget(self.chk_same_dir)
        out_row.addWidget(self.edit_out, stretch=1)
        out_row.addWidget(self.btn_browse)
        root.addLayout(out_row)

        # 6) 总进度
        prog_row = QHBoxLayout()
        self.lbl_status = QLabel("就绪")
        self.lbl_status.setMinimumWidth(260)
        self.bar_total = QProgressBar()
        self.bar_total.setRange(0, 100)
        self.bar_total.setValue(0)
        prog_row.addWidget(self.lbl_status)
        prog_row.addWidget(self.bar_total, stretch=1)
        root.addLayout(prog_row)

        # 7) 底部操作栏
        bar = QHBoxLayout()
        self.btn_start = QPushButton("开始拆分")
        self.btn_start.setDefault(True)
        self.btn_start.setMinimumHeight(36)
        self.btn_start.clicked.connect(self._on_start)
        self.btn_cancel = QPushButton("取消")
        self.btn_cancel.setMinimumHeight(36)
        self.btn_cancel.clicked.connect(self._on_cancel)
        self.btn_clear = QPushButton("清空列表")
        self.btn_clear.setMinimumHeight(36)
        self.btn_clear.clicked.connect(self._on_clear)
        self.btn_open_out = QPushButton("打开输出目录")
        self.btn_open_out.setMinimumHeight(36)
        self.btn_open_out.clicked.connect(self._on_open_out)

        bar.addWidget(self.btn_start)
        bar.addWidget(self.btn_cancel)
        bar.addStretch(1)
        bar.addWidget(self.btn_clear)
        bar.addWidget(self.btn_open_out)
        root.addLayout(bar)

        self._on_mode_changed(0)

    # ---------------------------------------------------------------- 规则

    def current_mode(self) -> str:
        return MODE_LABELS[self.cmb_mode.currentIndex()][1]

    def _on_mode_changed(self, index: int) -> None:
        self.stack.setCurrentIndex(index)
        self.lbl_rule_hint.setText(HINTS[self.current_mode()])

    def _validate_rule(self) -> bool:
        """
        开跑前先拦明显写错的规则。

        此时还不知道每个文件多少页，所以用页数上限（2000）做语法校验：
        语法错误（乱写、0 页、起止颠倒）当场报出来，超出页数留给每个文件自己裁。
        """
        if self.current_mode() != MODE_RANGES:
            return True
        text = self.edit_ranges.text().strip()
        try:
            parse_range_text(text, MAX_PAGES)
        except PageSpecError as exc:
            QMessageBox.warning(self, "页码范围写得不对", exc.message)
            self.edit_ranges.setFocus()
            return False
        return True

    # ---------------------------------------------------------------- 拖拽与添加

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event: QDropEvent) -> None:
        paths = [u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()]
        if paths:
            self._on_dropped(paths)

    def _on_dropped(self, paths: List[str]) -> None:
        if self._running:
            self._notify("正在拆分中，请等本批完成后再添加文件。")
            return
        pdfs = self._expand(paths)
        added = self.model.add_paths(pdfs)
        if added == 0 and pdfs:
            self._notify("这些文件已经在列表里了。")
        self._refresh_count()
        self._update_buttons()

    @staticmethod
    def _expand(paths: List[str]) -> List[str]:
        """把文件夹展开成其中的 PDF（不递归），文件原样保留。"""
        out: List[str] = []
        for p in paths:
            if os.path.isdir(p):
                for name in sorted(os.listdir(p)):
                    if name.lower().endswith(".pdf") and not name.startswith("~$"):
                        out.append(os.path.join(p, name))
            else:
                out.append(p)
        return out

    def _on_add_files(self) -> None:
        if self._running:
            return
        files, _ = QFileDialog.getOpenFileNames(
            self, "选择 PDF 文件", "", "PDF 文件 (*.pdf);;所有文件 (*)"
        )
        if files:
            self._on_dropped(files)

    def _on_add_folder(self) -> None:
        if self._running:
            return
        folder = QFileDialog.getExistingDirectory(self, "选择包含 PDF 的文件夹")
        if folder:
            self._on_dropped([folder])

    # ---------------------------------------------------------------- 输出目录

    def _on_same_dir_toggled(self, checked: bool) -> None:
        self.btn_browse.setEnabled(not checked)
        self.edit_out.setEnabled(not checked)
        if checked:
            self.edit_out.clear()
            self.edit_out.setPlaceholderText("与源文件同目录")

    def _on_browse_out(self) -> None:
        folder = QFileDialog.getExistingDirectory(self, "选择输出目录")
        if folder:
            self.edit_out.setText(folder)

    def _out_dir(self) -> Optional[str]:
        if self.chk_same_dir.isChecked():
            return None
        return self.edit_out.text().strip() or None

    def _on_open_out(self) -> None:
        target = self._out_dir()
        if target is None:
            item = self.model.item_at(0)
            target = os.path.dirname(item.path) if item else os.path.expanduser("~")
        if os.path.isdir(target):
            QDesktopServices.openUrl(QUrl.fromLocalFile(target))
        else:
            self._notify("输出目录还不存在。")

    # ---------------------------------------------------------------- 拆分控制

    def _pending_rows(self) -> List[int]:
        return self.model.rows_with_status(STATUS_PENDING)

    def _on_start(self) -> None:
        if self._running:
            return
        rows = self._pending_rows()
        if not rows:
            self._notify("没有待拆分的文件。")
            return
        if not self._validate_rule():
            return
        self._start_batch(rows)

    def _start_batch(self, rows: List[int]) -> None:
        paths = [self.model.item_at(r).path for r in rows]
        self.model.reset_rows(rows)

        self._worker = SplitWorker(
            rows=rows,
            paths=paths,
            out_dir=self._out_dir(),
            mode=self.current_mode(),
            spec=self.edit_ranges.text().strip(),
            every=self.spin_every.value(),
            parts=self.spin_parts.value(),
            passwords=self._known_passwords,
        )
        self._thread = QThread(self)
        self._worker.moveToThread(self._thread)

        self._thread.started.connect(self._worker.run)
        self._worker.taskStarted.connect(self.model.mark_running)
        self._worker.taskProgress.connect(self._on_progress)
        self._worker.taskFinished.connect(self._on_task_finished)
        self._worker.needPassword.connect(self._on_need_password)
        self._worker.passwordLearned.connect(self._on_password_learned)
        self._worker.batchFinished.connect(self._on_batch_finished)

        self._running = True
        self._done_in_batch = 0
        self._batch_size = len(rows)
        self.bar_total.setValue(0)
        self.lbl_status.setText(f"正在拆分 0/{self._batch_size}")
        self._set_inputs_enabled(False)
        self.busyChanged.emit(True)

        self._thread.start()

    def _on_progress(self, row: int, cur: int, total: int) -> None:
        self.model.mark_progress(row, cur, total)
        item = self.model.item_at(row)
        name = item.name if item else ""
        self.lbl_status.setText(f"正在拆分 {self._done_in_batch + 1}/{self._batch_size}：{name} 第 {cur}/{total} 份")

    def _on_task_finished(self, row: int, result) -> None:
        self.model.mark_result(row, result)
        self._done_in_batch += 1
        total = self._batch_size or 1
        self.bar_total.setValue(int(self._done_in_batch * 100 / total))
        self.lbl_status.setText(f"正在拆分 {self._done_in_batch}/{total}")
        self._refresh_count()

    def _on_need_password(self, row: int, path: str, attempt: int) -> None:
        name = os.path.basename(path)
        title = "输入 PDF 密码" if attempt == 0 else "密码不正确，请重试"
        text = f"「{name}」已加密，请输入打开密码："
        pw, ok = QInputDialog.getText(self, title, text, QLineEdit.Password, "")
        if ok and pw:
            self._worker.provide_password(pw)
        else:
            self._worker.provide_password(None)

    def _on_password_learned(self, password: str) -> None:
        if password not in self._known_passwords:
            self._known_passwords.append(password)

    def _on_cancel(self) -> None:
        if not self._worker:
            return
        self._worker.cancel()
        self.lbl_status.setText("正在取消…")

    def _on_clear(self) -> None:
        if self._running:
            return
        self.model.clear()
        self.bar_total.setValue(0)
        self.lbl_status.setText("就绪")
        self._refresh_count()
        self._update_buttons()

    def _on_batch_finished(self, report) -> None:
        self._running = False

        # 先收线程再清引用：batchFinished 是 run() 的最后一步
        if self._thread:
            self._thread.quit()
            self._thread.wait(3000)
            self._thread = None
        self._worker = None

        self.bar_total.setValue(100)
        self.lbl_status.setText("拆分完成")
        self._set_inputs_enabled(True)
        self._refresh_count()
        self._update_buttons()
        self.busyChanged.emit(False)
        self._show_summary(report)

    def _set_inputs_enabled(self, enabled: bool) -> None:
        for w in (
            self.btn_add_files,
            self.btn_add_folder,
            self.cmb_mode,
            self.stack,
            self.edit_ranges,
            self.spin_every,
            self.spin_parts,
        ):
            w.setEnabled(enabled)

    # ---------------------------------------------------------------- 汇总

    def _show_summary(self, report) -> None:
        total_parts = sum(
            r.stats.get("parts", 0) for r in report.results if r.status == STATUS_OK
        )
        lines = [
            f"共 {report.total} 个文件，耗时 {report.seconds:.1f} 秒。",
            f"成功 {report.ok_count} 个（拆出 {total_parts} 份），"
            f"跳过 {report.skipped_count} 个，失败 {report.failed_count} 个。",
        ]
        if report.cancelled_count:
            lines.append(f"已取消 {report.cancelled_count} 个，已拆出的分段已清理。")

        detail: List[str] = []
        for r in report.results:
            if r.status == STATUS_OK:
                outputs = r.stats.get("outputs", [])
                detail.append(f"[成功] {r.name}：{r.message}")
                for path in outputs[:30]:
                    detail.append(f"    {os.path.basename(path)}")
                if len(outputs) > 30:
                    detail.append(f"    …… 其余 {len(outputs) - 30} 份见输出目录")
            elif r.status == STATUS_FAILED:
                detail.append(f"[失败] {r.name}：{r.message}")
                if r.detail:
                    detail.append(f"    {r.detail}")
            elif r.status == "skipped":
                detail.append(f"[跳过] {r.name}：{r.message}")

        box = QMessageBox(self)
        box.setWindowTitle("拆分完成")
        box.setIcon(
            QMessageBox.Information
            if not (report.failed_count or report.skipped_count)
            else QMessageBox.Warning
        )
        box.setText("\n".join(lines))
        if detail:
            box.setDetailedText("\n".join(detail))
        box.exec()

    def _notify(self, text: str) -> None:
        QMessageBox.information(self, __app_name__, text)

    def _refresh_count(self) -> None:
        n = self.model.rowCount()
        if n == 0:
            self.lbl_count.setText("尚未添加文件")
            return
        c = self.model.counts()
        parts = [f"共 {n} 个"]
        if c.get(STATUS_OK):
            parts.append(f"成功 {c[STATUS_OK]}")
        if c.get("running"):
            parts.append(f"拆分中 {c['running']}")
        if c.get(STATUS_FAILED):
            parts.append(f"失败 {c[STATUS_FAILED]}")
        self.lbl_count.setText(" · ".join(parts))

    def _update_buttons(self) -> None:
        has_pending = bool(self._pending_rows())
        self.btn_start.setEnabled(not self._running and has_pending)
        self.btn_cancel.setEnabled(self._running)
        self.btn_clear.setEnabled(not self._running and self.model.rowCount() > 0)

    # ---------------------------------------------------------------- 收尾

    def shutdown(self) -> None:
        """窗口关闭时收线程，避免 QThread 在运行中被析构导致进程崩溃。"""
        if self._worker:
            self._worker.cancel()
            self._worker.abort_password_prompt()
        if self._thread:
            self._thread.quit()
            self._thread.wait(5000)
        self._thread = None
        self._worker = None
        self._running = False
