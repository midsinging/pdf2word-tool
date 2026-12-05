# -*- coding: utf-8 -*-
"""
「PDF 转 Excel」页签。

交互与另两个页签一致：拖入 PDF →（可选）取消勾选合并 → 点开始。
按钮位置、输出目录、进度条都刻意保持同款，用户不用学第三套操作。

与拆分页签的差别：一个源文件只出一份输出（.xlsx），说明列显示"3 页 · 2 张表"。
"""

from __future__ import annotations

import os
from typing import List, Optional

from PySide6.QtCore import QThread, QUrl, Signal
from PySide6.QtGui import QDesktopServices, QDragEnterEvent, QDropEvent
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QFileDialog,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from .. import __app_name__
from .models import (
    COL_FILE,
    COL_NOTE,
    COL_PROGRESS,
    COL_STATUS,
    STATUS_FAILED,
    STATUS_OK,
    STATUS_PENDING,
    STATUS_SKIPPED,
    TaskTableModel,
)
from .widgets import DropArea, ProgressBarDelegate
from .xlsx_worker import XlsxWorker

MERGE_HINT = (
    "同一张表跨了两页、且第二页又印了一遍表头时，合并成一个工作表（重复表头去掉）。"
    "表头不一致的不合并，宁可多一个工作表，也不拼错。"
)


class XlsxPage(QWidget):
    """转 Excel 页签。"""

    busyChanged = Signal(bool)

    def __init__(self, parent=None):
        super().__init__(parent)
        # 整页可拖入。以前只有虚线框接文件，落在页签其他地方的松手会
        # 冒泡到主窗口、被当成转 Word 的文件（拖放落点 bug）。
        self.setAcceptDrops(True)
        self._thread: Optional[QThread] = None
        self._worker: Optional[XlsxWorker] = None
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
        self.drop_area = DropArea(title_text="把含表格的 PDF 拖到这里")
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

        # 3) 选项
        opt_row = QHBoxLayout()
        self.chk_merge = QCheckBox("自动合并跨页续表")
        self.chk_merge.setChecked(True)
        opt_row.addWidget(self.chk_merge)
        opt_row.addStretch(1)
        root.addLayout(opt_row)

        self.lbl_opt_hint = QLabel(MERGE_HINT)
        self.lbl_opt_hint.setStyleSheet("color: #757575;")
        self.lbl_opt_hint.setWordWrap(True)
        root.addWidget(self.lbl_opt_hint)

        # 4) 文件列表
        self.model = TaskTableModel(
            self,
            status_labels={STATUS_PENDING: "待导出", "running": "导出中"},
            verb="导出",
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
        self.btn_start = QPushButton("开始导出")
        self.btn_start.setDefault(True)
        self.btn_start.setMinimumHeight(36)
        self.btn_start.clicked.connect(self._on_start)
        self.btn_pause = QPushButton("暂停")
        self.btn_pause.setMinimumHeight(36)
        self.btn_pause.clicked.connect(self._on_pause_toggle)
        self.btn_cancel = QPushButton("取消")
        self.btn_cancel.setMinimumHeight(36)
        self.btn_cancel.clicked.connect(self._on_cancel)
        self.btn_retry = QPushButton("重试失败项")
        self.btn_retry.setMinimumHeight(36)
        self.btn_retry.clicked.connect(self._on_retry)
        self.btn_clear = QPushButton("清空列表")
        self.btn_clear.setMinimumHeight(36)
        self.btn_clear.clicked.connect(self._on_clear)
        self.btn_open_out = QPushButton("打开输出目录")
        self.btn_open_out.setMinimumHeight(36)
        self.btn_open_out.clicked.connect(self._on_open_out)

        bar.addWidget(self.btn_start)
        bar.addWidget(self.btn_pause)
        bar.addWidget(self.btn_cancel)
        bar.addWidget(self.btn_retry)
        bar.addStretch(1)
        bar.addWidget(self.btn_clear)
        bar.addWidget(self.btn_open_out)
        root.addLayout(bar)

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
            self._notify("正在导出中，请等本批完成后再添加文件。")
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
        folder = QFileDialog.getExistingDirectory(self, "选择包含表格的 PDF 文件夹")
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

    # ---------------------------------------------------------------- 导出控制

    def _pending_rows(self) -> List[int]:
        return self.model.rows_with_status(STATUS_PENDING)

    def _on_start(self) -> None:
        if self._running:
            return
        rows = self._pending_rows()
        if not rows:
            self._notify("没有待导出的文件。")
            return
        self._start_batch(rows)

    def _on_retry(self) -> None:
        rows = self.model.rows_with_status(STATUS_FAILED, STATUS_SKIPPED, "cancelled")
        if not rows:
            self._notify("没有需要重试的文件。")
            return
        self.model.reset_rows(rows)
        self._start_batch(rows)

    def _start_batch(self, rows: List[int]) -> None:
        paths = [self.model.item_at(r).path for r in rows]
        self.model.reset_rows(rows)

        self._worker = XlsxWorker(
            rows=rows,
            paths=paths,
            out_dir=self._out_dir(),
            passwords=self._known_passwords,
            merge=self.chk_merge.isChecked(),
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
        self.lbl_status.setText(f"正在导出 0/{self._batch_size}")
        self._set_inputs_enabled(False)
        self.busyChanged.emit(True)

        self._thread.start()

    def _on_progress(self, row: int, cur: int, total: int) -> None:
        self.model.mark_progress(row, cur, total)
        item = self.model.item_at(row)
        name = item.name if item else ""
        self.lbl_status.setText(
            f"正在导出 {self._done_in_batch + 1}/{self._batch_size}：{name} 第 {cur}/{total} 页"
        )

    def _on_task_finished(self, row: int, result) -> None:
        self.model.mark_result(row, result)
        self._done_in_batch += 1
        total = self._batch_size or 1
        self.bar_total.setValue(int(self._done_in_batch * 100 / total))
        self.lbl_status.setText(f"正在导出 {self._done_in_batch}/{total}")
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

    def _on_pause_toggle(self) -> None:
        if not self._worker:
            return
        if self._worker.paused:
            self._worker.resume()
            self.btn_pause.setText("暂停")
            self.lbl_status.setText("继续导出…")
        else:
            self._worker.pause()
            self.btn_pause.setText("继续")
            self.lbl_status.setText("已暂停，可随时继续")

    def _on_cancel(self) -> None:
        if not self._worker:
            return
        self._worker.cancel()
        self.btn_pause.setText("暂停")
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

        self.btn_pause.setText("暂停")
        self.bar_total.setValue(100)
        self.lbl_status.setText("导出完成")
        self._set_inputs_enabled(True)
        self._refresh_count()
        self._update_buttons()
        self.busyChanged.emit(False)
        self._show_summary(report)

    def _set_inputs_enabled(self, enabled: bool) -> None:
        for w in (
            self.btn_add_files,
            self.btn_add_folder,
            self.chk_merge,
        ):
            w.setEnabled(enabled)

    # ---------------------------------------------------------------- 汇总

    def _show_summary(self, report) -> None:
        tables = sum(r.stats.get("tables", 0) for r in report.by_status(STATUS_OK))
        rows = sum(r.stats.get("data_rows", 0) for r in report.by_status(STATUS_OK))
        lines = [
            f"共 {report.total} 个文件，耗时 {report.seconds:.1f} 秒。",
            f"成功 {report.ok_count} 个（导出 {tables} 张表、{rows} 行数据），"
            f"跳过 {report.skipped_count} 个，失败 {report.failed_count} 个。",
        ]
        if report.cancelled_count:
            lines.append(f"已取消 {report.cancelled_count} 个。")
        if report.attention_count:
            lines.append(f"其中 {report.attention_count} 个文件的表格来自扫描件，数字请对照原件核对。")

        detail: List[str] = []
        for r in report.results:
            if r.status == STATUS_OK:
                detail.append(f"[成功] {r.name}：{r.message}")
                for m in (r.hints or {}).get("messages", []):
                    detail.append(f"    [提示] {m}")
            elif r.status in (STATUS_FAILED, STATUS_SKIPPED, "cancelled"):
                detail.append(f"[{r.status_label}] {r.name}：{r.message}")
                if r.detail:
                    detail.append(f"    {r.detail}")

        box = QMessageBox(self)
        box.setWindowTitle("导出完成")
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
        for key, label in (
            (STATUS_OK, "成功"),
            ("running", "导出中"),
            (STATUS_FAILED, "失败"),
            (STATUS_SKIPPED, "跳过"),
        ):
            if c.get(key):
                parts.append(f"{label} {c[key]}")
        self.lbl_count.setText(" · ".join(parts))

    def _update_buttons(self) -> None:
        has_pending = bool(self._pending_rows())
        has_retry = bool(
            self.model.rows_with_status(STATUS_FAILED, STATUS_SKIPPED, "cancelled")
        )
        self.btn_start.setEnabled(not self._running and has_pending)
        self.btn_pause.setEnabled(self._running)
        self.btn_cancel.setEnabled(self._running)
        self.btn_retry.setEnabled(not self._running and has_retry)
        self.btn_clear.setEnabled(not self._running and self.model.rowCount() > 0)
        self.btn_add_files.setEnabled(not self._running)
        self.btn_add_folder.setEnabled(not self._running)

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
