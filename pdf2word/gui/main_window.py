# -*- coding: utf-8 -*-
"""
主窗口。

交互目标（需求）：从打开软件到开始转换不超过三步。
实际路径：拖入 PDF（或点"添加文件"）-> 点"开始转换"，共两步。

布局：拖拽区 / 文件列表 / 输出设置 / 底部操作栏 / 总进度。
"""

from __future__ import annotations

import os
from typing import List, Optional

from PySide6.QtCore import QObject, QPoint, Qt, QThread, QUrl, Signal
from PySide6.QtGui import QAction, QDesktopServices, QDragEnterEvent, QDropEvent
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QStackedWidget,
    QStyledItemDelegate,
    QTableView,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from .. import __app_name__, __version__
from .models import (
    COL_FILE,
    COL_NOTE,
    COL_PROGRESS,
    COL_STATUS,
    STATUS_CANCELLED,
    STATUS_FAILED,
    STATUS_OK,
    STATUS_PENDING,
    STATUS_RUNNING,
    STATUS_SKIPPED,
    TaskTableModel,
)
from .split_page import SplitPage
from .widgets import DropArea, ProgressBarDelegate  # noqa: F401  (老的导入路径继续可用)
from .worker import ConversionWorker
from .xlsx_page import XlsxPage


class MainWindow(QMainWindow):
    """主窗口。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle(f"{__app_name__} v{__version__}")
        self.resize(940, 640)
        self.setAcceptDrops(True)

        self._thread: Optional[QThread] = None
        self._worker: Optional[ConversionWorker] = None
        self._running = False
        self._known_passwords: List[str] = []

        self._build_ui()
        self._update_buttons()

    # ---------------------------------------------------------------- 界面搭建

    def _build_ui(self) -> None:
        # 两个功能并列成页签：转 Word / 拆分。各自的状态、按钮、进度互不干扰，
        # 但共用同一套拖拽区与进度条绘制（见 widgets.py）。
        self.tabs = QTabWidget()
        self.setCentralWidget(self.tabs)

        central = QWidget()
        self.tabs.addTab(central, "PDF 转 Word")
        root = QVBoxLayout(central)
        root.setContentsMargins(14, 14, 14, 14)
        root.setSpacing(10)

        # 1) 拖拽区
        self.drop_area = DropArea()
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

        # 3) 文件列表
        self.model = TaskTableModel(self)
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

        # 4) 输出目录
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
        # 转换模式（二期）：默认高保真还原；勾上就只出文字，不找表
        self.chk_text_only = QCheckBox("仅提取文字（不还原表格）")
        self.chk_text_only.setToolTip(
            "适合排版极复杂、只要文字内容的文件。勾上后表格会散成文字行，但不会出现认错的表。"
        )
        out_row.addWidget(self.chk_text_only)
        root.addLayout(out_row)

        # 5) 总进度
        prog_row = QHBoxLayout()
        self.lbl_status = QLabel("就绪")
        self.lbl_status.setMinimumWidth(220)
        self.bar_total = QProgressBar()
        self.bar_total.setRange(0, 100)
        self.bar_total.setValue(0)
        prog_row.addWidget(self.lbl_status)
        prog_row.addWidget(self.bar_total, stretch=1)
        root.addLayout(prog_row)

        # 6) 底部操作栏
        bar = QHBoxLayout()
        self.btn_start = QPushButton("开始转换")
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

        # 7) 第二个页签：PDF 拆分
        self.split_page = SplitPage()
        self.split_page.busyChanged.connect(self._on_split_busy_changed)
        self.tabs.addTab(self.split_page, "PDF 拆分")

        # 8) 第三个页签：PDF 转 Excel
        self.xlsx_page = XlsxPage()
        self.xlsx_page.busyChanged.connect(self._on_xlsx_busy_changed)
        self.tabs.addTab(self.xlsx_page, "PDF 转 Excel")

    # ---------------------------------------------------------------- 页签联动

    def _on_split_busy_changed(self, busy: bool) -> None:
        """
        拆分跑起来时禁掉另外两个页签，避免多个工作线程同时写同一个输出目录。
        页签本身不隐藏，用户仍能看见另一边的状态。
        """
        self.tabs.widget(0).setEnabled(not busy)
        self.tabs.widget(2).setEnabled(not busy)

    def _on_xlsx_busy_changed(self, busy: bool) -> None:
        """导出跑起来时同样禁掉另两个页签。"""
        self.tabs.widget(0).setEnabled(not busy)
        self.tabs.widget(1).setEnabled(not busy)

    # ---------------------------------------------------------------- 拖拽与添加

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event: QDropEvent) -> None:
        paths = [u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()]
        if not paths:
            return
        # 没落在某个页签内部、冒泡到窗口的松手（如落在页签栏），也算当前页签的。
        # 以前一律塞给转 Word，拆分/转 Excel 页签上一松手文件就跑错了页签。
        idx = self.tabs.currentIndex()
        if idx == 1:
            self.split_page._on_dropped(paths)
        elif idx == 2:
            self.xlsx_page._on_dropped(paths)
        else:
            self._on_dropped(paths)

    def _on_dropped(self, paths: List[str]) -> None:
        if self._running:
            self._notify("正在转换中，请等本批完成后再添加文件。")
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
            # 与源文件同目录时，打开第一个文件的所在目录
            item = self.model.item_at(0)
            target = os.path.dirname(item.path) if item else os.path.expanduser("~")
        if os.path.isdir(target):
            QDesktopServices.openUrl(QUrl.fromLocalFile(target))
        else:
            self._notify("输出目录还不存在。")

    # ---------------------------------------------------------------- 转换控制

    def _pending_rows(self) -> List[int]:
        return self.model.rows_with_status(STATUS_PENDING)

    def _on_start(self) -> None:
        rows = self._pending_rows()
        if not rows:
            self._notify("没有待转换的文件。")
            return
        self._start_batch(rows)

    def _on_retry(self) -> None:
        rows = self.model.rows_with_status(
            STATUS_FAILED, STATUS_SKIPPED, STATUS_CANCELLED
        )
        if not rows:
            self._notify("没有需要重试的文件。")
            return
        self.model.reset_rows(rows)
        self._start_batch(rows)

    def _start_batch(self, rows: List[int]) -> None:
        paths = [self.model.item_at(r).path for r in rows]
        # 记住已成功用过的密码，本批内多个加密文件不用反复输入
        self._worker = ConversionWorker(
            rows=rows,
            paths=paths,
            out_dir=self._out_dir(),
            passwords=self._known_passwords,
            convert_kwargs={"mode": "text" if self.chk_text_only.isChecked() else "layout"},
        )
        self._thread = QThread(self)
        self._worker.moveToThread(self._thread)

        self._thread.started.connect(self._worker.run)
        self._worker.taskStarted.connect(self.model.mark_running)
        self._worker.taskProgress.connect(self.model.mark_progress)
        self._worker.taskFinished.connect(self._on_task_finished)
        self._worker.needPassword.connect(self._on_need_password)
        self._worker.passwordLearned.connect(self._on_password_learned)
        self._worker.batchFinished.connect(self._on_batch_finished)

        self._running = True
        self._done_in_batch = 0
        self._batch_size = len(rows)
        self.bar_total.setValue(0)
        self.lbl_status.setText(f"正在转换 0/{self._batch_size}")
        self.split_page.setEnabled(False)  # 避免两批同时写盘
        self.xlsx_page.setEnabled(False)
        self._update_buttons()

        self._thread.start()

    def _on_task_finished(self, row: int, result) -> None:
        self.model.mark_result(row, result)
        self._done_in_batch = getattr(self, "_done_in_batch", 0) + 1
        total = getattr(self, "_batch_size", 1) or 1
        self.bar_total.setValue(int(self._done_in_batch * 100 / total))
        self.lbl_status.setText(f"正在转换 {self._done_in_batch}/{total}")
        self._refresh_count()

    def _on_need_password(self, row: int, path: str, attempt: int) -> None:
        """在工作线程等待时弹出密码框（界面线程）。"""
        name = os.path.basename(path)
        title = "输入 PDF 密码" if attempt == 0 else "密码不正确，请重试"
        text = f"「{name}」已加密，请输入打开密码："
        pw, ok = QInputDialog.getText(
            self, title, text, QLineEdit.Password, ""
        )
        if ok and pw:
            self._worker.provide_password(pw)
        else:
            self._worker.provide_password(None)

    def _on_pause_toggle(self) -> None:
        if not self._worker:
            return
        if self._worker.paused:
            self._worker.resume()
            self.btn_pause.setText("暂停")
            self.lbl_status.setText("继续转换…")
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

    def _on_password_learned(self, password: str) -> None:
        if password not in self._known_passwords:
            self._known_passwords.append(password)

    def _on_batch_finished(self, report) -> None:
        self._running = False

        # 先收线程，再清引用：batchFinished 是 run() 的最后一步，
        # 此时工作线程不会再向界面要东西，wait 不会死锁。
        if self._thread:
            self._thread.quit()
            self._thread.wait(3000)
            self._thread = None
        self._worker = None

        self.btn_pause.setText("暂停")
        self.bar_total.setValue(100)
        self.split_page.setEnabled(True)
        self.xlsx_page.setEnabled(True)
        self._refresh_count()
        self._update_buttons()
        self._show_summary(report)

    # ---------------------------------------------------------------- 汇总与提示

    def _show_summary(self, report) -> None:
        ok = report.ok_count
        skipped = report.skipped_count
        failed = report.failed_count
        cancelled = report.cancelled_count
        attention = report.attention_count

        lines = [
            f"共 {report.total} 个文件，耗时 {report.seconds:.1f} 秒。",
            f"成功 {ok} 个，跳过 {skipped} 个，失败 {failed} 个。",
        ]
        if cancelled:
            lines.append(f"已取消 {cancelled} 个。")
        if attention:
            lines.append(f"其中 {attention} 个识别结果需要人工校对。")

        detail_lines = []
        for r in report.results:
            if r.status in (STATUS_FAILED, STATUS_SKIPPED, STATUS_CANCELLED):
                detail_lines.append(f"[{r.status_label}] {r.name}：{r.message}")
            elif r.status == STATUS_OK:
                for m in (r.hints or {}).get("messages", []):
                    detail_lines.append(f"[提示] {r.name}：{m}")

        box = QMessageBox(self)
        box.setWindowTitle("转换完成")
        box.setIcon(QMessageBox.Information if not (failed or skipped) else QMessageBox.Warning)
        box.setText("\n".join(lines))
        if detail_lines:
            box.setDetailedText("\n".join(detail_lines))
        box.exec()

        self.lbl_status.setText("转换完成")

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
        if c.get(STATUS_RUNNING):
            parts.append(f"转换中 {c[STATUS_RUNNING]}")
        if c.get(STATUS_FAILED):
            parts.append(f"失败 {c[STATUS_FAILED]}")
        if c.get(STATUS_SKIPPED):
            parts.append(f"跳过 {c[STATUS_SKIPPED]}")
        self.lbl_count.setText(" · ".join(parts))

    def _update_buttons(self) -> None:
        has_pending = bool(self._pending_rows())
        has_retry = bool(
            self.model.rows_with_status(STATUS_FAILED, STATUS_SKIPPED, STATUS_CANCELLED)
        )
        self.btn_start.setEnabled(not self._running and has_pending)
        self.btn_pause.setEnabled(self._running)
        self.btn_cancel.setEnabled(self._running)
        self.btn_retry.setEnabled(not self._running and has_retry)
        self.btn_clear.setEnabled(not self._running and self.model.rowCount() > 0)
        self.btn_add_files.setEnabled(not self._running)
        self.btn_add_folder.setEnabled(not self._running)

    # ---------------------------------------------------------------- 关闭

    def closeEvent(self, event) -> None:
        if self._running and self._worker:
            reply = QMessageBox.question(
                self,
                "正在转换",
                "还有文件正在转换，确定要退出吗？",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            if reply != QMessageBox.Yes:
                event.ignore()
                return
            self._worker.cancel()
            self._worker.abort_password_prompt()
            if self._thread:
                self._thread.quit()
                self._thread.wait(5000)
            # 引用必须清掉：QThread 与 worker 都挂在窗口对象树上，
            # 不清会让"已取消"的批次仍被当成运行中，closeEvent 之后的
            # 任何信号回调都可能访问到已经析构的线程。
            self._thread = None
            self._worker = None
            self._running = False

        # 拆分页签有自己的工作线程，同样必须收干净再退出，
        # 否则 QThread 在运行中被析构会让进程直接崩掉。
        self.split_page.shutdown()
        self.xlsx_page.shutdown()
        event.accept()
