# -*- coding: utf-8 -*-
"""
两个页签共用的小部件：拖拽区与进度条列委托。

从 main_window 里拆出来，因为"PDF 转 Word"与"PDF 拆分"都要用同一套交互，
各写一份必然走样。main_window 仍然 re-export 这两个名字，老的导入路径不受影响。
"""

from __future__ import annotations

from PySide6.QtCore import QPoint, Qt, Signal
from PySide6.QtGui import QDragEnterEvent, QDropEvent
from PySide6.QtWidgets import (
    QFrame,
    QLabel,
    QProgressBar,
    QStyledItemDelegate,
    QVBoxLayout,
)

from .models import STATUS_FAILED, STATUS_OK, STATUS_SKIPPED


class ProgressBarDelegate(QStyledItemDelegate):
    """进度列画成进度条。"""

    def paint(self, painter, option, index):
        value = index.data(Qt.DisplayRole)
        if not isinstance(value, int):
            super().paint(painter, option, index)
            return

        bar = QProgressBar()
        bar.setMinimum(0)
        bar.setMaximum(100)
        bar.setValue(value)
        bar.setTextVisible(True)
        bar.setFormat(f"{value}%")

        # 状态色：失败/跳过不再用进度条表现
        status = index.model().item_at(index.row()).status
        if status in (STATUS_FAILED, STATUS_SKIPPED):
            bar.setStyleSheet("QProgressBar::chunk { background-color: #c62828; }")
        elif status == STATUS_OK:
            bar.setStyleSheet("QProgressBar::chunk { background-color: #2e7d32; }")

        # 注意：PySide6 的 QWidget.render(painter, targetOffset) 中 targetOffset 是必填参数，
        # 只传 painter 会抛 TypeError。而且必须先把画笔平移到单元格左上角，
        # 否则进度条会画到 (0,0) 而不是这一格里。
        bar.resize(option.rect.size())
        painter.save()
        painter.translate(option.rect.topLeft())
        bar.render(painter, QPoint(0, 0))
        painter.restore()


class DropArea(QFrame):
    """拖拽区：把 PDF 拖进来即添加。"""

    filesDropped = Signal(list)
    clicked = Signal()

    def __init__(self, parent=None, title_text="把 PDF 文件或文件夹拖到这里"):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setFrameShape(QFrame.StyledPanel)
        self.setMinimumHeight(96)
        self.setCursor(Qt.PointingHandCursor)
        self._normal = (
            "QFrame { border: 2px dashed #b0b0b0; border-radius: 8px;"
            " background-color: #fafafa; }"
        )
        self._hover = (
            "QFrame { border: 2px dashed #1976d2; border-radius: 8px;"
            " background-color: #e3f2fd; }"
        )
        self.setStyleSheet(self._normal)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 12, 12, 12)
        title = QLabel(title_text)
        title.setAlignment(Qt.AlignCenter)
        title.setStyleSheet("font-size: 15px; font-weight: bold; color: #333;")
        hint = QLabel("也可以点下面的按钮选择 · 全程本地处理，不上传任何内容")
        hint.setAlignment(Qt.AlignCenter)
        hint.setStyleSheet("color: #757575;")
        layout.addWidget(title)
        layout.addWidget(hint)

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            self.setStyleSheet(self._hover)

    def dragLeaveEvent(self, event) -> None:
        self.setStyleSheet(self._normal)

    def dropEvent(self, event: QDropEvent) -> None:
        self.setStyleSheet(self._normal)
        paths = []
        for url in event.mimeData().urls():
            if url.isLocalFile():
                paths.append(url.toLocalFile())
        if paths:
            self.filesDropped.emit(paths)
            event.acceptProposedAction()

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.LeftButton:
            self.clicked.emit()
        super().mousePressEvent(event)
